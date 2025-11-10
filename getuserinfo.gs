/***********************
 * UV2 — CONFIG
 ***********************/
if (typeof UV2 === 'undefined') {
  var UV2 = {
    // === YOUR INPUT SHEET ===
    INPUT_SPREADSHEET_ID: '1ccIZZ_WMJotDhwR8j95pmu-GdzW8up7LIaz-F_NGMQY',
    INPUT_SHEET_GID: 2026074055,

    // === FIXED OUTPUT SPREADSHEET (append here) ===
    OUTPUT_SPREADSHEET_ID: '10Qtf6QUOIi8fClVGSuhxSZNcHL3HVf351elzJ5aXkuw',
    OUTPUT_SHEET_NAME: 'results',

    // Batch size per run
    BATCH_SIZE: 100,

    // Licensing product/SKUs
    PRODUCT_GOOGLE_APPS: 'Google-Apps',   // Workspace core
    SKU_ENTERPRISE_PLUS: '1010020020',    // Workspace Enterprise Plus
    PRODUCT_ARCHIVED_USER: '101034',      // Archived User product
    // Your domain only uses Enterprise Plus - Archived User
    AU_SKUS: ['1010340001'],

    // Licensing rate limit (per-minute) + backoff
    THROTTLE_QPM: 40,     // was 45; faster. Drop to 35–40 if you hit quota.
    MAX_RETRIES: 5,
    BASE_BACKOFF_MS: 1000 // 1s → 2s → 4s → 8s → 16s
  };
}

/***********************
 * UV2 — UTILITIES
 ***********************/
function uv2_normalizeEmail_(value) {
  var email = String(value || '').trim().toLowerCase();
  if (!email || !/@/.test(email)) throw new Error('Invalid email: "' + value + '"');
  return email;
}
function uv2_errorToCell_(err) {
  var s = (err && err.message) ? err.message : String(err);
  return s.replace(/\s+/g, ' ').substring(0, 2000);
}
function uv2_descErr_(err) {
  try {
    var code = (err && err.status) || (err && err.response && err.response.getResponseCode && err.response.getResponseCode());
    var body = (err && err.response && err.response.getContentText && err.response.getContentText()) || (err && err.message) || String(err);
    return 'HTTP ' + (code == null ? '?' : code) + ' → ' + body;
  } catch (e) { return (err && err.message) ? err.message : String(err); }
}

/***********************
 * UV2 — RATE LIMIT + RETRY for Licensing
 ***********************/
var UV2_lastLicCallTs = 0;
function uv2_sleepMs_(ms) { Utilities.sleep(ms); }
function uv2_throttle_() {
  var minInterval = Math.ceil(60000 / UV2.THROTTLE_QPM);
  var now = Date.now();
  var wait = UV2_lastLicCallTs + minInterval - now;
  if (wait > 0) uv2_sleepMs_(wait);
  UV2_lastLicCallTs = Date.now();
}
function uv2_isRateLimit_(msg) {
  var s = String(msg || '').toLowerCase();
  return s.includes('quota') || s.includes('rate') || s.includes('userratelimitexceeded') || s.includes('"code": 429') || /\b429\b/.test(s);
}
function uv2_isNotAssigned_(msg) {
  return (
    msg.includes('Not Found') || /\b404\b/.test(msg) ||
    msg.includes('Bad Request') || /\b400\b/.test(msg) ||
    msg.includes('User does not have a license for specified sku and product')
  );
}

/***********************
 * UV2 — LICENSING (per user)
 ***********************/
function uv2_hasLicense_(productId, skuId, userEmail) {
  var email = uv2_normalizeEmail_(userEmail);
  var attempt = 0;

  while (true) {
    try {
      uv2_throttle_();
      Licensing.LicenseAssignments.get(productId, skuId, email);
      return true; // assigned
    } catch (err) {
      var msg = uv2_descErr_(err);
      if (uv2_isNotAssigned_(msg)) return false; // normal "no license"

      if (uv2_isRateLimit_(msg) && attempt < UV2.MAX_RETRIES) {
        var backoff = UV2.BASE_BACKOFF_MS * Math.pow(2, attempt); // 1s,2s,4s,8s,16s
        uv2_sleepMs_(backoff);
        attempt++;
        continue;
      }
      throw new Error('Licensing failed for ' + productId + '/' + skuId + ' on ' + email + ': ' + msg);
    }
  }
}

/***********************
 * UV2 — DIRECTORY
 ***********************/
function uv2_getUserOU_(userEmail) {
  var email = uv2_normalizeEmail_(userEmail);
  try {
    var user = AdminDirectory.Users.get(email, { projection: 'full' });
    return user.orgUnitPath || '';
  } catch (err) {
    var detail = uv2_descErr_(err);
    if (detail.indexOf('Bad Request') > -1 || /\b400\b/.test(detail)) {
      var res = AdminDirectory.Users.list({
        customer: 'my_customer', query: 'email:' + email,
        projection: 'full', maxResults: 1, orderBy: 'email'
      });
      if (res && res.users && res.users.length) return res.users[0].orgUnitPath || '';
    }
    throw new Error('Users.get failed for ' + email + ' → ' + detail);
  }
}

/***********************
 * UV2 — CORE CHECK (single user)
 ***********************/
function uv2_checkUser_(userEmail) {
  var email = uv2_normalizeEmail_(userEmail);
  var ou = uv2_getUserOU_(email);

  // Check Ent+ then AU (only one AU SKU now, so this is quick)
  var hasEntPlus = uv2_hasLicense_(UV2.PRODUCT_GOOGLE_APPS, UV2.SKU_ENTERPRISE_PLUS, email);

  var hasAU = false;
  for (var i = 0; i < UV2.AU_SKUS.length; i++) {
    if (uv2_hasLicense_(UV2.PRODUCT_ARCHIVED_USER, UV2.AU_SKUS[i], email)) { hasAU = true; break; }
  }

  return { user: email, orgUnitPath: ou, hasArchivedUser: hasAU, hasEnterprisePlus: hasEntPlus };
}

/***********************
 * UV2 — INPUT SHEET
 ***********************/
function uv2_readEmails_() {
  var ss = SpreadsheetApp.openById(UV2.INPUT_SPREADSHEET_ID);
  var sh = ss.getSheets().filter(function(s){ return s.getSheetId() === UV2.INPUT_SHEET_GID; })[0] || ss.getActiveSheet();
  if (!sh) throw new Error('Input sheet with gid ' + UV2.INPUT_SHEET_GID + ' not found.');
  var last = sh.getLastRow();
  if (last === 0) return [];
  var vals = sh.getRange(1,1,last,1).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var v = String(vals[i][0] || '').trim();
    if (!v || v.toLowerCase() === 'email') continue;
    out.push(v.toLowerCase());
  }
  return out;
}

/***********************
 * UV2 — OUTPUT SHEET (FIXED ID)
 ***********************/
function uv2_getOutSheet_() {
  var ss = SpreadsheetApp.openById(UV2.OUTPUT_SPREADSHEET_ID);
  var sh = ss.getSheetByName(UV2.OUTPUT_SHEET_NAME) || ss.insertSheet(UV2.OUTPUT_SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['user','orgUnitPath','hasArchivedUser','hasEnterprisePlus','error']);
    SpreadsheetApp.flush();
  } else {
    var header = sh.getRange(1,1,1,Math.max(5, sh.getLastColumn())).getValues()[0];
    if ((header[0]+'').toLowerCase() !== 'user' || (header[4]+'').toLowerCase() !== 'error') {
      sh.insertRows(1);
      sh.getRange(1,1,1,5).setValues([['user','orgUnitPath','hasArchivedUser','hasEnterprisePlus','error']]);
      SpreadsheetApp.flush();
    }
  }
  return sh;
}

/***********************
 * UV2 — STATEFUL BATCH RUNNER
 * Remembers progress between runs with ScriptProperties (key: UV2_INDEX)
 ***********************/
function uv2_runProcessChunk() {
  var props = PropertiesService.getScriptProperties();
  var start = parseInt(props.getProperty('UV2_INDEX') || '0', 10);
  if (isNaN(start) || start < 0) start = 0;

  var emails = uv2_readEmails_();
  var total = emails.length;
  if (!total) { Logger.log('No emails found.'); return; }
  if (start >= total) {
    Logger.log('All users already processed. Call uv2_resetState() to start over.');
    return;
  }

  var shOut = uv2_getOutSheet_();

  var end = Math.min(start + UV2.BATCH_SIZE, total);
  var ok = 0, fail = 0;

  for (var i = start; i < end; i++) {
    var email = emails[i];
    try {
      var r = uv2_checkUser_(email);
      shOut.appendRow([r.user, r.orgUnitPath, r.hasArchivedUser, r.hasEnterprisePlus, '']);
      ok++;
    } catch (err) {
      shOut.appendRow([email, '', '', '', uv2_errorToCell_(err)]);
      fail++;
    }
    SpreadsheetApp.flush();
    Utilities.sleep(10); // lighter pause
  }

  props.setProperty('UV2_INDEX', String(end)); // remember progress

  var remaining = total - end;
  Logger.log('Processed ' + (end - start) + ' users this run (ok=' + ok + ', fail=' + fail + '). ' +
             'Progress: ' + end + '/' + total + ' — remaining: ' + remaining +
             '. Output → ' + shOut.getParent().getUrl());

  return shOut.getParent().getUrl();
}

/***********************
 * UV2 — HELPERS
 ***********************/
function uv2_resetState() {
  PropertiesService.getScriptProperties().deleteProperty('UV2_INDEX');
  Logger.log('UV2 state reset. Next run will start from the beginning.');
}

function uv2_runSmokeOut() {
  var shOut = uv2_getOutSheet_();
  shOut.appendRow(['smoke@test', new Date().toISOString(), true, false, 'smoke']);
  SpreadsheetApp.flush();
  Logger.log('Smoke row written → ' + shOut.getParent().getUrl());
  return shOut.getParent().getUrl();
}
