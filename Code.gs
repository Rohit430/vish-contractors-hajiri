/**
 * Vish Contractors — Hajiri Card Google Sheets & Drive Backend (Code.gs)
 *
 * Tabs auto-created: AppData, Backup_Old, Backup_Old_Old
 * Features:
 * 1. Stores full app state (workers, companyName, ownerPin, ownerPhone, customLogo, updatedAt)
 *    chunked safely under Sheets' 50,000-char cell limit + CacheService fast reads
 * 2. 2-Stage Rotating Backup System (3 versions):
 *    - AppData        -> Current ("New / Edit")
 *    - Backup_Old     -> Previous version before latest edit ("Old")
 *    - Backup_Old_Old -> Version before Old ("Old Old")
 *    Rotation runs automatically BEFORE AppData is modified (and skips duplicate saves).
 * 3. Permanent Google Drive uploads for Worker Aadhaar photos & custom Logo (action: 'uploadAadhaar')
 *
 * Setup: Extensions -> Apps Script -> Paste this -> Save -> Deploy -> Manage deployments -> Edit -> New version -> Deploy
 */

var CHUNK_SIZE = 45000;
var CACHE_KEY_PREFIX = 'vc_hajiri_v2_';
var CACHE_TTL_SEC = 21600;
var CACHE_CHUNK_CHARS = 30000;
var DRIVE_FOLDER_NAME = 'Vish Contractors Aadhaar';
var PUSH_RELAY_URL = 'https://vish-push-relay.vish-contractors.workers.dev';
var PUSH_RELAY_SECRET = 'ww20NDHy_7HO7yi9sBeZT_h-1hKAhKCv';
var SITELEDGER_EXEC_URL = 'https://script.google.com/macros/s/AKfycbyaJ8GYSz9qPIpR4G_f0-h5ig6JfO4DdghQFkpuzGkgzaRd6pfd_fZbOvCUw8Y15Gx0/exec';
var NTFY_TOPIC = '';

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
  if (action !== 'backups') {
    var cached = readCache_();
    if (cached) {
      return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);
    }
  }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'backups') {
      return sendJson_({
        status: 'ok',
        backups: {
          newEdit: readBackupMeta_(ss, 'AppData', 'New / Edit'),
          old: readBackupMeta_(ss, 'Backup_Old', 'Old'),
          oldOld: readBackupMeta_(ss, 'Backup_Old_Old', 'Old Old')
        }
      });
    }

    var cachedAfterLock = readCache_();
    if (cachedAfterLock) {
      return ContentService.createTextOutput(cachedAfterLock).setMimeType(ContentService.MimeType.JSON);
    }

    var raw = readTabJson_(ss, 'AppData');
    if (!raw) {
      return sendJson_({ status: 'empty', workers: [] });
    }

    var parsed = parseJsonSafe_(raw);
    if (!parsed) {
      return sendJson_({ status: 'error', message: 'Corrupt AppData JSON' });
    }

    var canonical = JSON.stringify(parsed);
    writeCache_(canonical);
    return ContentService.createTextOutput(canonical).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return sendJson_({ status: 'error', message: err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doPost(e) {
  var body = null;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return sendJson_({ status: 'error', message: 'Empty POST body' });
    }
    body = JSON.parse(e.postData.contents);
  } catch (parseErr) {
    return sendJson_({ status: 'error', message: 'Invalid JSON: ' + parseErr.toString() });
  }

  if (body && body.action === 'uploadAadhaar') {
    try {
      return sendJson_(handleDriveUpload_(body));
    } catch (upErr) {
      return sendJson_({ status: 'error', message: upErr.toString() });
    }
  }

  var prevForNotify = null;
  var nextForNotify = null;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (body && body.action === 'subscribePush') {
      return sendJson_(savePushSub_(ss, body));
    }

    if (body && body.action === 'testPush') {
      var cfg = getPushConfig_();
      if (cfg.relaySecret && String(body.secret || '') !== cfg.relaySecret) {
        return sendJson_({ status: 'error', message: 'Unauthorized' });
      }
      if (body.allKinds) {
        return sendJson_({ status: 'ok', results: sendAllHajiriSamples_(ss) });
      }
      var msgSpec = (body.title || body.body)
        ? {
            hi: { title: body.title || 'Vish Contractors', body: body.body || 'हाज़िरी अलर्ट सक्रिय हैं।' },
            en: { title: body.title || 'Vish Contractors', body: body.body || 'Hajiri alerts are active.' }
          }
        : {
            hi: { title: 'हाज़िरी अलर्ट सक्रिय', body: 'रोज़ हाज़िरी रिमाइंडर और ताज़ा अपडेट समय पर मिलेंगे।' },
            en: { title: 'Hajiri Alerts Active', body: 'Daily attendance reminders and updates are ready.' }
          };
      var res = dispatchPush_(ss, msgSpec, '', '', '', 'vc-sample-' + Date.now());
      return sendJson_({ status: 'ok', result: res });
    }

    if (body && body.action === 'restore') {
      if (body.slot !== 'old' && body.slot !== 'oldOld') {
        return sendJson_({ status: 'error', message: 'Invalid restore slot' });
      }
      var targetTab = body.slot === 'oldOld' ? 'Backup_Old_Old' : 'Backup_Old';
      var rawRestore = readTabJson_(ss, targetTab);
      if (!rawRestore) {
        return sendJson_({ status: 'error', message: 'Backup tab empty: ' + targetTab });
      }
      var restored = parseJsonSafe_(rawRestore);
      if (!restored) {
        return sendJson_({ status: 'error', message: 'Corrupt JSON in ' + targetTab });
      }
      restored.updatedAt = new Date().toISOString();
      commitWithBackups_(ss, restored);
      return sendJson_({ status: 'ok', restored: body.slot, state: restored });
    }

    if (!body || !Array.isArray(body.workers)) {
      return sendJson_({ status: 'error', message: 'Missing workers payload' });
    }

    var payload = {
      companyName: body.companyName || 'Vish Contractors',
      ownerPin: String(body.ownerPin || '2368'),
      ownerPhone: String(body.ownerPhone || '9224263821'),
      customLogo: body.customLogo || '',
      workers: body.workers,
      updatedAt: body.updatedAt || new Date().toISOString()
    };

    prevForNotify = commitWithBackups_(ss, payload);
    nextForNotify = payload;
  } catch (err) {
    return sendJson_({ status: 'error', message: err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }

  if (prevForNotify && nextForNotify) {
    try { notifyHajiriEvents_(ss, prevForNotify, nextForNotify); } catch (_) {}
  }
  return sendJson_({ status: 'ok', updatedAt: nextForNotify.updatedAt });
}

function handleDriveUpload_(body) {
  var dataUrl = String(body.imageBase64 || '');
  var m = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
  var mime = (m && m[1]) || body.mimeType || 'image/jpeg';
  var b64 = (m ? m[2] : dataUrl).trim();
  if (!b64) {
    return { status: 'error', message: 'Empty image data' };
  }
  var bytes = Utilities.base64Decode(b64);
  var ext = mime.indexOf('png') !== -1 ? 'png' : (mime.indexOf('webp') !== -1 ? 'webp' : 'jpg');
  var safeWorker = String(body.workerName || 'Worker').replace(/[^\w\u0900-\u097F-]+/g, '_');
  var fileName = safeWorker + '_' + String(body.side || 'doc') + '_' + Date.now() + '.' + ext;
  var blob = Utilities.newBlob(bytes, mime, fileName);

  var folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  var folder = null;
  while (folders.hasNext()) {
    var cand = folders.next();
    if (!cand.isTrashed()) { folder = cand; break; }
  }
  if (!folder) folder = DriveApp.createFolder(DRIVE_FOLDER_NAME);
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var fileId = file.getId();

  return {
    status: 'ok',
    fileId: fileId,
    fileName: fileName,
    url: 'https://lh3.googleusercontent.com/d/' + fileId,
    uploadedAt: new Date().toISOString()
  };
}

function commitWithBackups_(ss, nextObj) {
  var cmpNext = JSON.stringify(stripTimestamp_(nextObj));
  var newJson = JSON.stringify(nextObj);
  var currentRaw = readTabJson_(ss, 'AppData');

  var currentParsed = parseJsonSafe_(currentRaw);
  var cmpCur = currentParsed ? JSON.stringify(stripTimestamp_(currentParsed)) : '';

  // Rotate stage backups BEFORE modifying AppData, skipping duplicate or corrupt states
  if (currentRaw && currentParsed && cmpCur !== cmpNext) {
    var oldRaw = readTabJson_(ss, 'Backup_Old');
    var oldParsed = parseJsonSafe_(oldRaw);
    if (oldRaw && oldParsed) {
      writeTabJson_(ss, 'Backup_Old_Old', oldRaw, buildSummary_('Old Old', oldParsed));
    }
    writeTabJson_(ss, 'Backup_Old', currentRaw, buildSummary_('Old', currentParsed));
  }

  writeTabJson_(ss, 'AppData', newJson, buildSummary_('New / Edit', nextObj));
  writeCache_(newJson);
  return currentParsed;
}

function stripTimestamp_(obj) {
  if (!obj) return obj;
  return {
    companyName: obj.companyName || '',
    ownerPin: obj.ownerPin || '',
    ownerPhone: obj.ownerPhone || '',
    customLogo: obj.customLogo || '',
    workers: Array.isArray(obj.workers) ? obj.workers : []
  };
}

function readTabJson_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() === 0) return '';
  var vals = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  return vals.map(function(r) { return r[0] || ''; }).join('');
}

function readTabSummary_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() === 0) return '';
  return String(sheet.getRange(1, 2).getValue() || '');
}

function writeTabJson_(ss, name, jsonStr, summary) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  sheet.clearContents();
  var chunks = [];
  for (var i = 0; i < jsonStr.length; i += CHUNK_SIZE) {
    chunks.push([jsonStr.slice(i, i + CHUNK_SIZE)]);
  }
  if (chunks.length > 0) {
    sheet.getRange(1, 1, chunks.length, 1).setValues(chunks);
  }
  if (summary) {
    sheet.getRange(1, 2).setValue(summary);
  }
}

function buildSummary_(tag, obj) {
  var count = (obj && Array.isArray(obj.workers)) ? obj.workers.length : 0;
  var ts = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') + ' IST';
  return tag + ' | ' + ts + ' | ' + count + ' workers';
}

function readBackupMeta_(ss, name, label) {
  var raw = readTabJson_(ss, name);
  if (!raw) return { exists: false, label: label, summary: 'Empty', workerCount: 0 };
  var summary = readTabSummary_(ss, name);
  var parsed = parseJsonSafe_(raw);
  return {
    exists: true,
    label: label,
    summary: summary || 'Saved',
    workerCount: (parsed && Array.isArray(parsed.workers)) ? parsed.workers.length : 0
  };
}

function parseJsonSafe_(raw) {
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (_) { return null; }
}

function clearCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var count = Number(cache.get(CACHE_KEY_PREFIX + 'count') || 0);
    var keys = [CACHE_KEY_PREFIX + 'count'];
    for (var i = 0; i < Math.max(count, 8); i++) keys.push(CACHE_KEY_PREFIX + i);
    cache.removeAll(keys);
  } catch (_) {}
}

function readCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var count = Number(cache.get(CACHE_KEY_PREFIX + 'count') || 0);
    if (!count || count < 1) return '';
    var keys = [];
    for (var i = 0; i < count; i++) keys.push(CACHE_KEY_PREFIX + i);
    var map = cache.getAll(keys);
    var out = '';
    for (var j = 0; j < count; j++) {
      if (!map[keys[j]]) return '';
      out += map[keys[j]];
    }
    return out;
  } catch (_) {
    return '';
  }
}

function writeCache_(jsonStr) {
  clearCache_();
  try {
    var cache = CacheService.getScriptCache();
    var count = Math.ceil(jsonStr.length / CACHE_CHUNK_CHARS);
    var entries = {};
    entries[CACHE_KEY_PREFIX + 'count'] = String(count);
    for (var i = 0; i < count; i++) {
      entries[CACHE_KEY_PREFIX + i] = jsonStr.slice(i * CACHE_CHUNK_CHARS, (i + 1) * CACHE_CHUNK_CHARS);
    }
    cache.putAll(entries, CACHE_TTL_SEC);
  } catch (_) {
    clearCache_();
  }
}

function sendJson_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================================
 * PUSH NOTIFICATIONS & DAILY 7:30 PM HAJIRI WORKER REMINDER TRIGGER
 * Setup closed-app push:
 *  - Option A (Free app): Set NTFY_TOPIC = 'your-secret-topic' below & subscribe in ntfy app
 *  - Option B (Native PWA Push): Deploy push-relay-worker.js & set PUSH_RELAY_URL + PUSH_RELAY_SECRET
 *  - Daily Reminder: Extensions -> Apps Script -> Triggers -> Add Trigger -> dailyHajiriReminder -> Time-driven -> Day timer 7pm-8pm
 * ============================================================================ */
function savePushSub_(ss, body) {
  if (!body || !body.subscription || !body.subscription.endpoint) {
    return { status: 'error', message: 'Missing push subscription' };
  }
  var sheet = ss.getSheetByName('PushSubs');
  if (!sheet) {
    sheet = ss.insertSheet('PushSubs');
    sheet.getRange(1, 1, 1, 6).setValues([['Endpoint', 'Role', 'WorkerId', 'SubscriptionJSON', 'UpdatedAt', 'Lang']]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < 6) {
    sheet.getRange(1, 1, 1, 6).setValues([['Endpoint', 'Role', 'WorkerId', 'SubscriptionJSON', 'UpdatedAt', 'Lang']]);
    sheet.setFrozenRows(1);
  }
  var ep = String(body.subscription.endpoint);
  var role = String(body.role || 'guest');
  var workerId = String(body.workerId || '');
  var lang = (String(body.lang || '').toLowerCase() === 'en') ? 'en' : 'hi';
  var subJson = JSON.stringify(body.subscription);
  var nowStr = new Date().toISOString();
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var rows = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === ep) {
        sheet.getRange(i + 2, 1, 1, 6).setValues([[ep, role, workerId, subJson, nowStr, lang]]);
        return { status: 'ok', updated: true, lang: lang };
      }
    }
  }
  sheet.appendRow([ep, role, workerId, subJson, nowStr, lang]);
  return { status: 'ok', saved: true, lang: lang };
}

function getPushConfig_() {
  var props = PropertiesService.getScriptProperties();
  return {
    relayUrl: String(props.getProperty('PUSH_RELAY_URL') || PUSH_RELAY_URL || '').trim(),
    relaySecret: String(props.getProperty('PUSH_RELAY_SECRET') || PUSH_RELAY_SECRET || '').trim(),
    ntfyTopic: String(props.getProperty('NTFY_TOPIC') || NTFY_TOPIC || '').trim()
  };
}

function dispatchPush_(ss, msgSpec, bodyStr, targetRole, targetWorkerId, tag) {
  var cfg = getPushConfig_();
  var isLocalized = msgSpec && typeof msgSpec === 'object' && (msgSpec.hi || msgSpec.en);
  var fallbackTitle = isLocalized ? ((msgSpec.hi && msgSpec.hi.title) || (msgSpec.en && msgSpec.en.title) || 'Vish Contractors') : String(msgSpec || 'Vish Contractors');
  var fallbackBody = isLocalized ? ((msgSpec.hi && msgSpec.hi.body) || (msgSpec.en && msgSpec.en.body) || '') : String(bodyStr || '');

  if (cfg.ntfyTopic) {
    try {
      UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(cfg.ntfyTopic), {
        method: 'post',
        payload: fallbackBody,
        headers: { 'Title': fallbackTitle, 'Tags': 'bell' },
        muteHttpExceptions: true
      });
    } catch (_) {}
  }
  if (!cfg.relayUrl) return { ok: false, error: 'Missing PUSH_RELAY_URL', totalSubs: 0 };
  var sheet = ss.getSheetByName('PushSubs');
  if (!sheet || sheet.getLastRow() <= 1) return { ok: true, totalSubs: 0, sent: 0 };
  var numCols = Math.max(4, Math.min(6, sheet.getLastColumn()));
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  var byLang = { hi: [], en: [] };
  rows.forEach(function(r) {
    var role = String(r[1] || '');
    var wid = String(r[2] || '');
    var matchRole = !targetRole || role === targetRole;
    var matchWorker = !targetWorkerId || wid === targetWorkerId;
    if (matchRole && matchWorker && r[3]) {
      var l = (r.length >= 6 && String(r[5] || '').toLowerCase() === 'en') ? 'en' : 'hi';
      try { byLang[l].push(JSON.parse(r[3])); } catch (_) {}
    }
  });
  var totalSubs = byLang.hi.length + byLang.en.length;
  if (totalSubs === 0) return { ok: true, totalSubs: 0, sent: 0 };

  var totalSent = 0;
  var batches = [];
  ['hi', 'en'].forEach(function(l) {
    var subs = byLang[l];
    if (subs.length === 0) return;
    var msg = isLocalized ? (msgSpec[l] || msgSpec.hi || msgSpec.en) : { title: fallbackTitle, body: fallbackBody };
    try {
      var resp = UrlFetchApp.fetch(cfg.relayUrl, {
        method: 'post',
        contentType: 'application/json',
        headers: cfg.relaySecret ? { 'X-Relay-Secret': cfg.relaySecret } : {},
        payload: JSON.stringify({
          subscriptions: subs,
          payload: {
            title: msg.title,
            body: msg.body,
            tag: (tag || 'vc-hajiri') + '-' + l,
            url: 'https://rohit430.github.io/vish-contractors-hajiri/'
          }
        }),
        muteHttpExceptions: true
      });
      var code = resp.getResponseCode();
      var parsed = null;
      try { parsed = JSON.parse(resp.getContentText()); } catch (_) {}
      if (parsed && typeof parsed.sent === 'number') totalSent += parsed.sent;
      batches.push({ lang: l, status: code, count: subs.length, relay: parsed || resp.getContentText() });
    } catch (err) {
      batches.push({ lang: l, count: subs.length, error: String(err) });
    }
  });
  return { ok: true, totalSubs: totalSubs, sent: totalSent, batches: batches };
}

function sendAllHajiriSamples_(ss) {
  var ts = Date.now();
  return [
    dispatchPush_(ss, {
      hi: { title: 'आज की हाज़िरी बाकी है', body: 'अपना हाज़िरी कार्ड खोलकर आज की हाज़िरी लगाएं।' },
      en: { title: 'Daily Hajiri Reminder', body: "Open your Hajiri Card to mark today's attendance." }
    }, '', '', '', 'vc-sample-rem-' + ts),
    dispatchPush_(ss, {
      hi: { title: 'हाज़िरी मंज़ूरी बाकी', body: 'राहुल ने आज की हाज़िरी मंज़ूरी के लिए भेजी है।' },
      en: { title: 'Hajiri Approval Needed', body: 'Rahul submitted attendance for review.' }
    }, '', '', '', 'vc-sample-pend-' + ts),
    dispatchPush_(ss, {
      hi: { title: 'हाज़िरी मंज़ूर हो गई', body: 'राहुल — आपकी आज की हाज़िरी अपडेट हो गई।' },
      en: { title: 'Attendance Approved', body: 'Rahul — your attendance has been updated.' }
    }, '', '', '', 'vc-sample-appr-' + ts),
    dispatchPush_(ss, {
      hi: { title: '₹1,000 पेमेंट दर्ज', body: 'राहुल — आपके खाते में ₹1,000 (UPI) जोड़े गए।' },
      en: { title: '₹1,000 Advance Logged', body: 'Rahul — ₹1,000 (UPI) recorded on your card.' }
    }, '', '', '', 'vc-sample-adv-' + ts)
  ];
}

function sendSampleNotification() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var res = sendAllHajiriSamples_(ss);
  Logger.log(JSON.stringify(res));
  return res;
}

function notifyHajiriEvents_(ss, prevObj, nextObj) {
  if (!prevObj || !nextObj || !Array.isArray(nextObj.workers)) return;
  var prevMap = {};
  (Array.isArray(prevObj.workers) ? prevObj.workers : []).forEach(function(w) { if (w && w.id) prevMap[w.id] = w; });
  var ledgerAdded = [];
  var ledgerAtt = [];

  nextObj.workers.forEach(function(nw) {
    if (!nw || nw.isClosed) return;
    var pw = prevMap[nw.id];
    var wName = String(nw.name || nw.nameEn || nw.nameHi || 'Worker');
    var wHi = String(nw.nameHi || nw.name || 'कारीगर');

    if (!pw) {
      ledgerAdded.push({ id: nw.id, name: wName });
      if (nw.attendance && Object.keys(nw.attendance).length > 0) {
        ledgerAtt.push({ id: nw.id, name: wName });
      }
      return;
    }

    var pAtt = (pw.attendance && typeof pw.attendance === 'object') ? pw.attendance : {};
    var nAtt = (nw.attendance && typeof nw.attendance === 'object') ? nw.attendance : {};
    var pKeys = Object.keys(pAtt);
    var nKeys = Object.keys(nAtt);
    var attChanged = nKeys.length !== pKeys.length;
    if (!attChanged) {
      for (var ak = 0; ak < nKeys.length; ak++) {
        if (nAtt[nKeys[ak]] !== pAtt[nKeys[ak]]) { attChanged = true; break; }
      }
    }
    if (attChanged) {
      ledgerAtt.push({ id: nw.id, name: wName });
    }

    var pPendMap = pw.pendingAttendance || {};
    var nPendMap = nw.pendingAttendance || {};
    var pPendKeys = Object.keys(pPendMap);
    var pPend = pPendKeys.length;
    var nPend = Object.keys(nPendMap).length;
    if (nPend > pPend) {
      dispatchPush_(ss, {
        hi: { title: 'हाज़िरी मंज़ूरी बाकी', body: wHi + ' ने हाज़िरी मंज़ूरी के लिए भेजी है।' },
        en: { title: 'Hajiri Approval Needed', body: wName + ' submitted attendance for review.' }
      }, '', 'owner', '', 'vc-pend-' + nw.id);
    } else if (nPend < pPend) {
      var anyApproved = false;
      for (var pk = 0; pk < pPendKeys.length; pk++) {
        var pd = pPendKeys[pk];
        if (!nPendMap[pd] && nAtt[pd]) {
          anyApproved = true;
          break;
        }
      }
      if (anyApproved) {
        dispatchPush_(ss, {
          hi: { title: 'हाज़िरी मंज़ूर हो गई', body: wHi + ' — आपकी हाज़िरी मंज़ूर हो गई।' },
          en: { title: 'Attendance Approved', body: wName + ' — your attendance was approved.' }
        }, '', 'worker', nw.id, 'vc-appr-' + nw.id);
      } else {
        dispatchPush_(ss, {
          hi: { title: 'हाज़िरी अस्वीकार', body: wHi + ' — भेजी गई हाज़िरी अस्वीकार कर दी गई।' },
          en: { title: 'Attendance Rejected', body: wName + ' — submitted attendance was rejected.' }
        }, '', 'worker', nw.id, 'vc-appr-' + nw.id);
      }
    }
    var pAdv = Array.isArray(pw.advances) ? pw.advances.length : 0;
    var nAdv = Array.isArray(nw.advances) ? nw.advances.length : 0;
    if (nAdv > pAdv) {
      if (!attChanged) {
        ledgerAtt.push({ id: nw.id, name: wName });
      }
      var lastAdv = nw.advances[nw.advances.length - 1];
      var amtText = lastAdv && lastAdv.amount ? ('₹' + lastAdv.amount) : '';
      var modeStr = lastAdv && lastAdv.mode ? (' (' + String(lastAdv.mode).toUpperCase() + ')') : '';
      dispatchPush_(ss, {
        hi: { title: amtText + ' पेमेंट दर्ज', body: wHi + ' — खाते में ' + amtText + modeStr + ' दर्ज हुए।' },
        en: { title: amtText + ' Advance Logged', body: wName + ' — ' + amtText + modeStr + ' recorded on your card.' }
      }, '', 'worker', nw.id, 'vc-adv-' + nw.id);
    }
  });

  if ((ledgerAdded.length > 0 || ledgerAtt.length > 0) && SITELEDGER_EXEC_URL) {
    try {
      UrlFetchApp.fetch(SITELEDGER_EXEC_URL, {
        method: 'post',
        contentType: 'text/plain;charset=utf-8',
        payload: JSON.stringify({
          action: 'hajiriEvent',
          secret: PUSH_RELAY_SECRET,
          addedWorkers: ledgerAdded,
          attUpdates: ledgerAtt
        }),
        muteHttpExceptions: true
      });
    } catch (_) {}
  }
}

function dailyHajiriReminder() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var raw = readTabJson_(ss, 'AppData');
  var parsed = parseJsonSafe_(raw);
  if (!parsed || !Array.isArray(parsed.workers)) return;
  var todayYmd = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  var missingNamesEn = [];
  var missingNamesHi = [];
  parsed.workers.forEach(function(w) {
    if (!w || w.isClosed) return;
    var hasAtt = w.attendance && w.attendance[todayYmd];
    var hasPend = w.pendingAttendance && w.pendingAttendance[todayYmd];
    if (!hasAtt && !hasPend) {
      var wName = String(w.name || w.nameEn || w.nameHi || 'Worker');
      var wHi = String(w.nameHi || w.name || 'कारीगर');
      missingNamesEn.push(wName);
      missingNamesHi.push(wHi);
      dispatchPush_(ss, {
        hi: { title: 'आज की हाज़िरी बाकी है', body: wHi + ' — अपना हाज़िरी कार्ड खोलकर आज की हाज़िरी लगाएं।' },
        en: { title: 'Daily Hajiri Reminder', body: wName + " — open your Hajiri Card to mark today's attendance." }
      }, '', 'worker', w.id, 'vc-rem-' + todayYmd);
    }
  });
  if (missingNamesEn.length > 0) {
    dispatchPush_(ss, {
      hi: { title: 'आज की हाज़िरी रिपोर्ट', body: missingNamesHi.length + ' कारीगरों की हाज़िरी अभी बाकी है: ' + missingNamesHi.join(', ') },
      en: { title: 'Daily Hajiri Summary', body: missingNamesEn.length + ' worker(s) still pending today: ' + missingNamesEn.join(', ') }
    }, '', 'owner', '', 'vc-owner-rem-' + todayYmd);
  }
}
