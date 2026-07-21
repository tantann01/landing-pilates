// ============================================================
// MARINA PILATES - LUU DANG KY TAP THU VAO GOOGLE SHEET
// Nhan POST { event: 'lead', secret, ... } tu form dang ky trong index.html
// Ghi 1 hang vao sheet 'Leads'.
//
// KHONG forward di dau, KHONG goi Meta CAPI, KHONG luu tracking cookie/IP/UA.
// Storage nay la diem cuoi - data dung o Sheet.
// ============================================================

// ===== CONFIG - DA KHOP SAN VOI GAS_SECRET trong index.html =====
// Neu muon doi sang chuoi khac, nho sua ca 2 noi (o day va bien GAS_SECRET trong index.html).
var SECRET_TOKEN = '91371cb773651a6e54d48db4ab8853f85505aaa3';

// So request toi da tu 1 so dien thoai trong 1 gio (chong spam re-submit). 0 = tat.
var RATE_LIMIT_PER_HOUR = 10;

// Ten sheet (tab) - PHAI khop CHINH XAC (phan biet hoa/thuong) voi ten tab trong spreadsheet.
var SHEET_LEADS = 'Leads';

// Thu tu cot trong sheet 'Leads'.
var LEAD_HEADERS = [
  'timestamp_server',
  'fullname', 'email', 'phone',
  'facility', 'goal', 'timeslot', 'agree',
  'code', 'timestamp',
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'ref', 'fbclid',
  'extra_json'
];

// Truong DROP - khong luu Sheet (khong dung tracking metadata CAPI voi storage nay).
var DROPPED_KEYS = {
  'event': true, 'event_id': true, 'event_time': true,
  'event_name_meta': true, 'event_name': true,
  'event_source_url': true, 'page_url': true, 'page_referrer': true,
  'action_source': true, 'fbc': true, 'fbp': true,
  'client_user_agent': true, 'client_ip_address': true
};

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents || '{}');
    var event = payload.event || '';

    if (!SECRET_TOKEN || SECRET_TOKEN === 'CHANGE-ME-TO-RANDOM-32-CHAR-STRING') {
      return json({ status: 'error', message: 'Server chua cau hinh SECRET_TOKEN' });
    }
    if (payload.secret !== SECRET_TOKEN) {
      return json({ status: 'error', message: 'Invalid secret' });
    }
    delete payload.secret;

    if (event === 'lead') {
      if (RATE_LIMIT_PER_HOUR > 0 && payload.phone) {
        var rl = checkRateLimit(String(payload.phone).trim());
        if (!rl.ok) {
          return json({ status: 'error', message: 'Ban vua dang ky, vui long thu lai sau.', retry_after: rl.retryAfter });
        }
      }
      return handleLead(payload);
    } else {
      return json({ status: 'error', message: 'Unknown event: ' + event });
    }
  } catch (err) {
    return json({ status: 'error', message: String(err) });
  }
}

function doGet() {
  return json({ status: 'ok', message: 'Marina Pilates lead storage endpoint is alive' });
}

function handleLead(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_LEADS);

  if (!sheet) {
    return json({
      status: 'error',
      message: 'Sheet/tab "' + SHEET_LEADS + '" khong ton tai. Kiem tra ten tab khop CHINH XAC (case-sensitive).'
    });
  }

  ensureHeaders(sheet, LEAD_HEADERS);
  p.timestamp_server = new Date();

  var known = {};
  LEAD_HEADERS.forEach(function(h){ known[h] = true; });
  var extra = {};
  Object.keys(p).forEach(function(k){
    if (DROPPED_KEYS[k]) return;
    if (!known[k]) extra[k] = p[k];
  });
  p.extra_json = Object.keys(extra).length ? JSON.stringify(extra) : '';

  var row = LEAD_HEADERS.map(function(h){
    var v = p[h];
    if (v === null || v === undefined) return '';
    if (typeof v === 'object' && !(v instanceof Date)) return sanitizeCell(JSON.stringify(v));
    if (v instanceof Date) return v;
    if (typeof v === 'boolean') return v;
    return sanitizeCell(v);
  });

  sheet.appendRow(row);
  return json({ status: 'success', message: 'Lead saved', code: p.code || '' });
}

function sanitizeCell(v) {
  if (typeof v !== 'string') v = String(v);
  if (/^[=+\-@\t\r]/.test(v)) return "'" + v;
  return v;
}

function checkRateLimit(phone) {
  var cache = CacheService.getScriptCache();
  var key = 'rl_' + phone;
  var raw = cache.get(key);
  var now = Math.floor(Date.now() / 1000);
  var windowSec = 3600;

  var record;
  if (raw) { try { record = JSON.parse(raw); } catch (e) { record = null; } }
  if (!record || (now - record.start) > windowSec) record = { start: now, count: 0 };
  record.count += 1;

  if (record.count > RATE_LIMIT_PER_HOUR) {
    return { ok: false, retryAfter: windowSec - (now - record.start) };
  }
  cache.put(key, JSON.stringify(record), windowSec);
  return { ok: true };
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function ensureHeaders(sheet, headers) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    var existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), headers.length)).getValues()[0];
    var missing = headers.filter(function(h){ return existing.indexOf(h) < 0; });
    if (missing.length) {
      var startCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
    }
  }
}
