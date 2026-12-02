/**
 * 똑딜 방문자·클릭 통계 백엔드
 * Google Apps Script + Google Sheets (100% 무료, 추가 과금 없음)
 *
 * GET  ?action=log&type=visit|deal_click|openchat_click|deal_like|deal_unlike|share&vid=&deal_id=&deal_title=&partner=&ref=
 * GET  ?action=stats&days=7|14|30|all[&callback=jsonpFn]
 *
 * 2026-11-29 — 상품 카드 ❤️ 좋아요 집계 추가 (deal_like / deal_unlike, summary.totalLikes, deals[].likes).
 * 2026-12-02 — 공유 버튼 집계 추가 (share, summary.totalShares, deals[].shares). type=share 가 없으면
 *              서버는 {"ok":false,"error":"invalid type"}만 돌려주고 아무것도 기록하지 않습니다(오류 없음).
 * 이 파일을 Apps Script 편집기에 붙여넣고 '배포 > 배포 관리 > 편집 > 새 버전'으로 재배포해야 라이브에 반영됩니다.
 */

var SHEET_NAME = 'events';
var SPREADSHEET_NAME = '똑딜 방문자 통계';
var HEADERS = ['timestamp', 'date', 'type', 'vid', 'deal_id', 'deal_title', 'partner', 'ref'];
var TYPES = ['visit', 'deal_click', 'openchat_click', 'deal_like', 'deal_unlike', 'share'];
var TZ = 'Asia/Seoul';
var DATE_FMT = 'yyyy-MM-dd';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var action = String(p.action || 'stats');
  try {
    if (action === 'log') {
      return logEvent_(p);
    }
    return jsonOut_(buildStats_(p.days), String(p.callback || ''));
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  return doGet(e);
}

function jsonOut_(obj, cb) {
  var body = JSON.stringify(obj);
  if (cb && /^[A-Za-z_$][A-Za-z0-9_$]{0,63}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function fmt_(date, pattern) {
  return Utilities.formatDate(date, TZ, pattern);
}

function clip_(value, max) {
  var s = String(value == null ? '' : value);
  return s.length > max ? s.substring(0, max) : s;
}

function round1_(n) {
  return Math.round(n * 10) / 10;
}

function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create(SPREADSHEET_NAME);
    try { ss.setSpreadsheetTimeZone(TZ); } catch (err) {}
    props.setProperty('SHEET_ID', ss.getId());
  }
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getName() !== SHEET_NAME && sheets[i].getLastRow() === 0) {
        try { ss.deleteSheet(sheets[i]); } catch (err) {}
      }
    }
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function logEvent_(p) {
  var type = String(p.type || '');
  if (TYPES.indexOf(type) === -1) {
    return jsonOut_({ ok: false, error: 'invalid type' });
  }
  var now = new Date();
  var row = [
    fmt_(now, 'yyyy-MM-dd HH:mm:ss'),
    fmt_(now, DATE_FMT),
    type,
    clip_(p.vid, 64),
    clip_(p.deal_id, 120),
    clip_(p.deal_title, 200),
    clip_(p.partner, 30),
    clip_(p.ref, 60)
  ];
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {}
  try {
    getSheet_().appendRow(row);
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
  return jsonOut_({ ok: true });
}

function dateStr_(v) {
  if (v instanceof Date) return fmt_(v, DATE_FMT);
  var s = String(v == null ? '' : v);
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  return '';
}

function addDays_(dateString, n) {
  var parts = dateString.split('-');
  var d = new Date(Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])));
  d = new Date(d.getTime() + n * 86400000);
  return d.toISOString().substring(0, 10);
}

function readRows_() {
  var sheet = getSheet_();
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i];
    var date = dateStr_(v[1]);
    if (!date) continue;
    out.push({
      timestamp: String(v[0] == null ? '' : v[0]),
      date: date,
      type: String(v[2] == null ? '' : v[2]).trim(),
      vid: String(v[3] == null ? '' : v[3]),
      deal_id: String(v[4] == null ? '' : v[4]),
      deal_title: String(v[5] == null ? '' : v[5]),
      partner: String(v[6] == null ? '' : v[6]),
      ref: String(v[7] == null ? '' : v[7])
    });
  }
  return out;
}

function buildStats_(daysRaw) {
  var rows = readRows_();
  var today = fmt_(new Date(), DATE_FMT);
  var raw = String(daysRaw == null ? '' : daysRaw).toLowerCase();
  var all = raw === 'all';
  var days = parseInt(raw, 10);
  if (!days || isNaN(days) || days < 1) days = 14;
  if (days > 730) days = 730;
  var start = all ? '' : addDays_(today, -(days - 1));

  var visits = 0;
  var dealClicks = 0;
  var openchatClicks = 0;
  var likesTotal = 0;
  var sharesTotal = 0;
  var uniq = {};
  var daily = {};
  var deals = {};
  var refs = {};
  var minDate = today;

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r.date || r.date > today) continue;
    if (!all && r.date < start) continue;
    if (r.date < minDate) minDate = r.date;
    if (!daily[r.date]) daily[r.date] = { visits: 0, uv: {}, dealClicks: 0, openchatClicks: 0, shares: 0 };
    if (r.vid) uniq[r.vid] = 1;
    if (r.type === 'visit') {
      visits++;
      daily[r.date].visits++;
      if (r.vid) daily[r.date].uv[r.vid] = 1;
      var src = r.ref || '직접 유입';
      refs[src] = (refs[src] || 0) + 1;
    } else if (r.type === 'deal_click') {
      dealClicks++;
      daily[r.date].dealClicks++;
      var key = r.deal_id || r.deal_title || 'unknown';
      if (!deals[key]) {
        deals[key] = { deal_id: r.deal_id, deal_title: r.deal_title, partner: r.partner, clicks: 0 };
      }
      deals[key].clicks++;
      if (!deals[key].deal_title && r.deal_title) deals[key].deal_title = r.deal_title;
      if (!deals[key].partner && r.partner) deals[key].partner = r.partner;
    } else if (r.type === 'openchat_click') {
      openchatClicks++;
      daily[r.date].openchatClicks++;
    } else if (r.type === 'share') {
      sharesTotal++;
      daily[r.date].shares++;
      /* 상품 카드 공유만 상품별로 집계합니다(사이트 전체 공유는 합계만). */
      if (r.deal_id || r.deal_title) {
        var shkey = r.deal_id || r.deal_title;
        if (!deals[shkey]) {
          deals[shkey] = { deal_id: r.deal_id, deal_title: r.deal_title, partner: r.partner, clicks: 0, shares: 0 };
        }
        if (!deals[shkey].deal_title && r.deal_title) deals[shkey].deal_title = r.deal_title;
        if (!deals[shkey].partner && r.partner) deals[shkey].partner = r.partner;
        deals[shkey].shares = (deals[shkey].shares || 0) + 1;
      }
    } else if (r.type === 'deal_like' || r.type === 'deal_unlike') {
      var lkey = r.deal_id || r.deal_title || 'unknown';
      if (!deals[lkey]) {
        deals[lkey] = { deal_id: r.deal_id, deal_title: r.deal_title, partner: r.partner, clicks: 0, likes: 0 };
      }
      if (!deals[lkey].deal_title && r.deal_title) deals[lkey].deal_title = r.deal_title;
      if (!deals[lkey].partner && r.partner) deals[lkey].partner = r.partner;
      if (r.type === 'deal_like') {
        deals[lkey].likes++;
        likesTotal++;
      } else {
        deals[lkey].likes--;
        likesTotal--;
      }
    }
  }

  var from = all ? minDate : start;
  if (!from) from = today;
  var series = [];
  var cursor = from;
  var guard = 0;
  while (cursor <= today && guard < 400) {
    var day = daily[cursor];
    series.push({
      date: cursor,
      visits: day ? day.visits : 0,
      uniqueVisitors: day ? Object.keys(day.uv).length : 0,
      dealClicks: day ? day.dealClicks : 0,
      openchatClicks: day ? day.openchatClicks : 0,
      shares: day ? day.shares : 0
    });
    cursor = addDays_(cursor, 1);
    guard++;
  }

  var dealList = [];
  for (var k in deals) {
    if (deals.hasOwnProperty(k)) dealList.push(deals[k]);
  }
  dealList.sort(function (a, b) { return (b.clicks - a.clicks) || (b.likes - a.likes); });
  for (var j = 0; j < dealList.length; j++) {
    dealList[j].likes = dealList[j].likes > 0 ? dealList[j].likes : 0;
    dealList[j].shares = dealList[j].shares > 0 ? dealList[j].shares : 0;
    dealList[j].ctr = visits ? round1_(dealList[j].clicks / visits * 100) : 0;
  }
  if (likesTotal < 0) likesTotal = 0;

  var refList = [];
  for (var s in refs) {
    if (refs.hasOwnProperty(s)) refList.push({ source: s, count: refs[s] });
  }
  refList.sort(function (a, b) { return b.count - a.count; });

  return {
    ok: true,
    generatedAt: fmt_(new Date(), 'yyyy-MM-dd HH:mm:ss'),
    period: { days: all ? 'all' : days, start: from, end: today },
    summary: {
      totalVisits: visits,
      uniqueVisitors: Object.keys(uniq).length,
      totalDealClicks: dealClicks,
      totalOpenchatClicks: openchatClicks,
      totalLikes: likesTotal,
      totalShares: sharesTotal,
      dealCtr: visits ? round1_(dealClicks / visits * 100) : 0,
      openchatCtr: visits ? round1_(openchatClicks / visits * 100) : 0
    },
    daily: series,
    deals: dealList,
    referrers: refList
  };
}
