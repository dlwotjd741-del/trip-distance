/**
 * 출장 거리 대장 - 저장 서버 (Google Apps Script)
 * 1) script.google.com 새 프로젝트에 이 코드를 붙여넣고 저장
 *    HTML 파일 'index' 를 추가해 index.html 내용도 붙여넣기
 * 2) setup 을 [실행] → 내 드라이브에 '출장 거리 대장' 시트가 생기고, '설정' 탭에 접속 비밀번호가 적힘
 * 3) 배포 > 새 배포 > 웹 앱 (실행: 나, 액세스: 모든 사용자)
 */
var LOG = '출장기록', PLACES = '장소별거리', TRASH = '삭제된기록', CONF = '설정', PROJ = '사업목록';
var HEAD = ['일시', '출장자', '장소', '거리(km)', '목적', '내용', 'ID', '사업명'];

function setup() {
  var P = PropertiesService.getScriptProperties(), id = P.getProperty('SHEET_ID');
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('출장 거리 대장');
  if (!id) P.setProperty('SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone('Asia/Seoul');
  [[LOG, HEAD], [PLACES, ['장소', '거리(km)']], [TRASH, HEAD], [CONF, ['항목', '값']]].forEach(function (x) {
    if (ss.getSheetByName(x[0])) return;
    var s = ss.insertSheet(x[0]);
    s.getRange(1, 1, 1, x[1].length).setValues([x[1]]).setBackground('#fcd5b4').setFontWeight('bold');
    s.setFrozenRows(1);
    if (x[0] === PLACES) s.getRange(2, 1, 6, 2).setValues([['김천시청', 200], ['영주시청', 300], ['경북도청', 300], ['성주군청', 150], ['대구일원', 100], ['봉화군청', 400]]);
    if (x[0] === CONF) s.getRange(2, 1, 1, 2).setValues([['접속 비밀번호', "'" + Utilities.getUuid().replace(/-/g, '').slice(0, 10)]]);
  });
  if (!id) ss.deleteSheet(ss.getSheets()[0]); // 처음부터 있던 빈 시트
  console.log('시트 주소: ' + ss.getUrl());
}

function doGet() { // 화면(index.html)을 바로 보여 줌
  return HtmlService.createHtmlOutputFromFile('index').setTitle('경산팀 출장대장').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    var q = JSON.parse(e.postData.contents);
    var cache = CacheService.getScriptCache(), ss = null, pw = cache.get('pw');
    var open = function () { return ss || (ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'))); };
    if (!pw || String(q.pw || '') !== pw) { // 기억해 둔 비밀번호와 다르면 시트에서 다시 확인
      var conf = open().getSheetByName(CONF);
      pw = conf ? String(conf.getRange(2, 2).getValue()).trim() : '';
      if (!pw) return out({ error: '시트의 설정 탭에 접속 비밀번호가 없습니다.', code: 500 });
      cache.put('pw', pw, 300);
      if (String(q.pw || '') !== pw) { Utilities.sleep(1500); return out({ error: '비밀번호가 맞지 않습니다.', code: 401 }); }
    }
    if (q.action === 'data' && !q.fresh) { // 바뀐 것이 없으면 시트를 열지 않고 바로 응답
      var hit = load(cache);
      if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
    }
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) fail('사용자가 몰려 저장하지 못했습니다. 잠시 뒤 다시 해 주세요.', 503);
    try {
      cache.remove('data2');
      var r = run(open(), q);
      SpreadsheetApp.flush();
      var d = data(ss);
      save(cache, JSON.stringify(d));
      d.result = r;
      return out(d);
    } finally { lock.releaseLock(); }
  } catch (x) {
    if (!x.code) console.error(x && x.stack || x);
    return out({ error: x.code ? x.message : '서버에서 처리하지 못했습니다.', code: x.code || 500 });
  }
}

// 목록을 압축해 최대 10분 기억 (시트를 직접 고친 내용은 화면의 [새로고침]으로 바로 반영)
function save(cache, s) {
  try { cache.put('data2', Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(s, 'text/plain', 'd')).getBytes()), 600); } catch (e) { /* 너무 크면 기억하지 않음 */ }
}
function load(cache) {
  var z = cache.get('data2');
  return z ? Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(z), 'application/x-gzip', 'd.gz')).getDataAsString('UTF-8') : null;
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fail(m, c) { var e = new Error(m); e.code = c || 400; throw e; }

function run(ss, q) {
  var log = ss.getSheetByName(LOG), pl = ss.getSheetByName(PLACES), bin = ss.getSheetByName(TRASH), t, i;
  if (q.action === 'data') return null;
  if (q.action === 'add') {
    t = clean(q.trip);
    if (!/^[\w-]{8,40}$/.test(t.id)) fail('잘못된 요청입니다.');
    if (find(log, t.id)) return null; // 같은 요청이 두 번 와도 한 번만 저장
    append(log, [t]); addPlaces(pl, [t]);
    return null;
  }
  if (q.action === 'edit') {
    t = clean(q.trip);
    if (sameRow(ss, log, t)) return null; // 이미 같은 내용으로 저장됨
    i = check(log, t.id, q.ver);
    if (q.trip.project === undefined) t.project = trip(log.getRange(i, 1, 1, 8).getValues()[0], ss.getSpreadsheetTimeZone()).project; // 예전 화면에서 고친 경우 사업명 유지
    log.getRange(i, 1, 1, 8).setValues([cells(t)]); addPlaces(pl, [t]);
    return null;
  }
  if (q.action === 'delete' || q.action === 'restore') {
    var a = q.action === 'delete' ? log : bin, b = a === log ? bin : log;
    if (!find(a, q.id) && find(b, q.id)) return null; // 이미 옮겨짐
    i = q.action === 'restore' ? find(bin, q.id) : check(a, q.id, q.ver); // 되돌리기는 버전 확인 불필요
    if (!i) fail('되돌릴 기록을 찾지 못했습니다.', 409);
    append(b, [trip(a.getRange(i, 1, 1, 8).getValues()[0], ss.getSpreadsheetTimeZone())]);
    a.deleteRow(i);
    return null;
  }
  if (q.action === 'import') {
    if (!Array.isArray(q.trips) || q.trips.length > 3000) fail('한 번에 3000건까지 넣을 수 있습니다.');
    var have = {}, add = [];
    read(ss, LOG).forEach(function (x) { have[base(x)] = 1; });
    q.trips.forEach(function (x, n) {
      try { x = clean(x); } catch (e) { fail((n + 1) + '번째 줄: ' + e.message); }
      if (have[base(x)]) return; // 사업명만 다른 것은 같은 기록으로 봄
      x.id = Utilities.getUuid(); add.push(x);
    });
    append(log, add); addPlaces(pl, add);
    return { added: add.length, skipped: q.trips.length - add.length };
  }
  if (q.action === 'place') {
    var v = pl.getDataRange().getValues(), name = String(q.name || '').trim(), at = 0, dup = false;
    for (i = 1; i < v.length; i++) {
      var n = String(v[i][0]).trim();
      if (q.old && n === q.old) at = i + 1; else if (n === name) dup = true;
    }
    if (q.old && !at) fail('다른 사람이 먼저 고친 장소입니다. 최신 내용을 확인해 주세요.', 409);
    if (q.remove) { if (at) pl.deleteRow(at); return null; }
    if (dup) fail('이미 등록된 장소입니다: ' + name);
    if (!name || name.length > 100 || !goodKm(q.km)) fail('장소와 거리(0~5000km)를 입력해 주세요.');
    pl.getRange(at || pl.getLastRow() + 1, 1, 1, 2).setValues([["'" + name, q.km]]);
    return null;
  }
  if (q.action === 'project') {
    var ps = projects(ss), rows = ps.getDataRange().getValues().map(function (r) { return String(r[0]).trim(); });
    if (q.names) { // 여러 개 한꺼번에 추가
      var fresh = [];
      q.names.slice(0, 200).forEach(function (n) { n = String(n).trim(); if (n && n.length <= 100 && rows.indexOf(n) < 0) { rows.push(n); fresh.push(["'" + n]); } });
      if (fresh.length) ps.getRange(ps.getLastRow() + 1, 1, fresh.length, 1).setValues(fresh);
      return { added: fresh.length };
    }
    var old = String(q.old || ''), now = String(q.name || '').trim(); i = rows.indexOf(old, 1);
    if (!old || i < 1) fail('다른 사람이 먼저 고친 사업명입니다. 최신 내용을 확인해 주세요.', 409);
    if (q.remove) { ps.deleteRow(i + 1); return null; }
    if (!now || now.length > 100) fail('사업명을 입력해 주세요.');
    if (now !== old && rows.indexOf(now) > 0) fail('이미 등록된 사업명입니다: ' + now);
    ps.getRange(i + 1, 1).setValue("'" + now);
    var m = log.getLastRow() - 1; // 이미 저장된 기록의 사업명도 함께 바꿈
    if (m > 0) {
      var col = log.getRange(2, 8, m, 1).getValues();
      col.forEach(function (r, k) { if (String(r[0]).trim() === old) log.getRange(k + 2, 8).setValue("'" + now); });
    }
    return null;
  }
  fail('알 수 없는 요청입니다.');
}

function projects(ss) {
  var s = ss.getSheetByName(PROJ);
  if (!s) {
    s = ss.insertSheet(PROJ);
    s.getRange(1, 1, 2, 1).setValues([['사업명'], ['공통사업']]);
    s.getRange(1, 1).setBackground('#fcd5b4').setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

function goodKm(k) { return typeof k === 'number' && k >= 0 && k <= 5000; }
function clean(x) {
  x = x || {};
  var t = { id: String(x.id || ''), km: x.km == null ? null : x.km };
  ['date', 'person', 'place', 'purpose', 'note', 'project'].forEach(function (k) {
    t[k] = String(x[k] == null ? '' : x[k]).trim();
    if (t[k].length > 1000) fail('내용이 너무 깁니다 (1000자까지).');
  });
  var m = t.date.match(/^(\d{4})-(\d\d)-(\d\d)$/), d = m && new Date(Date.UTC(+m[1], m[2] - 1, +m[3]));
  if (!m || d.getUTCMonth() !== m[2] - 1 || d.getUTCDate() !== +m[3]) fail('일시를 확인해 주세요.');
  if (!t.person) fail('출장자를 입력해 주세요.');
  if (t.km !== null && !goodKm(t.km)) fail('거리는 0~5000 사이 숫자로 입력해 주세요.');
  return t;
}
function base(t) { return JSON.stringify([t.date, t.person, t.place, t.km, t.purpose, t.note]); }
function key(t) { return base(t) + '|' + (t.project || ''); }
// 앞에 ' 를 붙여 수식이나 날짜로 바뀌지 않고 글자 그대로 저장
function cells(t) {
  var s = function (v) { return v ? "'" + v : ''; };
  return [t.date, s(t.person), s(t.place), t.km === null ? '' : t.km, s(t.purpose), s(t.note), s(t.id), s(t.project)];
}
function trip(r, tz) {
  var d = r[0], m;
  if (d instanceof Date) d = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  else { m = String(d).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/); d = m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : ''; }
  var k = r[3] === '' ? null : Number(String(r[3]).replace(/,|km/gi, ''));
  var t = { date: d, person: String(r[1]).trim(), place: String(r[2]).trim(), km: k === null || isNaN(k) ? null : k, purpose: String(r[4]).trim(), note: String(r[5]).trim(), id: String(r[6]), project: String(r[7] || '').trim() };
  t.ver = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, key(t), Utilities.Charset.UTF_8));
  return t;
}
function read(ss, name) {
  var s = ss.getSheetByName(name), n = s.getLastRow() - 1;
  if (n < 1) return [];
  var v = s.getRange(2, 1, n, 8).getValues(), tz = ss.getSpreadsheetTimeZone();
  v.forEach(function (r, i) { // 시트에 직접 적은 줄에는 ID를 붙여 줌
    if (!r[6] && r[0] && r[1]) { r[6] = Utilities.getUuid(); s.getRange(i + 2, 7).setValue("'" + r[6]); }
  });
  return v.filter(function (r) { return r[6] && r[0]; }).map(function (r) { return trip(r, tz); });
}
function find(s, id) {
  var n = s.getLastRow() - 1;
  if (n < 1 || !id) return 0;
  var v = s.getRange(2, 7, n, 1).getValues();
  for (var i = 0; i < n; i++) if (String(v[i][0]) === id) return i + 2;
  return 0;
}
function sameRow(ss, s, t) {
  var i = find(s, t.id);
  return i && key(trip(s.getRange(i, 1, 1, 8).getValues()[0], ss.getSpreadsheetTimeZone())) === key(t);
}
function check(s, id, ver) {
  var i = find(s, id);
  if (!i || trip(s.getRange(i, 1, 1, 8).getValues()[0], s.getParent().getSpreadsheetTimeZone()).ver !== ver) fail('다른 사람이 먼저 고친 기록입니다. 최신 내용을 확인한 뒤 다시 고쳐 주세요.', 409);
  return i;
}
function append(s, list) {
  if (!list.length) return;
  var at = s.getLastRow() + 1;
  if (at + list.length - 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), at + list.length - 1 - s.getMaxRows());
  s.getRange(at, 1, list.length, 1).setNumberFormat('yyyy.mm.dd');
  s.getRange(at, 1, list.length, 8).setValues(list.map(cells));
  if (s.getRange(1, 8).getValue() === '') s.getRange(1, 8).setValue('사업명').setBackground('#fcd5b4').setFontWeight('bold');
}
function addPlaces(s, list) {
  var have = {}, add = [];
  s.getDataRange().getValues().forEach(function (r) { have['_' + String(r[0]).trim()] = 1; });
  list.forEach(function (t) { if (t.place && t.km !== null && !have['_' + t.place]) { have['_' + t.place] = 1; add.push(["'" + t.place, t.km]); } });
  if (!add.length) return;
  var at = s.getLastRow() + 1;
  if (at + add.length - 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), add.length);
  s.getRange(at, 1, add.length, 2).setValues(add);
}
function data(ss) {
  return {
    trips: read(ss, LOG),
    projects: projects(ss).getDataRange().getValues().slice(1).map(function (r) { return String(r[0]).trim(); }).filter(String),
    places: ss.getSheetByName(PLACES).getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== '' && r[1] !== '' && !isNaN(r[1]); }).map(function (r) { return { name: String(r[0]).trim(), km: Number(r[1]) }; })
  };
}
