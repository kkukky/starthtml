/**
 * A+에셋 영업관리 — 구글 시트용 Apps Script
 * 사용법은 함께 드린 설치 안내를 보세요.
 * 시트 맨 위 메뉴 [확장 프로그램 > Apps Script]에 이 코드를 붙여 넣고 저장합니다.
 */
var TZ = 'Asia/Seoul';
var TAB = { P: '설계사', C: '고객', T: '할일', F: '피드백', L: '변경이력', E: '교육', K: '바로가기' };
var HEAD = {
  '설계사': ['코드', '이름', '역할', '담당지점장', '사용', '테마'],
  '고객': ['id', '설계사', '이름', '관계', '도움', '단계', '순서', '삭제', '수정일', '구분'],
  '할일': ['id', '고객id', '설계사', '내용', '날짜', '완료', '삭제'],
  '피드백': ['id', '고객id', '작성자', '내용', '작성일', '확인', '삭제', '숨김'],
  '변경이력': ['시각', '누가', '내용'],
  '교육': ['id', '제목', '영상ID', '등록자', '등록일', '순서', '삭제'],
  '바로가기': ['설계사', '묶음', '이름', '주소', '순서']
};
var KINDS = ['미정', '가족', '지인', 'DB콜', '개척', '소개', '기타'];
function kind_(v) { v = String(v == null ? '' : v).trim(); return KINDS.indexOf(v) >= 0 ? v : '미정'; }
var LIM = { name: 20, rel: 20, help: 60, task: 100, fb: 120, log: 120 };

/* ───────── 시트 메뉴 ───────── */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('영업관리')
    .addItem('처음 설정 (탭 만들기)', 'setup')
    .addItem('코드 없는 설계사에게 코드 만들기', 'fillCodes')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var first = ss.getSheets()[0];
  Object.keys(HEAD).forEach(function (name) {
    var s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    var w = HEAD[name].length;
    s.getRange(1, 1, s.getMaxRows(), w).setNumberFormat('@');   // 모든 칸을 글자로 (수식 방지)
    s.getRange(1, 1, 1, w).setValues([HEAD[name]]).setFontWeight('bold').setBackground('#e6e6e9');
    s.setFrozenRows(1);
  });
  if (first && first.getName() !== TAB.P && ss.getSheetByName(first.getName()) && first.getLastRow() === 0 &&
      ss.getSheets().length > 1 && ['시트1', 'Sheet1'].indexOf(first.getName()) >= 0) ss.deleteSheet(first);
  var p = ss.getSheetByName(TAB.P);
  if (p.getLastRow() < 2) {
    var code = newCode_();
    p.getRange(2, 1, 1, 5).setValues([[code, '관리자', '관리자', '', 'Y']]);
    SpreadsheetApp.getUi().alert('설정이 끝났습니다.\n\n관리자 코드: ' + code +
      '\n\n[설계사] 탭에서 이름·역할·담당지점장을 고치고, 설계사를 한 줄씩 추가하세요.');
  } else {
    SpreadsheetApp.getUi().alert('탭을 확인했습니다. 이미 있는 내용은 그대로 두었습니다.');
  }
}

function fillCodes() {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.P);
  var last = s.getLastRow(), n = 0;
  if (last < 2) return;
  var rng = s.getRange(2, 1, last - 1, 5), v = rng.getValues();
  v.forEach(function (r) {
    if (String(r[1]).trim() && !String(r[0]).trim()) { r[0] = newCode_(); if (!String(r[4]).trim()) r[4] = 'Y'; n++; }
  });
  rng.setValues(v);
  SpreadsheetApp.getUi().alert(n + '명에게 코드를 만들었습니다.');
}

function newCode_() {
  var a = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', c = '';
  for (var i = 0; i < 8; i++) c += a.charAt(Math.floor(Math.random() * a.length));
  return c;
}

/* ───────── 웹 앱 입구 ───────── */
function doGet() { return out_({ ok: true, msg: '영업관리 서버가 작동 중입니다.' }); }

function doPost(e) {
  var res, t0 = Date.now();
  try { res = handle(JSON.parse(e.postData.contents), sheetDb_()); }
  catch (err) { console.error(err); res = { ok: false, error: '서버 오류가 났습니다.' }; }
  res.ms = Date.now() - t0;   // 서버가 요청을 처리하는 데 쓴 시간 (화면에서 전체 시간과 비교해 어디서 느린지 알 수 있다)
  return out_(res);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ───────── 핵심 처리 (시트 접근은 db로만) ───────── */
function handle(req, db) {
  req = req || {};
  if (db.throttled()) return { ok: false, error: '잠시 후 다시 시도하세요.' };
  var me = findPlanner_(db.read(TAB.P), req.code);
  if (!me) { db.fail(); return { ok: false, auth: true, error: '코드를 확인하세요.' }; }
  switch (req.action) {
    case 'load': return load_(me, db);
    case 'save': return save_(me, req, db);
    case 'feedback': return feedback_(me, req, db);
    case 'skinset': return skinset_(me, req, db);
    case 'readfb': return readfb_(me, req, db);
    case 'fbdel': return fbdel_(me, req, db);
    case 'fbhide': return fbhide_(me, req, db);
    case 'edulist': return edulist_(me, db);
    case 'eduadd': return eduadd_(me, req, db);
    case 'edudel': return edudel_(me, req, db);
    case 'edumove': return edumove_(me, req, db);
    case 'eduedit': return eduedit_(me, req, db);
    case 'linksload': return linksload_(me, db);
    case 'linkssave': return linkssave_(me, req, db);
  }
  return { ok: false, error: '알 수 없는 요청입니다.' };
}

function s_(v, n) {
  v = (v == null ? '' : String(v)).trim();
  v = v.replace(/\d{6}\s*-?\s*[1-8]\d{6}/g, '[삭제됨]').replace(/01[016789][-.\s]?\d{3,4}[-.\s]?\d{4}/g, '[삭제됨]');
  return v.slice(0, n);
}
function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function flag_(v) { return (v === true || v === 'Y' || v === 'y' || v === 'TRUE' || v === 1) ? 'Y' : ''; }
function day_(v, d) { v = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : d; }

function findPlanner_(rows, code) {
  code = String(code || '').trim().toUpperCase();
  if (!code) return null;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (String(r[0]).trim().toUpperCase() === code && String(r[4]).trim().toUpperCase() === 'Y')
      return { name: String(r[1]).trim(), role: String(r[2]).trim(), boss: String(r[3]).trim(), skin: String(r[5] || '').trim() };
  }
  return null;
}

function visibleOwners_(me, rows) {
  var out = [], self = '';
  rows.forEach(function (r) {
    var name = String(r[1]).trim(), role = String(r[2]).trim(), boss = String(r[3]).trim();
    if (String(r[4]).trim().toUpperCase() !== 'Y') return;
    if (me.role === '관리자' && name === me.name) { self = name; return; }   // 관리자는 본인 고객도 관리한다 (맨 앞)
    if (role !== '설계사') return;
    if (me.role === '관리자' || (me.role === '지점장' && boss === me.name) || (me.role === '설계사' && name === me.name)) out.push(name);
  });
  if (self) out.unshift(self);
  return out;
}

function load_(me, db) {
  var owners = visibleOwners_(me, db.read(TAB.P));
  // 빼기한 고객·할일은 본인 것만 돌려준다 (다른 사람 화면에는 안 보임)
  var C = db.read(TAB.C).filter(function (r) { return owners.indexOf(String(r[1])) >= 0 && (String(r[1]) === me.name || !String(r[7]).trim()); });
  C.sort(function (a, b) { return owners.indexOf(a[1]) - owners.indexOf(b[1]) || num_(a[6]) - num_(b[6]); });
  var ids = {};
  var customers = C.map(function (r) {
    ids[num_(r[0])] = 1;
    return { id: num_(r[0]), owner: String(r[1]), name: String(r[2]), rel: String(r[3]), help: String(r[4]), stage: num_(r[5]), at: String(r[8]), kind: kind_(r[9]), deleted: !!String(r[7]).trim() };
  });
  var tasks = db.read(TAB.T).filter(function (r) { return owners.indexOf(String(r[2])) >= 0 && (String(r[2]) === me.name || !String(r[6]).trim()); }).map(function (r) {
    var f = String(r[6]).trim();
    return { id: num_(r[0]), cust: num_(r[1]), owner: String(r[2]), text: String(r[3]), date: String(r[4]), done: !!String(r[5]).trim(), deleted: !!f, delBy: f === 'C' ? 'c' : '' };
  });
  var feedback = db.read(TAB.F).filter(function (r) { return ids[num_(r[1])] && !String(r[6]).trim(); }).map(function (r) {
    return { id: num_(r[0]), cust: num_(r[1]), by: String(r[2]), text: String(r[3]), at: String(r[4]), read: !!String(r[5]).trim(), hid: hidden_(r[7]).indexOf(me.name) >= 0 };
  });
  return { ok: true, me: me, owners: owners, customers: customers, tasks: tasks, feedback: feedback };
}

function logRows_(me, db, list) {
  (list || []).slice(0, 50).forEach(function (t) { var x = s_(t, LIM.log); if (x) db.append(TAB.L, [db.now(), me.name, x]); });
}

function save_(me, req, db) {
  if (me.role !== '설계사' && me.role !== '관리자') return { ok: false, error: '설계사와 관리자만 고객과 할일을 저장할 수 있습니다.' };
  db.lock();
  try {
    var allC = db.read(TAB.C), allT = db.read(TAB.T);
    var keepC = allC.filter(function (r) { return String(r[1]) !== me.name; }), taken = {};
    keepC.forEach(function (r) { taken[num_(r[0])] = 1; });
    // known: 이 화면이 마지막으로 시트에서 본 번호들. 시트에 있는데 이 화면이 모르는 내 고객·할일(다른 컴퓨터에서 새로 만든 것)은 지우지 않는다.
    var kn = req.known || null, knC = {}, knT = {};
    if (kn) { (kn.c || []).forEach(function (x) { knC[num_(x)] = 1; }); (kn.t || []).forEach(function (x) { knT[num_(x)] = 1; }); }
    var mine = [], mineIds = {}, skipped = [];
    (req.customers || []).slice(0, 2000).forEach(function (c) {
      var id = num_(c.id), name = s_(c.name, LIM.name);
      if (!id || !name || taken[id] || mineIds[id]) { skipped.push(String(c.name || c.id)); return; }
      mineIds[id] = 1;
      mine.push([id, me.name, name, s_(c.rel, LIM.rel), s_(c.help, LIM.help), Math.max(0, Math.min(5, Math.round(num_(c.stage)))), mine.length, flag_(c.deleted), s_(c.at, 20), kind_(c.kind)]);
    });
    var gone = {}, anyGone = false;
    allC.forEach(function (r) {
      var id = num_(r[0]);
      if (String(r[1]) !== me.name || mineIds[id]) return;
      if (kn && !knC[id]) { mineIds[id] = 1; mine.push([r[0], r[1], r[2], r[3], r[4], r[5], mine.length, r[7], r[8], r[9]]); }
      else { gone[id] = 1; anyGone = true; }
    });
    var keepT = allT.filter(function (r) { return String(r[2]) !== me.name; }), takenT = {};
    keepT.forEach(function (r) { takenT[num_(r[0])] = 1; });
    var mineT = [], seen = {}, today = db.today();
    (req.tasks || []).slice(0, 5000).forEach(function (t) {
      var id = num_(t.id), text = s_(t.text, LIM.task);
      if (!id || !text || takenT[id] || seen[id]) { skipped.push(String(t.text || t.id)); return; }
      seen[id] = 1;
      var cust = num_(t.cust); if (cust && !mineIds[cust]) cust = 0;
      mineT.push([id, cust, me.name, text, day_(t.date, today), flag_(t.done), flag_(t.deleted) ? (String(t.delBy) === 'c' ? 'C' : 'Y') : '']);
    });
    if (kn) allT.forEach(function (r) {
      var id = num_(r[0]);
      if (String(r[2]) === me.name && !seen[id] && !knT[id]) { seen[id] = 1; mineT.push(r.slice(0, 7)); }
    });
    db.write(TAB.C, keepC.concat(mine));
    // 고객 완전 삭제: 내 고객 중 이번 저장에서 빠진 고객의 피드백도 함께 지운다
    if (anyGone) db.write(TAB.F, db.read(TAB.F).filter(function (r) { return !gone[num_(r[1])]; }));
    db.write(TAB.T, keepT.concat(mineT));
    logRows_(me, db, req.log);
    return { ok: true, saved: mine.length, savedTasks: mineT.length, skipped: skipped };
  } finally { db.unlock(); }
}

function feedback_(me, req, db) {
  if (me.role === '설계사') return { ok: false, error: '지점장만 피드백을 남길 수 있습니다.' };
  var owners = visibleOwners_(me, db.read(TAB.P)).filter(function (n) { return n !== me.name; }), cid = num_(req.cust);
  var cust = db.read(TAB.C).filter(function (r) { return num_(r[0]) === cid && owners.indexOf(String(r[1])) >= 0 && !String(r[7]).trim(); })[0];
  var text = s_(req.text, LIM.fb);
  if (!cust) return { ok: false, error: '고객을 찾을 수 없습니다.' };
  if (!text) return { ok: false, error: '내용을 입력하세요.' };
  db.lock();
  try {
    db.append(TAB.F, [db.newId(), cid, me.name, text, db.now(), '', '', '']);
    logRows_(me, db, [String(cust[2]) + ' · 피드백 작성']);
  } finally { db.unlock(); }
  return load_(me, db);
}

// 내가 고른 화면 테마를 시트에 저장 → 어느 컴퓨터에서 접속해도 그 테마로 열린다
function skinset_(me, req, db) {
  var skin = String(req.skin || '').trim();
  if (!/^[a-z]{2,12}$/.test(skin)) return { ok: false, error: '테마 이름이 올바르지 않습니다.' };
  db.lock();
  try {
    var rows = db.read(TAB.P), code = String(req.code || '').trim().toUpperCase(), hit = false;
    rows.forEach(function (r) {
      if (String(r[0]).trim().toUpperCase() === code && String(r[4]).trim().toUpperCase() === 'Y') { r[5] = skin; hit = true; }
    });
    if (!hit) return { ok: false, error: '코드를 확인하세요.' };
    db.write(TAB.P, rows);
    return { ok: true };
  } finally { db.unlock(); }
}

function hidden_(v) { return String(v || '').split('|').filter(function (x) { return x; }); }

// 피드백 한 건을 고르고, 이 사람이 볼 수 있는 고객의 것인지 확인한다
function fbFind_(me, req, db, own) {
  var owners = visibleOwners_(me, db.read(TAB.P)), id = num_(req.id);
  var F = db.read(TAB.F), row = null;
  F.forEach(function (r) { if (num_(r[0]) === id && !String(r[6]).trim()) row = r; });
  if (!row) return null;
  var cust = db.read(TAB.C).filter(function (r) { return num_(r[0]) === num_(row[1]) && owners.indexOf(String(r[1])) >= 0; })[0];
  if (!cust) return null;
  if (own && me.role === '설계사' && String(cust[1]) !== me.name) return null;
  return { F: F, row: row, cust: cust };
}

// 삭제: 모두에게서 사라진다 (시트에는 삭제 표시로 남음). 설계사는 본인 고객 것만, 관리자는 전부.
function fbdel_(me, req, db) {
  if (me.role !== '설계사' && me.role !== '관리자') return { ok: false, error: '피드백은 설계사와 관리자만 삭제할 수 있습니다.' };
  db.lock();
  try {
    var h = fbFind_(me, req, db, true);
    if (!h) return { ok: false, error: '피드백을 찾을 수 없습니다.' };
    h.row[6] = 'Y';
    db.write(TAB.F, h.F);
    logRows_(me, db, [String(h.cust[2]) + ' · 피드백 삭제']);
    return { ok: true };
  } finally { db.unlock(); }
}

// 숨기기: 이 사람 화면에서만 안 보이게 한다 (다시 보이게 할 수 있음). 다른 사람에게는 그대로.
function fbhide_(me, req, db) {
  db.lock();
  try {
    var h = fbFind_(me, req, db, false);
    if (!h) return { ok: false, error: '피드백을 찾을 수 없습니다.' };
    var list = hidden_(h.row[7]).filter(function (x) { return x !== me.name; });
    if (req.hide) list.push(me.name);
    h.row[7] = list.join('|');
    db.write(TAB.F, h.F);
    return { ok: true };
  } finally { db.unlock(); }
}

function readfb_(me, req, db) {
  if (me.role !== '설계사') return { ok: false, error: '설계사만 확인 처리할 수 있습니다.' };
  db.lock();
  try {
    var mineIds = {};
    db.read(TAB.C).forEach(function (r) { if (String(r[1]) === me.name) mineIds[num_(r[0])] = 1; });
    var F = db.read(TAB.F), hit = false;
    F.forEach(function (r) { if (num_(r[0]) === num_(req.id) && mineIds[num_(r[1])]) { r[5] = 'Y'; hit = true; } });
    if (!hit) return { ok: false, error: '피드백을 찾을 수 없습니다.' };
    db.write(TAB.F, F);
    return { ok: true };
  } finally { db.unlock(); }
}


/* ───────── 보험·영업 교육 영상 (모두 보기, 관리자만 등록·삭제·순서) ───────── */
function ytId_(v) {
  v = String(v == null ? '' : v).trim();
  if (/^[A-Za-z0-9_-]{11}$/.test(v)) return v;
  var m = v.match(/(?:youtu\.be\/|youtube(?:-nocookie)?\.com\/(?:watch\?(?:[^#]*&)?v=|embed\/|shorts\/|live\/|v\/))([A-Za-z0-9_-]{11})(?![A-Za-z0-9_-])/);
  return m ? m[1] : '';
}
function eduRows_(db) {
  return db.read(TAB.E).filter(function (r) { return !String(r[6]).trim(); })
    .sort(function (a, b) { return num_(a[5]) - num_(b[5]); });
}
function edulist_(me, db) {
  var list = eduRows_(db).map(function (r) {
    return { id: num_(r[0]), title: String(r[1]), vid: String(r[2]), by: String(r[3]), at: String(r[4]) };
  });
  return { ok: true, admin: me.role === '관리자', videos: list };
}
function eduAdmin_(me) { return me.role === '관리자' ? null : { ok: false, error: '관리자만 할 수 있습니다.' }; }
function eduadd_(me, req, db) {
  var no = eduAdmin_(me); if (no) return no;
  var vid = ytId_(req.url);
  if (!vid) return { ok: false, error: '유튜브 영상 주소를 확인하세요. (재생목록 주소는 안 됩니다)' };
  db.lock();
  try {
    var all = db.read(TAB.E), top = 0;
    for (var i = 0; i < all.length; i++) {
      if (String(all[i][2]) === vid && !String(all[i][6]).trim()) return { ok: false, error: '이미 등록된 영상입니다.' };
      top = Math.max(top, num_(all[i][5]));
    }
    if (all.length >= 500) return { ok: false, error: '영상은 500개까지 등록할 수 있습니다.' };
    db.append(TAB.E, [db.newId(), s_(req.title, 80), vid, me.name, db.now(), top + 1, '']);
    logRows_(me, db, ['교육 영상 추가']);
  } finally { db.unlock(); }
  return edulist_(me, db);
}
function edudel_(me, req, db) {
  var no = eduAdmin_(me); if (no) return no;
  db.lock();
  try {
    var all = db.read(TAB.E), hit = false;
    all.forEach(function (r) { if (num_(r[0]) === num_(req.id) && !String(r[6]).trim()) { r[6] = 'Y'; hit = true; } });
    if (!hit) return { ok: false, error: '영상을 찾을 수 없습니다.' };
    db.write(TAB.E, all);
    logRows_(me, db, ['교육 영상 삭제']);
  } finally { db.unlock(); }
  return edulist_(me, db);
}
function eduedit_(me, req, db) {
  var no = eduAdmin_(me); if (no) return no;
  db.lock();
  try {
    var all = db.read(TAB.E), hit = false;
    all.forEach(function (r) { if (num_(r[0]) === num_(req.id) && !String(r[6]).trim()) { r[1] = s_(req.title, 80); hit = true; } });
    if (!hit) return { ok: false, error: '영상을 찾을 수 없습니다.' };
    db.write(TAB.E, all);
  } finally { db.unlock(); }
  return edulist_(me, db);
}
function edumove_(me, req, db) {
  var no = eduAdmin_(me); if (no) return no;
  db.lock();
  try {
    var all = db.read(TAB.E);
    var live = all.filter(function (r) { return !String(r[6]).trim(); }).sort(function (a, b) { return num_(a[5]) - num_(b[5]); });
    var i = -1; live.forEach(function (r, k) { if (num_(r[0]) === num_(req.id)) i = k; });
    var j = i + (num_(req.dir) < 0 ? -1 : 1);
    if (i < 0 || j < 0 || j >= live.length) return edulist_(me, db);
    var t = live[i]; live[i] = live[j]; live[j] = t;
    live.forEach(function (r, k) { r[5] = String(k + 1); });
    db.write(TAB.E, all);
  } finally { db.unlock(); }
  return edulist_(me, db);
}

/* ───────── 바로가기 (사람마다 본인 것을 저장) ───────── */
var LINK_GROUPS = ['work', 'google', 'naver'];
function url_(v) {
  v = String(v == null ? '' : v).trim();
  if (!v || v.length > 300) return '';
  // 내 컴퓨터(내부)의 html 파일: file:// 주소, C:\폴더\파일.html, \\서버\폴더, ./상대경로.html
  if (/[<>"`]/.test(v)) return '';
  if ((/^file:\/\//i.test(v) || /^[a-z]:[\\\/]/i.test(v) || /^\\\\/.test(v)) && /\.html?([?#].*)?$/i.test(v)) return v;
  if (/^[^<>"'`:?#]+\.html?([?#].*)?$/i.test(v) && !/^[a-z][a-z0-9+.-]*:/i.test(v) &&
      (/^\.{1,2}[\\\/]/.test(v) || !/[\\\/]/.test(v) || !/^[^\\\/]*\./.test(v))) return v;
  if (/\s/.test(v)) return '';
  if (!/^[a-z][a-z0-9+.-]*:/i.test(v)) v = 'https://' + v;
  return /^https?:\/\/[^\/?#]+\.[^\/?#]+/i.test(v) ? v : '';
}
function linksload_(me, db) {
  var out = { work: [], google: [], naver: [] }, saved = false, rows = [];
  db.read(TAB.K).forEach(function (r) {
    if (String(r[0]) !== me.name) return;
    if (String(r[1]) === '_saved') { saved = true; return; }
    if (LINK_GROUPS.indexOf(String(r[1])) >= 0) rows.push(r);
  });
  rows.sort(function (a, b) { return num_(a[4]) - num_(b[4]); }).forEach(function (r) { out[String(r[1])].push({ name: String(r[2]), url: String(r[3]) }); });
  return { ok: true, saved: saved, links: out };
}
function linkssave_(me, req, db) {
  var src = req.links || {}, mine = [['' + me.name, '_saved', '', '', '0']];
  LINK_GROUPS.forEach(function (g) {
    (Array.isArray(src[g]) ? src[g] : []).slice(0, 30).forEach(function (l, i) {
      var name = String(l && l.name != null ? l.name : '').trim().slice(0, 20), url = url_(l && l.url);
      if (name && url) mine.push([me.name, g, name, url, String(i + 1)]);
    });
  });
  db.lock();
  try {
    var keep = db.read(TAB.K).filter(function (r) { return String(r[0]) !== me.name; });
    db.write(TAB.K, keep.concat(mine));
  } finally { db.unlock(); }
  return linksload_(me, db);
}

/* ───────── 시트 읽기·쓰기 ───────── */
function sheetDb_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), lock = null, cache = CacheService.getScriptCache(), memo = {};
  function sh(n) { var s = ss.getSheetByName(n); if (!s) throw new Error('탭이 없습니다: ' + n); return s; }
  return {
    read: function (n) {
      if (memo[n]) return memo[n].map(function (r) { return r.slice(); });   // 한 요청 안에서 같은 탭을 두 번 읽지 않는다
      var s = sh(n), last = s.getLastRow(), w = HEAD[n].length;
      if (last < 2) return (memo[n] = []);
      memo[n] = s.getRange(2, 1, last - 1, w).getValues().map(function (r) {
        return r.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v == null ? '' : v); });
      });
      return memo[n].map(function (r) { return r.slice(); });
    },
    write: function (n, rows) {
      delete memo[n];
      var s = sh(n), w = HEAD[n].length, last = s.getLastRow();
      if (last > 1) s.getRange(2, 1, last - 1, w).clearContent();
      if (!rows.length) return;
      if (s.getMaxRows() < rows.length + 1) s.insertRowsAfter(s.getMaxRows(), rows.length + 1 - s.getMaxRows());
      var rg = s.getRange(2, 1, rows.length, w);
      rg.setNumberFormat('@').setValues(rows.map(function (r) { return r.map(String); }));
    },
    append: function (n, row) {
      delete memo[n];
      var s = sh(n), r = Math.max(2, s.getLastRow() + 1);
      if (s.getMaxRows() < r) s.insertRowsAfter(s.getMaxRows(), 1);
      s.getRange(r, 1, 1, HEAD[n].length).setNumberFormat('@').setValues([row.map(String)]);
    },
    lock: function () { lock = LockService.getScriptLock(); lock.waitLock(20000); },
    unlock: function () { if (lock) { lock.releaseLock(); lock = null; } },
    now: function () { return Utilities.formatDate(new Date(), TZ, 'MM/dd HH:mm'); },
    today: function () { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); },
    newId: function () { return Date.now() * 10 + Math.floor(Math.random() * 10); },
    throttled: function () { return num_(cache.get('fails')) >= 60; },
    fail: function () { cache.put('fails', String(num_(cache.get('fails')) + 1), 600); }
  };
}
