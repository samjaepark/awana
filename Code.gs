/**
 * 어와나 클럽 관리 앱 - 구글 시트 서버 (Apps Script)
 * 이 파일은 "어와나" 폴더 안 구글 시트의 [확장 프로그램 > Apps Script]에 붙여 넣습니다.
 * 비밀번호는 이 파일에 적지 않습니다. 앱을 처음 열 때 관리자가 화면에서 정합니다.
 */

var TABLES = {
  students:   { name: '학생',     cols: ['id','name','gender','grade','club','cls','teacher','regDate','current','order','active','updated'],
                head: ['ID','이름','성별','학년','클럽','반','담당코치','등록일','현재핸드북','진행순서','재적','수정시각'] },
  records:    { name: '칸기록',   cols: ['ts','sid','book','cell','date','by'],
                head: ['기록시각','학생ID','핸드북','칸','날짜(비면 취소)','입력코치'] },
  attendance: { name: '출석',     cols: ['ts','sid','date','mark','by'],
                head: ['기록시각','학생ID','주일','출결(비면 취소)','입력코치'] },
  awards:     { name: '지급',     cols: ['ts','id','sid','key','type','label','itemId','qty','date','by','op'],
                head: ['기록시각','지급ID','학생ID','대상키','상종류','내용','물품ID','수량','지급일','지급코치','구분'] },
  items:      { name: '물품',     cols: ['id','name','cat','active'],
                head: ['물품ID','이름','분류','사용'] },
  stock:      { name: '재고기록', cols: ['ts','itemId','delta','reason','by'],
                head: ['기록시각','물품ID','증감','사유','입력코치'] },
  settings:   { name: '설정',     cols: ['key','value'],
                head: ['항목','값(JSON)'] },
  meetings:   { name: '모임공지', cols: ['id','date','no','place','time','items','notes','deadline','intro','outro','updated'],
                head: ['모임ID','날짜','회차','장소','시간','준비물','안내','회신마감','첫인사','끝인사','수정시각'] },
  rsvp:       { name: '참석회신', cols: ['ts','mid','sid','status','reason','by'],
                head: ['기록시각','모임ID','학생ID','참석여부(비면 취소)','사유','입력코치'] },
  recite:     { name: '암송핀',   cols: ['ts','mid','sid','verse','by'],
                head: ['기록시각','모임ID','학생ID','암송구절(비면 취소)','입력코치'] },
  uniform:    { name: '단복',     cols: ['ts','sid','date','on','by'],
                head: ['기록시각','학생ID','주일','단복(1=입음)','입력코치'] },
  carry:      { name: '워크북지참', cols: ['ts','sid','date','on','by'],
                head: ['기록시각','학생ID','주일','지참(1=가져옴)','입력코치'] },
  photos:     { name: '사진첩', cols: ['ts','id','date','caption','thumb','full','by','on'],
                head: ['기록시각','사진ID','날짜','설명','작은사진 파일ID','원본 파일ID','올린 코치','보임(1)'] },
  scores:     { name: '체육점수', cols: ['ts','date','club','row','team','value','by'],
                head: ['기록시각','주일','클럽','항목','팀','값','입력코치'] },
  handed:     { name: '전달확인', cols: ['ts','aid','on','by'],
                head: ['기록시각','지급ID','실물전달(1=받음)','확인코치'] },
  orders:     { name: '티·워크북주문', cols: ['ts','sem','kind','sid','value','by'],
                head: ['기록시각','학기','구분(tee=티, wb=워크북)','학생·코치ID','고른 것(비면 취소)','입력코치'] }
};

var ADMIN_ONLY = { students: 1, items: 1, settings: 1, photoDel: 1, student: 1, award: 1, awardCancel: 1, item: 1, stock: 1, setting: 1, password: 1 };

function doGet() {
  return out_({ ok: true, app: 'awana' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: '요청 형식 오류' }); }
  try {
    return out_(handle_(req));
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function handle_(req) {
  var props = PropertiesService.getScriptProperties();
  var a = req.action;
  if (a === 'status') return { ok: true, ready: !!props.getProperty('ADMIN_HASH') };
  if (a === 'init') {
    var lock0 = LockService.getScriptLock(); lock0.waitLock(20000);
    try {
      if (props.getProperty('ADMIN_HASH')) throw new Error('이미 비밀번호가 정해져 있습니다');
      checkPw_(req.adminPw); checkPw_(req.teacherPw);
      if (req.adminPw === req.teacherPw) throw new Error('관리자와 코치 비밀번호는 달라야 합니다');
      ensureSheets_();
      setPw_('ADMIN', req.adminPw); setPw_('TEACHER', req.teacherPw);
      props.setProperty('SECRET', Utilities.getUuid());
    } finally { lock0.releaseLock(); }
    return loginResult_('admin');
  }
  if (a === 'login') {
    if (!props.getProperty('ADMIN_HASH')) return { ok: false, error: '처음 설정이 필요합니다', needInit: true };
    if (hash_(req.pw) === props.getProperty('ADMIN_HASH')) return loginResult_('admin');
    if (hash_(req.pw) === props.getProperty('TEACHER_HASH')) return loginResult_('teacher');
    Utilities.sleep(800);
    throw new Error('비밀번호가 맞지 않습니다');
  }

  if (a === 'notice') return publicNotice_(String(req.id || '')); // 비밀번호 없이 여는 공지 (아이 이름은 보내지 않음)

  // 비밀번호를 아직 정하지 않았으면 누구나 관리자로 씁니다. 설정에서 비밀번호를 정하면 그때부터 로그인이 필요합니다.
  var role = props.getProperty('ADMIN_HASH') ? roleOf_(req.token) : 'admin';
  if (!role) return { ok: false, error: '다시 로그인해 주세요', relogin: true };
  if (ADMIN_ONLY[a] && role !== 'admin') throw new Error('관리자만 할 수 있습니다');
  var by = String(req.by || '관리자').slice(0, 20);
  var now = stamp_();

  if (a === 'load') return load_(role);
  if (a === 'photoGet') {
    var okIds = {};
    latest_('photos', ['id'], 'on').forEach(function (r) { okIds[r.thumb] = 1; okIds[r.full] = 1; });
    if (!okIds[req.fileId]) throw new Error('사진을 찾을 수 없습니다');
    return { ok: true, data: Utilities.base64Encode(DriveApp.getFileById(req.fileId).getBlob().getBytes()) };
  }

  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    ensureSheets_();
    if (a === 'rec') {
      var rows = (req.items || []).map(function (it) {
        return [now, s_(it.sid), s_(it.book), s_(it.cell), s_(it.date), by];
      });
      append_('records', rows);
      return { ok: true };
    }
    if (a === 'att') {
      var rows2 = (req.items || []).map(function (it) {
        if (it.mark && ['○','X','휴','△'].indexOf(it.mark) < 0) throw new Error('출결 표시 오류');
        return [now, s_(it.sid), s_(it.date), s_(it.mark), by];
      });
      append_('attendance', rows2);
      return { ok: true };
    }
    if (a === 'meeting') {
      var mt = req.meeting || {};
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(mt.date || ''))) throw new Error('모임 날짜를 입력하세요');
      mt.id = mt.date; mt.updated = now;
      upsert_('meetings', mt);
      return { ok: true, id: mt.id };
    }
    if (a === 'rsvp') {
      append_('rsvp', (req.items || []).map(function (it) {
        if (it.status && ['참석','불참'].indexOf(it.status) < 0) throw new Error('참석 표시 오류');
        return [now, s_(it.mid), s_(it.sid), s_(it.status), s_(it.reason), by];
      }));
      return { ok: true };
    }
    if (a === 'recite') {
      append_('recite', (req.items || []).map(function (it) { return [now, s_(it.mid), s_(it.sid), s_(it.verse), by]; }));
      return { ok: true };
    }
    if (a === 'uniform') {
      append_('uniform', (req.items || []).map(function (it) { return [now, s_(it.sid), s_(it.date), it.on ? '1' : '', by]; }));
      return { ok: true };
    }
    if (a === 'carry') {
      append_('carry', (req.items || []).map(function (it) { return [now, s_(it.sid), s_(it.date), it.on ? '1' : '', by]; }));
      return { ok: true };
    }
    if (a === 'order') { // 학기 초 티 사이즈·워크북 고르기 (일반 코치도 가능)
      append_('orders', (req.items || []).map(function (it) {
        if (['tee','wb'].indexOf(it.kind) < 0 || !/^\d{4}-[12]$/.test(String(it.sem || '')) || !it.sid) throw new Error('주문 내용 오류');
        return [now, s_(it.sem), s_(it.kind), s_(it.sid), s_(it.value), by];
      }));
      return { ok: true };
    }
    if (a === 'score') {
      append_('scores', (req.items || []).map(function (it) {
        return [now, s_(it.date), s_(it.club), s_(it.row), s_(it.team), s_(it.value), by];
      }));
      return { ok: true };
    }
    if (a === 'current') { // 현재 핸드북 바꾸기는 일반 코치도 가능
      var cur = readAll_('students').filter(function (x) { return x.id === String(req.sid); })[0];
      if (!cur) throw new Error('학생을 찾을 수 없습니다');
      cur.current = s_(req.book); cur.updated = now;
      upsert_('students', cur);
      return { ok: true };
    }
    if (a === 'student') {
      var st = req.student || {};
      if (!st.name) throw new Error('이름을 입력하세요');
      if (!st.id) st.id = 'S' + new Date().getTime().toString(36) + Math.floor(Math.random() * 1000);
      st.updated = now;
      upsert_('students', st);
      return { ok: true, id: st.id };
    }
    if (a === 'students') { // 일괄 등록 (양식 파일)
      var out = (req.items || []).map(function (st, i) {
        if (!st.name) throw new Error((i + 1) + '번째 줄: 이름이 없습니다');
        if (!st.id) st.id = 'S' + new Date().getTime().toString(36) + Math.floor(Math.random() * 100000) + i;
        st.updated = now; upsert_('students', st); return st.id;
      });
      return { ok: true, ids: out };
    }
    if (a === 'handed') { // 상·핀을 실제로 아이에게 건넸는지 다른 코치가 확인 (비우면 취소)
      append_('handed', (req.items || []).map(function (it) { return [now, s_(it.aid), it.on ? '1' : '', by]; }));
      return { ok: true };
    }
    if (a === 'award') {
      var w = req.award || {};
      var id = 'A' + new Date().getTime().toString(36) + Math.floor(Math.random() * 1000);
      var active = activeAwards_();
      for (var i = 0; i < active.length; i++) if (active[i].key === w.key) throw new Error('이미 지급한 상입니다');
      append_('awards', [[now, id, s_(w.sid), s_(w.key), s_(w.type), s_(w.label), s_(w.itemId), Number(w.qty) || 0, s_(w.date), by, '지급']]);
      return { ok: true, id: id };
    }
    if (a === 'awardCancel') {
      var found = activeAwards_().filter(function (x) { return x.id === req.id; })[0];
      if (!found) throw new Error('지급 기록을 찾을 수 없습니다');
      append_('awards', [[now, found.id, found.sid, found.key, found.type, found.label, found.itemId, found.qty, found.date, by, '취소']]);
      return { ok: true };
    }
    if (a === 'items') {
      var ids = (req.items || []).map(function (it) {
        if (!it.name) throw new Error('물품 이름을 입력하세요');
        it.id = 'I' + new Date().getTime().toString(36) + Math.floor(Math.random() * 100000);
        it.active = '1'; var init = Number(it.initial) || 0; delete it.initial;
        upsert_('items', it);
        if (init) append_('stock', [[now, it.id, init, '처음 재고', by]]);
        return it.id;
      });
      return { ok: true, ids: ids };
    }
    if (a === 'item') {
      var item = req.item || {};
      if (!item.name) throw new Error('물품 이름을 입력하세요');
      if (!item.id) item.id = 'I' + new Date().getTime().toString(36) + Math.floor(Math.random() * 1000);
      if (item.active === undefined) item.active = '1';
      upsert_('items', item);
      if (Number(req.initial)) append_('stock', [[now, item.id, Number(req.initial), '처음 재고', by]]);
      return { ok: true, id: item.id };
    }
    if (a === 'stock') {
      if (!Number(req.delta)) throw new Error('수량을 입력하세요');
      append_('stock', [[now, s_(req.itemId), Number(req.delta), s_(req.reason), by]]);
      return { ok: true };
    }
    if (a === 'settings') {
      (req.items || []).forEach(function (it) { upsert_('settings', { key: s_(it.key), value: JSON.stringify(it.value) }, 'key'); });
      return { ok: true };
    }
    if (a === 'photo') {
      var pf = photoFolder_(), pid = 'P' + new Date().getTime().toString(36) + Math.floor(Math.random() * 1000);
      var ft = pf.createFile(Utilities.newBlob(Utilities.base64Decode(req.thumb), 'image/jpeg', pid + '_small.jpg'));
      var ff = pf.createFile(Utilities.newBlob(Utilities.base64Decode(req.full), 'image/jpeg', pid + '.jpg'));
      append_('photos', [[now, pid, s_(req.date), s_(req.caption), ft.getId(), ff.getId(), by, '1']]);
      return { ok: true, id: pid, thumb: ft.getId(), full: ff.getId() };
    }
    if (a === 'photoDel') {
      var ph = latest_('photos', ['id'], 'on').filter(function (r) { return r.id === s_(req.id); })[0];
      if (!ph) throw new Error('사진을 찾을 수 없습니다');
      append_('photos', [[now, ph.id, ph.date, ph.caption, ph.thumb, ph.full, by, '']]);
      try { DriveApp.getFileById(ph.thumb).setTrashed(true); DriveApp.getFileById(ph.full).setTrashed(true); } catch (e) {}
      return { ok: true };
    }
    if (a === 'setting') {
      upsert_('settings', { key: s_(req.key), value: JSON.stringify(req.value) }, 'key');
      return { ok: true };
    }
    if (a === 'password') {
      checkPw_(req.adminPw); checkPw_(req.teacherPw);
      if (req.adminPw === req.teacherPw) throw new Error('관리자와 코치 비밀번호는 달라야 합니다');
      setPw_('ADMIN', req.adminPw); setPw_('TEACHER', req.teacherPw);
      props.setProperty('SECRET', Utilities.getUuid()); // 모든 휴대폰 로그아웃
      return loginResult_('admin');
    }
  } finally { lock.releaseLock(); }
  throw new Error('알 수 없는 요청: ' + a);
}

/* ---------- 읽기 ---------- */
function load_(role) {
  ensureSheets_();
  var students = readAll_('students');
  var rec = {};
  readAll_('records').forEach(function (r) { rec[r.sid + '|' + r.book + '|' + r.cell] = r; });
  var records = [];
  Object.keys(rec).forEach(function (k) { var r = rec[k]; if (r.date) records.push([r.sid, r.book, r.cell, r.date]); });
  var att = {};
  readAll_('attendance').forEach(function (r) { att[r.sid + '|' + r.date] = r; });
  var attendance = [];
  Object.keys(att).forEach(function (k) { var r = att[k]; if (r.mark) attendance.push([r.sid, r.date, r.mark]); });
  var settings = {};
  readAll_('settings').forEach(function (r) { try { settings[r.key] = JSON.parse(r.value); } catch (e) {} });
  return {
    ok: true, role: role,
    students: students, records: records, attendance: attendance,
    awards: activeAwards_(), items: readAll_('items'),
    handed: latest_('handed', ['aid'], 'on').map(function (r) { return [r.aid, r.by, r.ts]; }),
    stock: readAll_('stock').map(function (r) { r.delta = Number(r.delta) || 0; return r; }),
    settings: settings,
    meetings: readAll_('meetings'),
    rsvp: latest_('rsvp', ['mid','sid'], 'status').map(function (r) { return [r.mid, r.sid, r.status, r.reason]; }),
    recite: latest_('recite', ['mid','sid'], 'verse').map(function (r) { return [r.mid, r.sid, r.verse]; }),
    uniform: latest_('uniform', ['sid','date'], 'on').map(function (r) { return [r.sid, r.date]; }),
    orders: latest_('orders', ['sem','kind','sid'], 'value').map(function (r) { return [r.sem, r.kind, r.sid, r.value]; }),
    photos: latest_('photos', ['id'], 'on').map(function (r) { return [r.id, r.date, r.caption, r.thumb, r.full, r.by]; }),
    carry: latest_('carry', ['sid','date'], 'on').map(function (r) { return [r.sid, r.date]; }),
    scores: latest_('scores', ['date','club','row','team'], 'value').map(function (r) { return [r.date, r.club, r.row, r.team, r.value]; })
  };
}

// 같은 칸에 여러 번 적힌 기록 중 마지막 것만, 값이 빈 것(취소)은 빼고 돌려줍니다.
function latest_(k, keys, valCol) {
  var m = {};
  readAll_(k).forEach(function (r) { m[keys.map(function (c) { return r[c]; }).join('|')] = r; });
  return Object.keys(m).map(function (x) { return m[x]; }).filter(function (r) { return r[valCol] !== ''; });
}

function publicNotice_(id) {
  ensureSheets_();
  var mt = readAll_('meetings').filter(function (r) { return r.id === id; })[0];
  if (!mt) return { ok: false, error: '공지를 찾을 수 없습니다' };
  var club = {};
  readAll_('students').forEach(function (s) { if (s.active !== '0') club[s.id] = s.club; });
  var counts = { SP: { '참석': 0, '불참': 0, total: 0 }, TT: { '참석': 0, '불참': 0, total: 0 } };
  Object.keys(club).forEach(function (sid) { if (counts[club[sid]]) counts[club[sid]].total++; });
  latest_('rsvp', ['mid','sid'], 'status').forEach(function (r) {
    if (r.mid === id && club[r.sid] && counts[club[r.sid]]) counts[club[r.sid]][r.status]++;
  });
  return { ok: true, meeting: mt, counts: counts };
}

function activeAwards_() {
  var m = {};
  readAll_('awards').forEach(function (r) {
    r.qty = Number(r.qty) || 0;
    if (r.op === '취소') delete m[r.id]; else m[r.id] = r;
  });
  return Object.keys(m).map(function (k) { return m[k]; });
}

/* ---------- 시트 도우미 ---------- */
var BOOK_; function book_() { return BOOK_ || (BOOK_ = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById('1DIyDNo-UQXtlLtRH7ShlnRmtD0FpIE2czIZEVVlMcfQ')); }

var ENSURED_; function ensureSheets_() { if (ENSURED_) return; ENSURED_ = true;
  var ss = book_();
  Object.keys(TABLES).forEach(function (k) {
    var t = TABLES[k];
    if (ss.getSheetByName(t.name)) return;
    var sh = ss.insertSheet(t.name);
    sh.getRange('A:Z').setNumberFormat('@'); // 날짜·칸 이름이 자동으로 바뀌지 않게 글자로 저장
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
}

var SH_ = {}; function sheet_(k) {
  var sh = SH_[k] || (SH_[k] = book_().getSheetByName(TABLES[k].name));
  if (!sh) { ensureSheets_(); sh = book_().getSheetByName(TABLES[k].name); }
  return sh;
}

function readAll_(k) {
  var sh = sheet_(k), cols = TABLES[k].cols, n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var vals = sh.getRange(2, 1, n, cols.length).getValues();
  return vals.map(function (row) {
    var o = {};
    cols.forEach(function (c, i) { o[c] = norm_(row[i]); });
    return o;
  });
}

function append_(k, rows) {
  if (!rows.length) return;
  var sh = sheet_(k), start = sh.getLastRow() + 1;
  var rng = sh.getRange(start, 1, rows.length, rows[0].length);
  rng.setNumberFormat('@');
  rng.setValues(rows.map(function (r) { return r.map(function (v) { return v === undefined || v === null ? '' : String(v); }); }));
}

function upsert_(k, obj, keyCol) {
  keyCol = keyCol || 'id';
  var sh = sheet_(k), cols = TABLES[k].cols, n = sh.getLastRow() - 1;
  var row = cols.map(function (c) { return obj[c] === undefined || obj[c] === null ? '' : String(obj[c]); });
  if (n > 0) {
    var keys = sh.getRange(2, cols.indexOf(keyCol) + 1, n, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (norm_(keys[i][0]) === String(obj[keyCol])) {
        var r = sh.getRange(i + 2, 1, 1, cols.length);
        r.setNumberFormat('@'); r.setValues([row]);
        return;
      }
    }
  }
  append_(k, [row]);
}

function norm_(v) {
  if (v instanceof Date) {
    var tz = Session.getScriptTimeZone();
    var hasTime = v.getHours() || v.getMinutes() || v.getSeconds();
    return Utilities.formatDate(v, tz, hasTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
  }
  return v === null || v === undefined ? '' : String(v);
}

// 사진은 구글 시트와 같은 폴더(어와나) 안의 '어와나 사진첩' 폴더에 비공개로 저장합니다.
function photoFolder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('PHOTO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var parents = DriveApp.getFileById(book_().getId()).getParents();
  var f = (parents.hasNext() ? parents.next() : DriveApp.getRootFolder()).createFolder('어와나 사진첩');
  props.setProperty('PHOTO_FOLDER', f.getId());
  return f;
}
function s_(v) { return v === undefined || v === null ? '' : String(v).slice(0, 100); }
function stamp_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }

/* ---------- 비밀번호·로그인 ---------- */
function checkPw_(pw) {
  if (!pw || String(pw).length < 4) throw new Error('비밀번호는 4자리 이상으로 정하세요');
}
function hash_(pw) {
  var salt = PropertiesService.getScriptProperties().getProperty('SALT');
  if (!salt) { salt = Utilities.getUuid(); PropertiesService.getScriptProperties().setProperty('SALT', salt); }
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + String(pw), Utilities.Charset.UTF_8));
}
function setPw_(who, pw) { PropertiesService.getScriptProperties().setProperty(who + '_HASH', hash_(pw)); }
function sign_(role) {
  var secret = PropertiesService.getScriptProperties().getProperty('SECRET') || '';
  return hex_(Utilities.computeHmacSha256Signature(role, secret)).slice(0, 32);
}
function loginResult_(role) { return { ok: true, role: role, token: role + '.' + sign_(role) }; }
function roleOf_(token) {
  if (!token) return null;
  var p = String(token).split('.');
  if ((p[0] === 'admin' || p[0] === 'teacher') && p[1] === sign_(p[0])) return p[0];
  return null;
}
function hex_(bytes) {
  return bytes.map(function (b) { var h = (b & 0xff).toString(16); return h.length === 1 ? '0' + h : h; }).join('');
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
