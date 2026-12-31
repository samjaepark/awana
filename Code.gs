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
    } finally { try { SpreadsheetApp.flush(); } finally { lock0.releaseLock(); } }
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

  if (a === 'olympicStatus') return {ok:true,version:9,quiz:3,camp:1};
  if (a === 'load') return load_(role, req.fresh === true);
  if (a === 'photoGet') {
    var okIds = {};
    latest_('photos', ['id'], 'on').forEach(function (r) { okIds[r.thumb] = 1; okIds[r.full] = 1; });
    if (!okIds[req.fileId]) throw new Error('사진을 찾을 수 없습니다');
    return { ok: true, data: Utilities.base64Encode(DriveApp.getFileById(req.fileId).getBlob().getBytes()) };
  }

  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {   // 시트가 없으면 sheet_()가 만듦
    if (a === 'olympicPay') return olympicPay_(req, role);
    if (a === 'olympicUpdate') return olympicUpdate_(req, role);
    if (a === 'quizSave') return quizSave_(req, 'quiz');
    if (a === 'campSave') return quizSave_(req, 'camp');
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
    if (a === 'setting' && Object.prototype.hasOwnProperty.call(req, 'base')) {
      checkSettingBase_(s_(req.key), req.base);
    }
    if (a === 'settings') {
      (req.items || []).forEach(function (it) {
        if (Object.prototype.hasOwnProperty.call(it, 'base')) checkSettingBase_(s_(it.key), it.base);
      });
      upsertSettingsBatch_(req.items || []);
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
  } finally { try { SpreadsheetApp.flush(); bumpCache_(); } finally { lock.releaseLock(); } }
  throw new Error('알 수 없는 요청: ' + a);
}

/* ---------- 읽기 ---------- */
function load_(role, fresh) {
  var cached = fresh ? {} : readCache_(), missed = Object.keys(TABLES).filter(function (k) { return !cached[k]; });
  var vers = missed.length ? cacheVers_(missed) : {};   // 시트를 읽기 전에 번호를 받아 두어야 읽는 사이의 저장을 놓치지 않음
  Object.keys(cached).forEach(function (k) { READ_[k] = cached[k]; });
  if (missed.length) { ensureSheets_(); missed.forEach(function (k) { readAll_(k); }); writeCache_(missed, vers); }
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
  readAll_('settings').forEach(function (r) { if(role!=='admin' && /^olympicPayments:/.test(r.key)) return; try { settings[r.key] = JSON.parse(r.value); } catch (e) {} });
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

/* ---------- 빠른 읽기 ----------
   시트를 표마다 읽으면 몇 초가 걸리므로, 읽은 표를 구글 임시 보관함(CacheService)에 최대 6시간 둡니다.
   표마다 번호(v:표)가 있고 저장할 때마다 번호를 바꿉니다. 번호가 다르면 보관한 것을 버리고 시트를 다시 읽습니다.
   시트에서 칸을 직접 고쳐도 onEdit이 번호를 바꿉니다. 줄을 통째로 지웠을 때는 앱의 새로고침을 누르면 시트를 다시 읽습니다. */
var CACHE_SEC_ = 21600, CACHE_PART_ = 90000, CACHE_MAX_ = 6, DIRTY_ = {};
function cacheVers_(keys) {
  try {
    var c = CacheService.getScriptCache(), names = keys.map(function (k) { return 'v:' + k; }), got = c.getAll(names), add = {}, out = {};
    keys.forEach(function (k) { var n = 'v:' + k; out[k] = got[n] || (add[n] = Utilities.getUuid()); });
    if (Object.keys(add).length) c.putAll(add, CACHE_SEC_);
    return out;
  } catch (e) { return {}; }
}
function readCache_() {
  var out = {};
  try {
    var names = [], got;
    Object.keys(TABLES).forEach(function (k) { names.push('v:' + k); for (var i = 0; i < CACHE_MAX_; i++) names.push('t:' + k + ':' + i); });
    got = CacheService.getScriptCache().getAll(names);
    Object.keys(TABLES).forEach(function (k) {
      try {
        var v = got['v:' + k], first = got['t:' + k + ':0']; if (!v || !first) return;
        var h = first.split('|', 2), n = Number(h[1]), id = h[0] + '|' + n + '|', text = ''; if (h[0] !== v) return;
        for (var i = 0; i < n; i++) { var p = got['t:' + k + ':' + i]; if (!p || p.indexOf(id) !== 0) return; text += p.slice(id.length); }
        var cols = TABLES[k].cols;
        out[k] = JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(text), 'application/x-gzip')).getDataAsString('UTF-8'))
          .map(function (row) { var o = {}; cols.forEach(function (c, j) { o[c] = row[j]; }); return o; });
      } catch (e) {}
    });
  } catch (e) {}
  return out;
}
function writeCache_(keys, vers) {
  var put = {};
  keys.forEach(function (k) {
    try {
      if (!vers[k]) return;
      var cols = TABLES[k].cols, rows = READ_[k].map(function (r) { return cols.map(function (c) { return r[c]; }); });
      var text = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(rows))).getBytes()), n = Math.ceil(text.length / CACHE_PART_);
      if (n > CACHE_MAX_) return;   // 너무 크면 보관하지 않고 늘 시트에서 읽음
      for (var i = 0; i < n; i++) put['t:' + k + ':' + i] = vers[k] + '|' + n + '|' + text.slice(i * CACHE_PART_, (i + 1) * CACHE_PART_);
    } catch (e) {}
  });
  try { if (Object.keys(put).length) CacheService.getScriptCache().putAll(put, CACHE_SEC_); } catch (e) {}
}
function bumpCache_() {
  var add = {}; Object.keys(DIRTY_).forEach(function (k) { add['v:' + k] = Utilities.getUuid(); }); DIRTY_ = {};
  if (Object.keys(add).length) CacheService.getScriptCache().putAll(add, CACHE_SEC_);
}
function onEdit(e) {
  var name = e && e.range ? e.range.getSheet().getName() : '';
  Object.keys(TABLES).forEach(function (k) { if (!name || TABLES[k].name === name) DIRTY_[k] = 1; });
  bumpCache_();
}

/* ---------- 시트 도우미 ---------- */
var BOOK_; function book_() { return BOOK_ || (BOOK_ = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById('1DIyDNo-UQXtlLtRH7ShlnRmtD0FpIE2czIZEVVlMcfQ')); }

var ENSURED_; function ensureSheets_() { if (ENSURED_) return;
  var ss = book_(), existing = {};
  ss.getSheets().forEach(function(sh){ existing[sh.getName()] = sh; });
  ENSURED_ = true;
  Object.keys(TABLES).forEach(function (k) {
    var t = TABLES[k];
    if (existing[t.name]) { SH_[k] = existing[t.name]; return; }
    var sh = ss.insertSheet(t.name); SH_[k] = sh;
    sh.getRange('A:Z').setNumberFormat('@'); // 날짜·칸 이름이 자동으로 바뀌지 않게 글자로 저장
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
}

var READ_ = {};
var SH_ = {}; function sheet_(k) {
  var sh = SH_[k] || (SH_[k] = book_().getSheetByName(TABLES[k].name));
  if (!sh) { ensureSheets_(); sh = book_().getSheetByName(TABLES[k].name); }
  return sh;
}

function readAll_(k) {
  if (Object.prototype.hasOwnProperty.call(READ_, k)) return READ_[k].map(function(r){return Object.assign({},r);});
  var cols = TABLES[k].cols, vals = sheet_(k).getDataRange().getValues().slice(1);   // 한 번에 읽음
  READ_[k] = vals.map(function (row) {
    var o = {};
    cols.forEach(function (c, i) { o[c] = norm_(row[i]); });
    return o;
  });
  return READ_[k].map(function(r){return Object.assign({},r);});
}

function append_(k, rows) {
  if (!rows.length) return;
  delete READ_[k]; DIRTY_[k] = 1;
  var sh = sheet_(k), start = sh.getLastRow() + 1;
  var rng = sh.getRange(start, 1, rows.length, rows[0].length);
  rng.setNumberFormat('@');
  rng.setValues(rows.map(function (r) { return r.map(function (v) { return v === undefined || v === null ? '' : String(v); }); }));
}

function upsert_(k, obj, keyCol) {
  keyCol = keyCol || 'id'; DIRTY_[k] = 1;
  var sh = sheet_(k), cols = TABLES[k].cols, seen = READ_[k], n = seen ? seen.length : sh.getLastRow() - 1;   // 방금 읽은 표가 있으면 다시 읽지 않음
  var row = cols.map(function (c) { return obj[c] === undefined || obj[c] === null ? '' : String(obj[c]); });
  if (n > 0) {
    var keys = seen ? seen.map(function (r) { return [r[keyCol]]; }) : sh.getRange(2, cols.indexOf(keyCol) + 1, n, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (norm_(keys[i][0]) === String(obj[keyCol])) {
        var r = sh.getRange(i + 2, 1, 1, cols.length);
        r.setNumberFormat('@'); r.setValues([row]); delete READ_[k];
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


// Compare the value seen by the editor with the current saved value while holding the write lock.
function sameValue_(a,b) {
  function stable(v) {
    if (Array.isArray(v)) return v.map(stable);
    if (v && typeof v === 'object') { var o = {}; Object.keys(v).sort().forEach(function(k){o[k]=stable(v[k]);}); return o; }
    return v === undefined ? null : v;
  }
  return JSON.stringify(stable(a)) === JSON.stringify(stable(b));
}
/* 성경퀴즈대회 신청·참석자·설명회 글: 코치도 고칠 수 있음 (회비 내역은 여기서 다루지 않고 관리자만).
   회신은 한 사람 것만 바꿔 여러 코치가 함께 눌러도 서로 지워지지 않음 */
/* kind: quiz 퀴즈대회, camp 영어캠프 (자료 모양은 같고 저장하는 칸만 다름) */
function quizSave_(req, kind) {
  var name = kind === 'camp' ? '영어캠프' : '퀴즈대회';
  var year = String(req.year || ''), op = req.op, v = req.value;
  if (!/^20\d\d$/.test(year)) throw new Error(name + ' 연도 오류');
  var key = kind + ':' + year, d = { classes: [], no: {}, resp: {}, team: {}, lead: {}, attend: [], brief: '' };
  var row = readAll_('settings').filter(function (r) { return r.key === key; })[0];
  if (row) { var old; try { old = JSON.parse(row.value); } catch (e) { throw new Error(name + ' 자료를 읽지 못했습니다'); } Object.keys(d).forEach(function (k) { if (old && old[k]) d[k] = old[k]; }); }
  var ids = function () { var o = {}; d.classes.forEach(function (c) { c.kids.forEach(function (k) { o[c.n + '|' + k.n] = 1; }); }); return o; };
  var person = function (x) { var n = s_(x && x.n).trim(); if (!n) throw new Error('이름이 비어 있습니다'); return x.no ? { n: n, no: 1 } : { n: n }; };
  var same = function (cur) { if (!sameValue_(cur, req.base)) throw new Error('다른 회원이 먼저 저장했습니다. 최신 내용을 확인한 뒤 다시 입력해 주세요.'); };
  if (op === 'resp') {
    var sid = s_(req.id), st = readAll_('students').filter(function (x) { return x.id === sid && x.active !== '0' && x.club !== 'TC'; })[0];
    if (!st) throw new Error((kind === 'camp' ? '참가' : '출전') + '할 수 있는 어린이가 아닙니다');
    if (['출전', '불참', ''].indexOf(v) < 0) throw new Error('신청 표시 오류');
    if (v) d.resp[sid] = v; else delete d.resp[sid];
  } else if (op === 'team') {
    var items = req.items || {};
    Object.keys(items).forEach(function (id) {
      if (id.length > 60 || ['HG', 'WR', 'A1', 'A2', 'C1', 'C2', ''].indexOf(items[id]) < 0) throw new Error('팀 오류');
      if (items[id]) d.team[id] = items[id]; else delete d.team[id];
    });
  } else if (op === 'lead') {
    if (['HG', 'WR', 'A1', 'A2', 'C1', 'C2'].indexOf(req.team) < 0 || !Array.isArray(v) || v.length > 30) throw new Error('인솔코치 오류');
    same(d.lead[req.team] || null); d.lead[req.team] = v.map(function (n) { return s_(n).trim().slice(0, 20); }).filter(String);
  } else if (op === 'kid') {
    if (!Object.prototype.hasOwnProperty.call(ids(), String(req.id))) throw new Error('신청 명단이 바뀌었습니다. 다시 확인해 주세요');
    if (req.no) d.no[req.id] = 1; else delete d.no[req.id];
  } else if (op === 'att') {
    var p = person(req), at = -1; d.attend.forEach(function (x, i) { if (x.n === p.n) at = i; });
    if (at >= 0) d.attend[at] = p; else if (req.add && d.attend.length < 300) d.attend.push(p); else throw new Error('참석자 명단이 바뀌었습니다. 다시 확인해 주세요');
  } else if (op === 'classes') {
    same(d.classes); if (!Array.isArray(v) || !v.length || v.length > 30) throw new Error('신청 명단 오류');
    d.classes = v.map(function (c) { return { n: s_(c.n), coaches: (c.coaches || []).slice(0, 30).map(s_), kids: (c.kids || []).slice(0, 200).map(function (k) { return { n: s_(k.n), g: Number(k.g) || 0 }; }) }; });
    var ok = ids(); Object.keys(d.no).forEach(function (k) { if (!ok[k]) delete d.no[k]; });
  } else if (op === 'attend') {
    same(d.attend); if (!Array.isArray(v) || v.length > 300) throw new Error('참석자 명단 오류'); d.attend = v.map(person);
  } else if (op === 'brief') {
    same(d.brief); d.brief = String(v || '').slice(0, 5000);
  } else throw new Error('알 수 없는 ' + name + ' 요청입니다');
  var text = JSON.stringify(d); if (text.length > 45000) throw new Error('명단이 너무 큽니다');
  upsert_('settings', { key: key, value: text }, 'key');
  return { ok: true, state: d };
}
function checkSettingBase_(key, base) {
  var row = readAll_('settings').filter(function(r){return r.key===key;})[0], current = null;
  if (row) { try { current=JSON.parse(row.value); } catch(e) { throw new Error('저장된 설정을 읽지 못했습니다'); } }
  if (!sameValue_(current, base)) throw new Error('다른 회원이 먼저 저장했습니다. 최신 내용을 확인한 뒤 다시 입력해 주세요.');
}

// Called under the script lock. Write imported settings in blocks.
function upsertSettingsBatch_(items) {
  if (!items.length) return;
  var sh=sheet_('settings'), n=sh.getLastRow()-1, positions={}, pending={}, added=[];
  if(n>0) sh.getRange(2,1,n,1).getValues().forEach(function(r,i){positions[norm_(r[0])]=i+2;});
  items.forEach(function(it){pending[s_(it.key)]=JSON.stringify(it.value);});
  var changes=[];
  Object.keys(pending).forEach(function(k){
    if(positions[k]) changes.push({row:positions[k],values:[k,pending[k]]});
    else added.push([k,pending[k]]);
  });
  changes.sort(function(a,b){return a.row-b.row;});
  for(var i=0;i<changes.length;){
    var start=changes[i].row, block=[changes[i].values]; i++;
    while(i<changes.length&&changes[i].row===start+block.length){block.push(changes[i].values);i++;}
    sh.getRange(start,1,block.length,2).setValues(block);
  }
  if(added.length) append_('settings',added);
  delete READ_.settings; DIRTY_.settings = 1;
}


function olympicUpdate_(req, role) {
  var year = String(req.year || '');
  if (!/^20\d\d$|^2100$/.test(year)) throw new Error('연도를 확인하세요');
  var key = 'olympic:' + year, state = {responses:{}, confirmed:{}, ratings:{}, notice:{}, config:{scope:'SP',mode:'mixed',count:2,size:null,types:['mixed','mixed','mixed','mixed']}, gradeRules:[], teams:[], teamCoaches:[], coachDraft:null, teamsStale:false, teamsByClub:{}};
  for (var j=0;j<6;j++) state.gradeRules.push({min:0,max:null});
  readAll_('settings').forEach(function(r){if(r.key===key){try{var old=JSON.parse(r.value);Object.keys(old).forEach(function(k){if(Object.prototype.hasOwnProperty.call(state,k))state[k]=old[k];});}catch(e){throw new Error('올림픽 설정을 읽지 못했습니다');}}});
  var people={};
  readAll_('students').forEach(function(s){if(s.active!=='0' && (s.club==='SP'||s.club==='TT')) people[s.id]=s;});
  var op=String(req.op||''), sid=String(req.sid||''), p=people[sid];
  if (['response','rating','confirm'].indexOf(op)>=0 && !p) throw new Error('등록된 선수를 찾을 수 없습니다');
  if (['confirm','teams','notice','coachDraft'].indexOf(op)>=0 && role!=='admin') throw new Error('관리자만 할 수 있습니다');
  if (Object.prototype.hasOwnProperty.call(req,'base')) {
    var current;
    if (op==='response'||op==='rating'||op==='confirm') current={response:state.responses[sid]||'',rating:state.ratings[sid]||'',confirmed:state.confirmed[sid]||false};
    else if (op==='notice') current=state.notice||{};
    else if (op==='coachDraft') current=state.coachDraft||null;
    else if (op==='teams') current={responses:state.responses,ratings:state.ratings,teams:state.teams,teamCoaches:state.teamCoaches,config:state.config,gradeRules:state.gradeRules};
    if (!sameValue_(current,req.base)) throw new Error('다른 회원이 먼저 저장했습니다. 최신 내용을 확인한 뒤 다시 입력해 주세요.');
  }
  if (op==='response') {
    if (['','출전','미출전'].indexOf(req.value)<0) throw new Error('출전 값을 확인하세요');
    state.responses[sid]=req.value;
    if(req.value!=='출전'){delete state.confirmed[sid];delete state.ratings[sid];}
    if(state.teams.length) state.teamsStale=true;
  } else if(op==='confirm') {
    if(state.responses[sid]!=='출전') throw new Error('출전 회신을 먼저 확인하세요');
    state.confirmed[sid]=req.value===true;
    if(!state.confirmed[sid]) delete state.ratings[sid];
    if(state.teams.length) state.teamsStale=true;
  } else if(op==='rating') {
    if(state.responses[sid]!=='출전') throw new Error('출전 선수가 아닙니다');
    if(['우수','보통'].indexOf(req.value)<0) throw new Error('평가 값을 확인하세요');
    state.ratings[sid]=req.value;if(state.teams.length) state.teamsStale=true;
  } else if(op==='notice') {
    var n=req.notice||{}, clean={};
    ['title','date','time','meeting','venue','address','conditions','parking','items','extra'].forEach(function(k){clean[k]=String(n[k]||'').slice(0,['extra','conditions','parking','items'].indexOf(k)>=0?2000:200);});
    if(clean.date && !/^\d{4}-\d{2}-\d{2}$/.test(clean.date)) throw new Error('날짜를 확인하세요');
    if(clean.time && !/^\d{2}:\d{2}$/.test(clean.time)) throw new Error('시간을 확인하세요');
    state.notice=clean;
  } else if(op==='coachDraft') {
    var draft=req.teamCoaches, payments={}, allowed={}, used={};
    if(!Array.isArray(draft)||draft.length<1||draft.length>4)throw new Error('팀 수를 확인하세요');
    readAll_('settings').forEach(function(r){if(r.key==='olympicPayments:'+year){try{payments=JSON.parse(r.value)||{};}catch(e){throw new Error('코치 명단을 읽지 못했습니다');}}});
    readAll_('students').forEach(function(s){var v=payments[s.id]||{};if(s.active!=='0'&&s.club==='TC'&&['봉사자','선심'].indexOf(v.coachRole)<0&&['미참여','불참'].indexOf(v.participation)<0)allowed[s.id]=true;});
    state.coachDraft=draft.map(function(g){if(!Array.isArray(g)||g.length!==2)throw new Error('팀코치 칸을 확인하세요');return g.map(function(id){id=String(id||'');if(id&&(!allowed[id]||used[id]))throw new Error('코치 명단과 중복 배정을 확인하세요');if(id)used[id]=true;return id;});});
  } else if(op==='teams') {
    var c=req.config||{}, modes=['mixed','male','female','any','custom'];
    if(['SP','TT','ALL'].indexOf(c.scope)<0||modes.indexOf(c.mode)<0||[1,2,3,4].indexOf(Number(c.count))<0) throw new Error('팀 설정을 확인하세요');
    var count=Number(c.count), types=Array.isArray(c.types)?c.types.slice(0,4):[];
    var size=c.size===null||c.size===undefined||c.size===''?null:Number(c.size);
    if(size!==null&&(!Number.isInteger(size)||size<1||size>12))throw new Error('팀당 인원을 확인하세요');
    if(c.mode==='custom' && (types.length<count||types.some(function(x){return ['mixed','male','female','any'].indexOf(x)<0;}))) throw new Error('팀 유형을 확인하세요');
    var rules=req.gradeRules;
    if(!Array.isArray(rules)||rules.length!==6) throw new Error('학년 규칙을 확인하세요');
    rules=rules.map(function(r){var min=Number(r.min), max=r.max===null?null:Number(r.max);
      if(!Number.isInteger(min)||min<0||min>99||(max!==null&&(!Number.isInteger(max)||max<min||max>99)))throw new Error('학년 인원 범위를 확인하세요');
      return {min:min,max:max};});
    if(!Array.isArray(req.teams)||req.teams.length!==count) throw new Error('팀 수를 확인하세요');
    var seen={};
    var teams=req.teams.map(function(g,i){
      if(!Array.isArray(g)||!g.length)throw new Error('빈 팀이 있습니다');
      if(g.length>12)throw new Error('팀당 선수는 최대 12명입니다');
      if(size!==null&&g.length!==size)throw new Error('팀당 인원 조건을 확인하세요');
      var mode=c.mode==='custom'?types[i]:c.mode, sexes={}, grades={};
      g.forEach(function(id){id=String(id);var s=people[id];
        if(!s||seen[id]||state.responses[id]!=='출전'||Number(s.grade)<1||Number(s.grade)>6||(c.scope!=='ALL'&&s.club!==c.scope))throw new Error('팀 선수 명단을 확인하세요');
        if((mode==='male'&&s.gender!=='남')||(mode==='female'&&s.gender!=='여'))throw new Error('성별 조건을 확인하세요');
        seen[id]=true;sexes[s.gender]=true;grades[s.grade]=(grades[s.grade]||0)+1;});
      if(mode==='mixed'&&(!sexes['남']||!sexes['여']))throw new Error('혼성팀 조건을 확인하세요');
      rules.forEach(function(r,j){var n=grades[j+1]||0;if(n<r.min||(r.max!==null&&n>r.max))throw new Error('학년별 인원 조건을 확인하세요');});
      return g.map(String);
    });
    Object.keys(people).forEach(function(id){var s=people[id],eligible=state.responses[id]==='출전'&&Number(s.grade)>=1&&Number(s.grade)<=6&&(c.scope==='ALL'||s.club===c.scope)&&(c.mode!=='male'||s.gender==='남')&&(c.mode!=='female'||s.gender==='여');
      if(eligible&&!seen[id])throw new Error('대상 선수가 팀에서 빠졌습니다');});
    var payments={},coachIds={},used={};
    readAll_('settings').forEach(function(r){if(r.key==='olympicPayments:'+year){try{payments=JSON.parse(r.value)||{};}catch(e){throw new Error('코치 명단을 읽지 못했습니다');}}});
    readAll_('students').forEach(function(s){var v=payments[s.id]||{};if(s.active!=='0'&&s.club==='TC'&&['봉사자','선심'].indexOf(v.coachRole)<0&&['미참여','불참'].indexOf(v.participation)<0)coachIds[s.id]=true;});
    if(!Array.isArray(req.teamCoaches)||req.teamCoaches.length!==count)throw new Error('팀별 코치 2명을 선택하세요');
    var teamCoaches=req.teamCoaches.map(function(g){
      if(!Array.isArray(g)||g.length!==2)throw new Error('팀별 코치 2명을 선택하세요');
      return g.map(function(id){id=String(id);if(!coachIds[id]||used[id])throw new Error('팀코치 명단과 중복 배정을 확인하세요');used[id]=true;return id;});
    });
    state.teamCoaches=teamCoaches;state.coachDraft=null;
    state.config={scope:c.scope,mode:c.mode,count:count,size:size,types:types};state.gradeRules=rules;state.teams=teams;state.teamsStale=false;
    var by=(state.teamsByClub&&typeof state.teamsByClub==='object')?state.teamsByClub:{};
    if(c.scope==='ALL')by={};else delete by.ALL;
    by[c.scope]={teams:teams,teamCoaches:teamCoaches,config:state.config,savedAt:new Date().toISOString()};
    state.teamsByClub=by;
  } else throw new Error('알 수 없는 올림픽 요청입니다');
  upsert_('settings',{key:key,value:JSON.stringify(state)},'key');
  return {ok:true,state:state};
}


function olympicPay_(req,role){
 if(role!=='admin')throw new Error('관리자만 할 수 있습니다');
 var year=String(req.year||''),sid=String(req.sid||'');
 if(!/^(20\d\d|2100)$/.test(year))throw new Error('연도를 확인하세요');
 var person=readAll_('students').filter(function(s){return s.id===sid&&s.active!=='0'&&(['SP','TT','TC'].indexOf(s.club)>=0)&&!(s.club==='SP'&&Number(s.grade)===0);})[0];
 if(!person)throw new Error('신청자를 찾을 수 없습니다');
 var settings=readAll_('settings'),eligible=false,key='olympicPayments:'+year,records={};
 settings.forEach(function(row){
  try{var v=JSON.parse(row.value);if(row.key===key)records=v||{};
   if(row.key==='olympic:'+year&&v.responses&&v.responses[sid]==='출전')eligible=true;
  }catch(e){}
 });
 if(!eligible&&person.club!=='TC')throw new Error('출전 신청자가 아닙니다');
 var r=req.record||{};
 function number(v,max){var n=Number(v||0);if(!Number.isInteger(n)||n<0||n>max)throw new Error('입력한 금액과 인원을 확인하세요');return n;}
 var clean={adults:number(r.adults,99),children:number(r.children,99),pins:number(r.pins,99),paid:number(r.paid,9999999),override:r.override===null||r.override===undefined||r.override===''?null:number(r.override,9999999),paidDate:String(r.paidDate||'')};
 if(person.club==='TC'){
  var change={};
  if(Object.prototype.hasOwnProperty.call(r,'participation')){
   if(['미확인','참여','미참여'].indexOf(r.participation)<0)throw new Error('코치 참여 여부를 확인하세요');
   change.participation=r.participation;
  }
  if(Object.prototype.hasOwnProperty.call(r,'coachRole')){
   if(['','팀코치','봉사자','선심'].indexOf(r.coachRole)<0)throw new Error('코치 역할을 확인하세요');
   change.coachRole=r.coachRole;
   if(r.coachRole)change.participation='미확인';
  }
  if(!Object.keys(change).length)throw new Error('코치 정보를 확인하세요');
  clean=Object.assign({},records[sid]||{},change);
  if(clean.coachRole&&clean.participation!=='미확인')throw new Error('역할을 해제한 뒤 코치 또는 불참을 선택하세요');
 }
 if(clean.paidDate&&!/^\d{4}-\d{2}-\d{2}$/.test(clean.paidDate))throw new Error('입금일을 확인하세요');
 if(Object.prototype.hasOwnProperty.call(req,'base')&&!sameValue_(records[sid]||null,req.base))
  throw new Error('다른 회원이 이 신청자의 납부 내역을 먼저 저장했습니다. 최신 내용을 확인해 주세요.');
 records[sid]=clean;upsert_('settings',{key:key,value:JSON.stringify(records)},'key');
 return {ok:true,record:clean};
}
