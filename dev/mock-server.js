// 시험용 서버: Code.gs를 그대로 불러와 가짜 구글 시트(메모리) 위에서 실행합니다.
// 실행: node dev/mock-server.js  → http://127.0.0.1:8787/?api=http://127.0.0.1:8787/api
const http = require('http'), fs = require('fs'), path = require('path'), vm = require('vm'), crypto = require('crypto');
const ROOT = path.join(__dirname, '..');
const PORT = +process.env.PORT || 8787;
// 암송 말씀 파일: awana 폴더 안의 MD 파일을 기본으로 씁니다 (MEM_MD로 다른 파일 지정 가능)
const MEM_MD = process.env.MEM_MD || path.join(ROOT, '2026어와나암송말씀260227.md');
// 시험 데이터: dev/testdata.json 이 있으면 기본으로 불러옵니다 (RESTORE로 다른 파일 지정 가능)
const RESTORE = process.env.RESTORE || path.join(__dirname, 'testdata.json');

const sheets = {};
function Range(sh, r, c, nr, nc) {
  return {
    setNumberFormat() { return this; }, setFontWeight() { return this; },
    getValues() { const out = []; for (let i = 0; i < nr; i++) { const row = sh.rows[r - 1 + i] || []; out.push(Array.from({ length: nc }, (_, j) => row[c - 1 + j] ?? '')); } return out; },
    setValues(v) { for (let i = 0; i < nr; i++) { sh.rows[r - 1 + i] = sh.rows[r - 1 + i] || []; for (let j = 0; j < nc; j++) sh.rows[r - 1 + i][c - 1 + j] = v[i][j]; } return this; }
  };
}
function Sheet(name) {
  const sh = { name, rows: [] };
  sh.getName = () => sh.name;
  sh.getLastRow = () => sh.rows.length;
  sh.getRange = (r, c, nr, nc) => typeof r === 'string' ? Range(sh, 1, 1, 0, 0) : Range(sh, r, c, nr || 1, nc || 1);
  sh.setFrozenRows = () => {};
  sh.getDataRange = () => Range(sh, 1, 1, Math.max(1, sh.rows.length), Math.max(1, ...sh.rows.map(r => (r || []).length)));
  return sh;
}
const props = {}, cache = {};
const zlib = require('zlib'), blob = (b, mime, name) => { const buf = typeof b === 'string' ? Buffer.from(b, 'utf8') : Buffer.from(b.map(x => x & 255)); return { bytes: [...buf], mime, name, getBytes: () => [...buf], getDataAsString: () => buf.toString('utf8') }; };
const ctx = {
  SpreadsheetApp: { flush() {}, openById: () => ctx.SpreadsheetApp.getActiveSpreadsheet(), getActiveSpreadsheet: () => ({
    getSheetByName: n => sheets[n] || null, getSheets: () => Object.values(sheets),
    getId: () => 'SHEET',
    insertSheet: n => (sheets[n] = Sheet(n)) }) },
  DriveApp: (() => { const files = {}; let seq = 0;
    const folder = { getId: () => 'FOLDER', createFolder: () => folder, createFile: b => { const id = 'F' + (++seq); files[id] = b; return { getId: () => id }; } };
    return { getFolderById: () => folder, getRootFolder: () => folder,
      getFileById: id => ({ getParents: () => ({ hasNext: () => false }), setTrashed() { delete files[id]; }, getBlob: () => ({ getBytes: () => files[id].bytes }) }) }; })(),
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => { props[k] = v; } }) },
  CacheService: { getScriptCache: () => ({ getAll: ks => Object.fromEntries(ks.filter(k => k in cache).map(k => [k, cache[k]])), putAll: o => { for (const [k, v] of Object.entries(o)) { if (v.length > 100000) throw new Error('값이 너무 큽니다'); cache[k] = v; } } }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Session: { getScriptTimeZone: () => 'Asia/Seoul' },
  ContentService: { MimeType: { JSON: 'json' }, createTextOutput: s => ({ setMimeType() { return this; }, s }) },
  Utilities: {
    getUuid: () => crypto.randomUUID(), sleep() {},
    DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
    computeDigest: (_, s) => [...crypto.createHash('sha256').update(s, 'utf8').digest()].map(b => b > 127 ? b - 256 : b),
    computeHmacSha256Signature: (v, k) => [...crypto.createHmac('sha256', k).update(v).digest()].map(b => b > 127 ? b - 256 : b),
    newBlob: blob, gzip: b => blob([...zlib.gzipSync(Buffer.from(b.getBytes()))]), ungzip: b => blob([...zlib.gunzipSync(Buffer.from(b.getBytes()))]),
    base64Decode: s => [...Buffer.from(s, 'base64')], base64Encode: b => Buffer.from(b.map(x => x & 255)).toString('base64'),
    formatDate: (d) => d.toISOString().slice(0, 19).replace('T', ' ')
  },
  console
};
// RESTORE=파일 을 주면 /dump 로 저장해 둔 시트 내용을 다시 불러옵니다 (서버를 다시 켜도 시험 데이터 유지)
if (RESTORE && fs.existsSync(RESTORE)) {
  const saved = JSON.parse(fs.readFileSync(RESTORE, 'utf8'));
  for (const [n, v] of Object.entries(saved)) { sheets[n] = Sheet(n); sheets[n].rows = v.rows || []; }
}
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(ROOT, 'Code.gs'), 'utf8'), ctx);

http.createServer((req, res) => {
  const cors = { 'Access-Control-Allow-Origin': '*' };
  if (req.url.startsWith('/api')) {
    let body = '';
    req.on('data', d => body += d);
    req.on('end', () => {
      vm.runInContext('READ_={};DIRTY_={}', ctx); const out = ctx.doPost({ postData: { contents: body } });
      res.writeHead(200, Object.assign({ 'Content-Type': 'application/json; charset=utf-8' }, cors));
      res.end(out.s);
    });
    return;
  }
  if (req.url.startsWith('/dev-md') && fs.existsSync(MEM_MD)) { res.writeHead(200, { 'Content-Type': 'text/plain; charset=utf-8' }); return res.end(fs.readFileSync(MEM_MD)); }
  if (req.url.startsWith('/board')) { res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' }); return res.end(fs.readFileSync(path.join(ROOT, 'dev', 'board.html'))); }
  if (req.url.startsWith('/dump')) { res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' }); return res.end(JSON.stringify(sheets, null, 1)); }
  if (req.url.startsWith('/manifest.webmanifest')) { res.writeHead(200, { 'Content-Type': 'application/manifest+json; charset=utf-8' }); return res.end(fs.readFileSync(path.join(ROOT, 'manifest.webmanifest'))); }
  if (req.url.startsWith('/img/')) {   // 앱 폴더의 그림 (img/ 안만)
    const rel = decodeURIComponent(req.url.split('?')[0]).replace(/^\/+/, ''), fp = path.normalize(path.join(ROOT, rel));
    if (fp.startsWith(path.join(ROOT, 'img')) && fs.existsSync(fp)) { res.writeHead(200, { 'Content-Type': fp.endsWith('.png') ? 'image/png' : 'image/jpeg' }); return res.end(fs.readFileSync(fp)); }
    res.writeHead(404); return res.end();
  }
  const f = path.join(ROOT, 'index.html');
  res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Last-Modified': fs.statSync(f).mtime.toUTCString() });
  res.end(fs.readFileSync(f));
}).listen(PORT, '127.0.0.1', () => console.log('mock on http://127.0.0.1:' + PORT));
