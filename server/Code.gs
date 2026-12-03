/**
 * 안전관리계획서 검토관리 · 서버 (Google Apps Script)
 * - 데이터: 구글 스프레드시트 「안전관리계획서 검토 DB」 (setup 이 만듦)
 * - 로그인: 사용자 시트에 등록된 이메일로 6자리 인증번호 → 기기 등록(180일)
 * - 권한: 관리자 / 일반 / 조회 (조회는 읽기만)
 * - 통합관리(uto-erp)와는 별개 프로젝트 · 별개 DB
 */
const CFG = { DB_NAME: '안전관리계획서 검토 DB', DEVICE_DAYS: 180, CODE_MIN: 10, BACKUP_KEEP: 30, BACKUP_FOLDER: '안전관리계획서 검토 백업', PDF_FOLDER: '안전관리계획서 검토 PDF' };
const P = PropertiesService.getScriptProperties();
const RANK = { 조회: 0, 일반: 1, 관리자: 2 };
const COLS = ['projects', 'rereviews', 'clients', 'config'];
let DB_ = null;

function doGet() { return ContentService.createTextOutput('안전관리계획서 검토관리 서버입니다. 화면은 GitHub Pages 주소로 여세요.'); }
function doPost(e) {
  let out;
  try {
    const q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fns = { requestCode: requestCode, verifyCode: verifyCode, list: list, write: write, savePdf: savePdf };
    if (!Object.prototype.hasOwnProperty.call(fns, q.fn)) throw new Error('허용되지 않은 요청');
    out = fns[q.fn].apply(null, Array.isArray(q.args) ? q.args.slice(0, 4) : []);
  } catch (err) { out = { ok: false, code: 'error', msg: '요청을 처리하지 못했습니다: ' + err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ---- 처음 한 번: setup (편집기에서 실행) ----
function setup() {
  if (!P.getProperty('SECRET')) P.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  let id = P.getProperty('DB_ID');
  if (!id || !tryOpen_(id)) { const ss = SpreadsheetApp.create(CFG.DB_NAME); id = ss.getId(); P.setProperty('DB_ID', id); DB_ = ss; }
  const ss = db_();
  sheet_(ss, '문서', ['키', '표', 'id', '내용(JSON)', '수정시각', '삭제']);
  sheet_(ss, '변경이력', ['시각', '사용자', '동작', '키']);
  const u = sheet_(ss, '사용자', ['이름', '이메일', '권한(관리자/일반/조회)', '상태(승인/차단)', '메모', 'PIN(선택, 6자 이상)']);
  if (u.getLastRow() < 2) u.appendRow(['관리자', Session.getEffectiveUser().getEmail(), '관리자', '승인', '설치한 사람']);
  sheet_(ss, '기기', ['해시', '이메일', '기기 이름', '등록일', '만료일', '상태(사용/해제/차단)']);
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'dailyBackup').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyBackup').timeBased().atHour(3).everyDays(1).inTimezone('Asia/Seoul').create();
  Logger.log('DB: https://docs.google.com/spreadsheets/d/' + id);
  return id;
}
function tryOpen_(id) { try { return SpreadsheetApp.openById(id); } catch (e) { return null; } }
function db_() { return DB_ || (DB_ = SpreadsheetApp.openById(P.getProperty('DB_ID'))); }
function sheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() < 1) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function hash_(s) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s + '|' + P.getProperty('SECRET'), Utilities.Charset.UTF_8);
  return b.map((x) => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }

// ---- 로그인 ----
function findUser_(email) {
  const v = db_().getSheetByName('사용자').getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][1]).trim().toLowerCase() === email) {
      const role = String(v[i][2]).trim();
      return { name: String(v[i][0]), email: email, role: RANK[role] == null ? '조회' : role, status: String(v[i][3]).trim(), pin: String(v[i][5] == null ? '' : v[i][5]).trim() };
    }
  }
  return null;
}
function requestCode(email) {
  email = String(email || '').trim().toLowerCase();
  const u = findUser_(email), C = CacheService.getScriptCache();
  if (!u || u.status !== '승인') return { ok: false, msg: '등록되지 않은 이메일입니다. 관리자에게 문의하세요.' };
  if (C.get('rl:' + email)) return { ok: false, msg: '잠시 후 다시 요청하세요. (30초)' };
  const code = String(Math.floor(100000 + Math.random() * 900000));
  C.put('code:' + email, hash_(code), CFG.CODE_MIN * 60); C.put('rl:' + email, '1', 30);
  try { MailApp.sendEmail({ to: email, subject: '[안전관리계획서 검토관리] 인증번호 ' + code, body: '인증번호: ' + code + '\n' + CFG.CODE_MIN + '분 안에 입력하세요. 본인이 요청하지 않았다면 무시하세요.' }); }
  catch (err) { return { ok: false, msg: '메일을 보내지 못했습니다. 관리자가 정해준 PIN으로 로그인하세요.' }; }
  return { ok: true };
}
function verifyCode(email, code, deviceName) {
  email = String(email || '').trim().toLowerCase();
  const C = CacheService.getScriptCache(), u = findUser_(email);
  if (!u || u.status !== '승인') return { ok: false, msg: '사용 권한이 없습니다.' };
  const tries = Number(C.get('try:' + email) || 0), want = C.get('code:' + email), given = String(code || '').trim();
  if (tries >= 5) return { ok: false, msg: '시도 횟수를 넘었습니다. 10분 뒤에 다시 하세요.' };
  const okCode = !!want && hash_(given) === want, okPin = u.pin.length >= 6 && given === u.pin;   // 인증번호(메일) 또는 관리자가 정한 PIN
  if (!okCode && !okPin) { C.put('try:' + email, String(tries + 1), 600); return { ok: false, msg: '인증번호(또는 PIN)가 맞지 않습니다.' }; }
  C.remove('code:' + email); C.remove('try:' + email);
  const token = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  db_().getSheetByName('기기').appendRow([hash_(token), email, String(deviceName || '').slice(0, 60), now_(), Utilities.formatDate(new Date(Date.now() + CFG.DEVICE_DAYS * 864e5), 'Asia/Seoul', 'yyyy-MM-dd'), '사용']);
  return { ok: true, token: token, user: { name: u.name, email: email, role: u.role } };
}
function auth_(token) {
  if (!token || String(token).length < 60) return { ok: false, code: 'auth', msg: '로그인이 필요합니다.' };
  const h = hash_(String(token)), C = CacheService.getScriptCache(), hit = C.get('a:' + h);
  if (hit) return JSON.parse(hit);
  const v = db_().getSheetByName('기기').getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] !== h) continue;
    if (String(v[i][5]) !== '사용') return { ok: false, code: 'auth', msg: '이 기기의 로그인이 해제되었습니다. 다시 로그인하세요.' };
    const exp = v[i][4] instanceof Date ? Utilities.formatDate(v[i][4], 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][4]);
    if (exp < Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd')) return { ok: false, code: 'auth', msg: '로그인 기간이 끝났습니다. 다시 로그인하세요.' };
    const u = findUser_(String(v[i][1]).toLowerCase());
    if (!u || u.status !== '승인') return { ok: false, code: 'auth', msg: '사용 권한이 없습니다.' };
    const res = { ok: true, user: u };
    C.put('a:' + h, JSON.stringify(res), 300);
    return res;
  }
  return { ok: false, code: 'auth', msg: '등록되지 않은 기기입니다. 로그인하세요.' };
}

// ---- 데이터 ----
function ver_() { return P.getProperty('DATA_VER') || '0'; }
function list(token, ver) {
  const a = auth_(token); if (!a.ok) return a;
  const cur = ver_();
  if (ver && ver === cur) return { ok: true, same: true, ver: cur, user: a.user };
  const sh = db_().getSheetByName('문서'), n = sh.getLastRow(), docs = [];
  if (n > 1) sh.getRange(2, 1, n - 1, 6).getValues().forEach((r) => { if (String(r[5]) !== '삭제' && r[1]) docs.push({ col: r[1], id: String(r[2]), data: JSON.parse(r[3] || '{}') }); });
  return { ok: true, ver: cur, docs: docs, user: a.user };
}
function write(token, ops) {
  const a = auth_(token); if (!a.ok) return a;
  if (RANK[a.user.role] < RANK['일반']) return { ok: false, msg: '조회 권한은 수정할 수 없습니다.' };
  if (!Array.isArray(ops) || ops.length > 50) return { ok: false, msg: '요청이 올바르지 않습니다.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = db_().getSheetByName('문서'), n = sh.getLastRow(), keys = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map((r) => r[0]) : [], hist = [];
    ops.forEach((o) => {
      if (COLS.indexOf(o.col) < 0 || !/^[A-Za-z0-9_-]{1,40}$/.test(String(o.id))) throw new Error('잘못된 항목');
      const key = o.col + '/' + o.id, at = keys.indexOf(key), row = at + 2;
      if (o.op === 'delete') { if (at >= 0) sh.getRange(row, 5, 1, 2).setValues([[Date.now(), '삭제']]); }
      else {
        let data = o.data && typeof o.data === 'object' ? o.data : {};
        if (o.op === 'update' && at >= 0 && String(sh.getRange(row, 6).getValue()) !== '삭제') {
          const old = JSON.parse(sh.getRange(row, 4).getValue() || '{}'); data = Object.assign(old, data);
        }
        const txt = JSON.stringify(data);
        if (txt.length > 45000) throw new Error('자료가 너무 큽니다');
        if (at >= 0) sh.getRange(row, 4, 1, 3).setValues([[txt, Date.now(), '']]);
        else { sh.appendRow([key, o.col, o.id, txt, Date.now(), '']); keys.push(key); }
      }
      hist.push([now_(), a.user.email, o.op, key]);
    });
    if (hist.length) { const hs = db_().getSheetByName('변경이력'); hs.getRange(hs.getLastRow() + 1, 1, hist.length, 4).setValues(hist); }
    P.setProperty('DATA_VER', Date.now().toString(36));
    return { ok: true, ver: ver_() };
  } finally { lock.releaseLock(); }
}

// ---- PDF 를 구글 드라이브에 저장 (폴더: 안전관리계획서 검토 PDF / 현장명) ----
function safeName_(s, fb) { s = String(s || '').replace(/[\\\/:*?"<>|\r\n]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80); return s || fb; }
function folderIn_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function savePdf(token, folderName, filename, b64) {
  const a = auth_(token); if (!a.ok) return a;
  if (RANK[a.user.role] < RANK['일반']) return { ok: false, msg: '조회 권한은 저장할 수 없습니다.' };
  if (!b64 || String(b64).length > 14000000) return { ok: false, msg: '파일이 너무 큽니다.' };
  const bytes = Utilities.base64Decode(String(b64));
  if (!(bytes.length > 4 && bytes[0] === 37 && bytes[1] === 80 && bytes[2] === 68 && bytes[3] === 70)) return { ok: false, msg: 'PDF 파일이 아닙니다.' };
  const root = (function () { const it = DriveApp.getFoldersByName(CFG.PDF_FOLDER); return it.hasNext() ? it.next() : DriveApp.createFolder(CFG.PDF_FOLDER); })();
  const sub = folderIn_(root, safeName_(folderName, '기타'));
  let name = safeName_(String(filename || '').replace(/\.pdf$/i, ''), '문서');
  if (sub.getFilesByName(name + '.pdf').hasNext()) name += ' ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd-HHmm');
  const f = sub.createFile(Utilities.newBlob(bytes, 'application/pdf', name + '.pdf'));
  const hs = db_().getSheetByName('변경이력'); hs.appendRow([now_(), a.user.email, 'PDF저장', sub.getName() + '/' + name + '.pdf']);
  return { ok: true, url: f.getUrl(), name: name + '.pdf' };
}

// ---- 백업 ----
function dailyBackup() {
  const it = DriveApp.getFoldersByName(CFG.BACKUP_FOLDER), f = it.hasNext() ? it.next() : DriveApp.createFolder(CFG.BACKUP_FOLDER);
  const cp = DriveApp.getFileById(P.getProperty('DB_ID')).makeCopy('검토DB 백업 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'), f);
  try { readable_(SpreadsheetApp.openById(cp.getId())); } catch (e) { Logger.log('읽기용 시트 실패: ' + e); }
  const files = []; const fi = f.getFiles(); while (fi.hasNext()) files.push(fi.next());
  files.sort((x, y) => y.getDateCreated() - x.getDateCreated()).slice(CFG.BACKUP_KEEP).forEach((x) => x.setTrashed(true));
}

// 백업 사본에만 사람이 읽을 수 있는 시트(프로젝트·재검토·거래처·설정)를 추가한다. 원본 DB는 건드리지 않는다.
function readable_(ss) {
  const src = ss.getSheetByName('문서'); if (!src || src.getLastRow() < 2) return;
  const NAMES = { projects: '읽기용_프로젝트', rereviews: '읽기용_재검토', clients: '읽기용_거래처', config: '읽기용_설정' }, by = {};
  src.getRange(2, 1, src.getLastRow() - 1, 6).getValues().forEach((r) => {
    if (String(r[5]) === '삭제' || !r[1]) return;
    let d = {}; try { d = JSON.parse(r[3] || '{}'); } catch (e) {}
    (by[r[1]] = by[r[1]] || []).push({ id: String(r[2]), d: d });
  });
  Object.keys(by).forEach((col) => {
    const rows = by[col], keys = [];
    rows.forEach((x) => Object.keys(x.d).forEach((k) => { if (keys.indexOf(k) < 0) keys.push(k); }));
    const cell = (v) => {
      if (v == null) return '';
      if (typeof v === 'object') v = JSON.stringify(v);
      v = String(v);
      if (v.indexOf('data:image') === 0) return '(이미지)';
      return v.length > 2000 ? v.slice(0, 2000) + '…' : v;
    };
    const sh = ss.insertSheet(NAMES[col] || '읽기용_' + col);
    const out = [['id'].concat(keys)].concat(rows.map((x) => [x.id].concat(keys.map((k) => cell(x.d[k])))));
    sh.getRange(1, 1, out.length, out[0].length).setValues(out);
    sh.getRange(1, 1, 1, out[0].length).setFontWeight('bold'); sh.setFrozenRows(1);
  });
}
