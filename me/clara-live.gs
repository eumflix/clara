/* 클라라 실시간 접속 (선생님 개인 페이지용)
   1) 새 구글 시트 → 확장 프로그램 → Apps Script → 이 내용을 모두 붙여 넣기
   2) 아래 KEY에 조회 비밀번호를 정해 적고 저장 (학생 이름이 보이는 현황을 지키는 비밀번호)
   3) 배포 → 새 배포 → 유형: 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → 배포 → 권한 허용
   4) 웹 앱 주소(…/exec)와 비밀번호를 클라라 개인 페이지 [내 설정]에 넣기
   - 학생 화면은 12초마다 신호를 보내고, 학생 한 명(곡별)당 한 줄을 덮어씁니다.
   - 기록 지우기는 줄을 지우지 않고 내용만 지운 뒤 남은 줄을 다시 씁니다. */
const KEY = '여기에-비밀번호';
const TAB = '접속';
const COLS = ['키', '곡', '학번', '이름', '상태', '진행', '이탈/초/분할/붙여넣기', '마지막 신호', '처음 신호', '모드'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.a === 'hb') return hb_(p);
    if (p.a === 'live') return auth_(p) ? live_(p) : out_({ ok: 0, err: 'key' });
    if (p.a === 'clear') return auth_(p) ? clear_(p) : out_({ ok: 0, err: 'key' });
  } catch (err) {
    return out_({ ok: 0, err: String(err) });
  }
  return out_({ ok: 0 });
}

function auth_(p) { return KEY && KEY !== '여기에-비밀번호' && p.k === KEY; }

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.getRange('C:C').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

function cut_(v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); }

function hb_(p) {
  const card = cut_(p.card, 60), sid = cut_(p.sid, 12).replace(/\s/g, '');
  if (!card || !sid) return out_({ ok: 0 });
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    const sh = sheet_(), key = card + '|' + sid, last = sh.getLastRow();
    const keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    let row = -1, empty = -1;
    for (let i = 0; i < keys.length; i++) {
      if (keys[i][0] === key) { row = i + 2; break; }
      if (empty < 0 && keys[i][0] === '') empty = i + 2;
    }
    const now = new Date();
    let first = now;
    if (row > 0) first = sh.getRange(row, 9).getValue() || now;
    else row = empty > 0 ? empty : last + 1;
    sh.getRange(row, 1, 1, COLS.length).setValues([[key, card, sid, cut_(p.nm, 20), cut_(p.s, 6), cut_(p.q, 12), cut_(p.g, 30), now, first, cut_(p.m, 2)]]);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: 1 });
}

function rows_() {
  const sh = sheet_(), last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
}

function live_(p) {
  const card = cut_(p.card, 60);
  const rows = rows_().filter(r => r[0] !== '' && (!card || r[1] === card)).map(r => ({
    card: r[1], sid: String(r[2]), nm: r[3], s: r[4], q: r[5], g: r[6],
    t: r[7] ? new Date(r[7]).getTime() : 0, t0: r[8] ? new Date(r[8]).getTime() : 0, m: r[9]
  }));
  return out_({ ok: 1, now: Date.now(), rows: rows });
}

function clear_(p) {
  const card = cut_(p.card, 60);
  if (!card) return out_({ ok: 0 });
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    const sh = sheet_(), all = rows_();
    const keep = all.filter(r => r[0] !== '' && r[1] !== card);
    if (all.length) sh.getRange(2, 1, all.length, COLS.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, COLS.length).setValues(keep);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: 1 });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
