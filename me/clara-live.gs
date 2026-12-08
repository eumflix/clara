/* 클라라 실시간 접속 · 제출 통합 (선생님 개인 페이지 /me/ 전용 — 구글폼 불필요)
   1) 새 구글 시트 → 확장 프로그램 → Apps Script → 이 내용을 모두 붙여 넣기
   2) 아래 KEY에 조회 비밀번호를 정해 적고 저장 (학생 이름·답안을 지키는 비밀번호)
   3) 배포 → 새 배포 → 유형: 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → 배포 → 권한 허용
      (기존 스크립트를 새 판으로 바꿀 때는: 배포 → 배포 관리 → 연필(수정) → 버전: 새 버전 → 배포)
   4) 웹 앱 주소(…/exec)와 비밀번호를 클라라 개인 페이지(/me/) [실시간 · 채점 → 시트 연결 설정]에 넣기
   - '접속' 탭: 학생 화면이 12초마다 신호를 보내 곡·학생당 한 줄을 덮어씁니다.
   - '제출' 탭: 학생이 시작·제출할 때 답안(JSON)을 구글폼 없이 이 시트에 바로 기록합니다.
   - 기록 지우기는 행을 삭제하지 않고 내용만 비운 뒤 남은 줄을 다시 채웁니다. */
const KEY = '여기에-비밀번호';
const TAB = '접속';
const COLS = ['키', '곡', '학번', '이름', '상태', '진행', '이탈/초/분할/붙여넣기', '마지막 신호', '처음 신호', '모드'];
const SUB_TAB = '제출';
const SUB_COLS = ['시각', '곡', '학번', '이름', '구분', '기록(JSON)'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.a === 'hb') return hb_(p);
    if (p.a === 'sub') return sub_(p);
    if (p.a === 'live') return auth_(p) ? live_(p) : out_({ ok: 0, err: 'key' });
    if (p.a === 'clear') return auth_(p) ? clear_(p) : out_({ ok: 0, err: 'key' });
    if (p.a === 'clearsub') return auth_(p) ? clearSub_(p) : out_({ ok: 0, err: 'key' });
    if (p.a === 'delsub') return auth_(p) ? delSub_(p) : out_({ ok: 0, err: 'key' });
  } catch (err) {
    return out_({ ok: 0, err: String(err) });
  }
  return out_({ ok: 0 });
}

function doPost(e) {
  const p = Object.assign({}, (e && e.parameter) || {});
  try {
    if (!p.data && e && e.postData && e.postData.contents) {
      const body = String(e.postData.contents || '').trim();
      if (body) {
        if (body.charAt(0) === '{') {
          const j = JSON.parse(body);
          if (j && String(j.app || '').indexOf('clara') === 0) { p.a = p.a || 'sub'; p.data = body; }
          else if (j) Object.assign(p, j);
        } else {
          body.split('&').forEach(part => {
            const eq = part.indexOf('=');
            if (eq > 0) {
              const k = decodeURIComponent(part.slice(0, eq).replace(/\+/g, ' '));
              const v = decodeURIComponent(part.slice(eq + 1).replace(/\+/g, ' '));
              if (p[k] == null) p[k] = v;
            }
          });
        }
      }
    }
    if (p.a === 'sub' || p.data) return sub_(p);
    if (p.a === 'hb') return hb_(p);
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

function subSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SUB_TAB);
  if (!sh) {
    sh = ss.insertSheet(SUB_TAB);
    sh.getRange(1, 1, 1, SUB_COLS.length).setValues([SUB_COLS]).setFontWeight('bold');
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

function sub_(p) {
  const raw = String(p.data || '').trim();
  if (!raw || raw.length > 45000 || raw.charAt(0) !== '{') return out_({ ok: 0, err: 'bad' });
  let o = null;
  try { o = JSON.parse(raw); } catch (e) { return out_({ ok: 0, err: 'json' }); }
  if (!o || String(o.app || '').indexOf('clara') !== 0) return out_({ ok: 0, err: 'app' });
  const card = cut_(o.card, 60), sid = cut_(o.sid, 12).replace(/\s/g, '');
  if (!card || !sid) return out_({ ok: 0, err: 'id' });
  const isStart = !!o.st;
  const kind = isStart ? '시작' : (o.mode === 'e' ? '평가' : '활동');
  const sigTag = o.sig ? '"sig":"' + String(o.sig) + '"' : '';

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = subSheet_(), last = sh.getLastRow();
    const all = last > 1 ? sh.getRange(2, 1, last - 1, SUB_COLS.length).getValues() : [];
    let targetRow = -1, empty = -1;
    for (let i = 0; i < all.length; i++) {
      const r = all[i], rCard = String(r[1] || ''), rSid = String(r[2] || ''), rKind = String(r[4] || ''), rJson = String(r[5] || '');
      if (!rCard && !rJson) { if (empty < 0) empty = i + 2; continue; }
      if (rCard !== card || rSid !== sid) continue;
      if (!isStart && (rJson === raw || (sigTag && rKind !== '시작' && rJson.indexOf(sigTag) >= 0))) {
        return out_({ ok: 1, dup: 1 });
      }
      if (isStart && rKind === '시작') { targetRow = i + 2; break; }
    }
    const now = new Date();
    if (targetRow < 0) targetRow = empty > 0 ? empty : last + 1;
    sh.getRange(targetRow, 1, 1, SUB_COLS.length).setValues([[now, card, sid, cut_(o.nm, 20), kind, raw]]);

    if (!isStart) {
      const lsh = sheet_(), lLast = lsh.getLastRow(), lKey = card + '|' + sid;
      const lKeys = lLast > 1 ? lsh.getRange(2, 1, lLast - 1, 1).getValues() : [];
      for (let j = 0; j < lKeys.length; j++) {
        if (lKeys[j][0] === lKey) {
          lsh.getRange(j + 2, 5).setValue('sub');
          lsh.getRange(j + 2, 8).setValue(now);
          break;
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: 1 });
}

function rows_() {
  const sh = sheet_(), last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
}

function subRows_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SUB_TAB);
  if (!sh) return [];
  const last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, SUB_COLS.length).getValues() : [];
}

function live_(p) {
  const card = cut_(p.card, 60);
  const allLive = rows_(), allSub = subRows_();
  const cardSet = {};
  allLive.forEach(r => { if (r[0] !== '' && r[1]) cardSet[String(r[1])] = 1; });
  allSub.forEach(r => { if (r[5] !== '' && r[1]) cardSet[String(r[1])] = 1; });
  const rows = allLive.filter(r => r[0] !== '' && (!card || r[1] === card)).map(r => ({
    card: r[1], sid: String(r[2]), nm: r[3], s: r[4], q: r[5], g: r[6],
    t: r[7] ? new Date(r[7]).getTime() : 0, t0: r[8] ? new Date(r[8]).getTime() : 0, m: r[9]
  }));
  const subs = allSub.filter(r => r[5] !== '' && (!card || r[1] === card)).map(r => String(r[5]));
  return out_({ ok: 1, v: 2, now: Date.now(), cards: Object.keys(cardSet), rows: rows, subs: subs });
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

function clearSub_(p) {
  const card = cut_(p.card, 60);
  if (!card) return out_({ ok: 0 });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = subSheet_(), all = subRows_();
    const keep = card === '__ALL__' ? [] : all.filter(r => r[5] !== '' && r[1] !== card);
    if (all.length) sh.getRange(2, 1, all.length, SUB_COLS.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, SUB_COLS.length).setValues(keep);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: 1 });
}

function delSub_(p) {
  const card = cut_(p.card, 60), sid = cut_(p.sid, 12).replace(/\s/g, ''), fp = cut_(p.fp, 40);
  if (!card || !sid || !fp) return out_({ ok: 0 });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = subSheet_(), all = subRows_();
    let removed = 0;
    const keep = all.filter(r => {
      if (r[5] === '') return false;
      if (!removed && String(r[1]) === card && String(r[2]) === sid && String(r[5]).indexOf(fp) >= 0) { removed = 1; return false; }
      return true;
    });
    if (all.length) sh.getRange(2, 1, all.length, SUB_COLS.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, SUB_COLS.length).setValues(keep);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: 1 });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
