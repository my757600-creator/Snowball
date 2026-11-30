/**
 * 눈싸움 퀴즈 배틀 – 공유 문제집 서버 (Google Apps Script)
 * 구글시트 → 확장 프로그램 → Apps Script 에 이 코드를 통째로 붙여넣고
 * 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자) 로 배포하세요.
 *
 * 시트 '공유문제' 열: id | 과목 | 작성자 | 문제수 | 등록일 | 공개 | 문제(JSON) | 삭제키
 * '공개' 칸을 FALSE 로 바꾸면 그 문제집은 목록에서 숨겨집니다.
 */
const SHEET = '공유문제';
const HEAD = ['id', '과목', '작성자', '문제수', '등록일', '공개', '문제(JSON)', '삭제키'];
const MAX_Q = 100;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange('A1:H1').setFontWeight('bold').setBackground('#e7e4ff');
    sh.setColumnWidth(7, 300);
  }
  return sh;
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function clean_(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n); }

function doGet(e) {
  try {
    const cache = CacheService.getScriptCache();
    const hit = cache.get('list');
    if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
    const rows = sheet_().getDataRange().getValues().slice(1);
    const sets = [];
    for (const r of rows) {
      if (!r[0] || String(r[5]).toUpperCase() === 'FALSE') continue;
      let qs = [];
      try { qs = JSON.parse(r[6]); } catch (err) { continue; }
      const d = r[4] instanceof Date ? Utilities.formatDate(r[4], 'Asia/Seoul', 'yyyy-MM-dd') : String(r[4]).slice(0, 10);
      sets.push({ id: String(r[0]), name: String(r[1]), author: String(r[2]), count: qs.length, date: d, qs });
    }
    sets.reverse();
    const json = JSON.stringify({ ok: true, sets });
    if (json.length < 90000) cache.put('list', json, 60);
    return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    lock.waitLock(10000);
    const sh = sheet_();
    if (body.action === 'share') {
      const cache = CacheService.getScriptCache();
      const n = Number(cache.get('rate') || 0);
      if (n > 30) return out_({ ok: false, error: '잠시 후 다시 시도해 주세요.' });
      cache.put('rate', String(n + 1), 60);
      const name = clean_(body.name, 30), author = clean_(body.author, 20);
      if (!name || !author) return out_({ ok: false, error: '과목 이름과 작성자를 입력해 주세요.' });
      const qs = (Array.isArray(body.qs) ? body.qs : []).slice(0, MAX_Q).map(q => ({
        q: clean_(q && q.q, 200), a: clean_(q && q.a, 60),
        w: (Array.isArray(q && q.w) ? q.w : []).map(x => clean_(x, 60)).filter(Boolean).slice(0, 3),
        e: clean_(q && q.e, 300)
      })).map(q => { if (!q.e) delete q.e; return q; }).filter(q => q.q && q.a && q.w.length);
      if (!qs.length) return out_({ ok: false, error: '올바른 문제가 없어요.' });
      const id = Utilities.getUuid().slice(0, 8), key = Utilities.getUuid();
      sh.appendRow([id, name, author, qs.length, new Date(), true, JSON.stringify(qs), key]);
      cache.remove('list');
      return out_({ ok: true, id, key, count: qs.length });
    }
    if (body.action === 'delete') {
      const rows = sh.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === String(body.id) && String(rows[i][7]) === String(body.key)) {
          sh.deleteRow(i + 1);
          CacheService.getScriptCache().remove('list');
          return out_({ ok: true });
        }
      }
      return out_({ ok: false, error: '삭제할 수 없어요 (내가 올린 문제집만 삭제 가능).' });
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
