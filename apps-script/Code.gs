/**
 * 2027 사외교육 수강 신청 → 구글 시트 저장용 Apps Script
 * 사용법: 구글 시트 '2027 사외교육 신청 결과' → 확장 프로그램 → Apps Script
 *        → 이 코드 전체 붙여넣기 → 저장 → 배포 → 새 배포 → 유형: 웹 앱
 *        → 실행: 나 / 액세스 권한: 모든 사용자 → 배포 → 웹 앱 URL 복사
 */
const SHEET_NAME = '신청내역';
const ADMIN_KEY = '0000';   // 집계 화면 비밀번호와 같게 유지
const COLS = 16;

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || '').trim();
    if (!name || !Array.isArray(d.items) || !d.items.length) return out({ ok: false, error: '이름 또는 과정 없음' });
    const emp = String(d.emp || '').trim();
    const key = name + '|' + emp;
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);

    // 같은 사람(이름+사번)의 이전 신청은 지우고 마지막 신청만 남김
    const last = sh.getLastRow();
    if (last > 1) {
      const keys = sh.getRange(2, COLS, last - 1, 1).getValues();
      for (let i = keys.length - 1; i >= 0; i--) if (keys[i][0] === key) sh.deleteRow(i + 2);
    }

    const now = new Date();
    const t = v => String(v == null ? '' : v).slice(0, 500);
    const n = v => (v === null || v === '' || isNaN(Number(v))) ? '' : Number(v);
    const rows = d.items.slice(0, 50).map((x, i) => [
      now, t(name), emp ? "'" + t(emp) : '', t(d.team), t(d.rank), i + 1,
      t(x.inst), t(x.n), t(x.month), t(x.sched), n(x.d), n(x.f),
      t(x.why), t(x.memo), x.custom ? 'Y' : '', key
    ]);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, COLS).setValues(rows);
    return out({ ok: true, count: rows.length });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 담당자 집계 화면이 전체 신청내역을 불러올 때 사용 (?key=비밀번호)
function doGet(e) {
  if (String((e.parameter || {}).key || '') !== ADMIN_KEY) return out({ ok: false, error: 'key' });
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS).getDisplayValues() : [];
  return out({ ok: true, rows: rows });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
