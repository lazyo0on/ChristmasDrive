// Google 스프레드시트 [확장 프로그램 -> Apps Script]에 붙여넣고
// [배포 -> 새 배포 -> 웹 앱 -> 액세스 권한: 모든 사용자]로 배포하세요.
// 발급된 웹 앱 URL(https://script.google.com/macros/s/.../exec)을
// index.html의 LEADERBOARD_CONFIG.APPS_SCRIPT_URL 에 넣으면 읽기/쓰기가 완전 자동 동기화됩니다!

const SHEET_ID = '1oeX5efePnQyVUUarlUbLX_BgH1_klz6t4aUOmAcI64Y';

function getTargetSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return ss.getSheets()[0]; // gid=0 첫 번째 시트 (A: 일시, B: 팀명, C: 기록, D: 난이도)
}

function doGet() {
  const sheet = getTargetSheet_();
  const rows = sheet.getDataRange().getDisplayValues();
  const records = [];
  for (let i = 0; i < rows.length; i++) {
    const [date, team, record, difficulty] = rows[i];
    if (!team || !record) continue;
    if (i === 0 && (team === '팀명' || record === '기록')) continue;
    records.push({ date, team, record, difficulty: difficulty || '일반' });
  }
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, records }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const date = String(body.date || Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')).trim();
    const team = String(body.team || '').trim().slice(0, 16);
    const record = String(body.record || '').trim().slice(0, 12);
    const difficulty = String(body.difficulty || '일반').trim().slice(0, 20);
    if (!team || !record) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: 'missing_fields' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const sheet = getTargetSheet_();
    // A: 일시, B: 팀명, C: 기록(문자열 유지 위해 앞에 ' 부착 방지: 텍스트로 기록), D: 난이도
    sheet.appendRow([date, team, "'" + record, difficulty]);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
