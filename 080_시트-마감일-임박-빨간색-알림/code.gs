/** 080. 마감 3일 이내 줄을 빨갛게 칠하고 메일로 알림 */
function highlightDeadlines() {
  const sheet = getActiveSheetSafe_();
  const rows = sheet.getDataRange().getValues();
  const today = new Date(); today.setHours(0, 0, 0, 0);
  let count = 0;
  for (let i = 1; i < rows.length; i++) {
    const due = new Date(rows[i][1]);
    if (isNaN(due)) continue;
    const diff = Math.round((due - today) / 86400000); // 남은 날수
    const range = sheet.getRange(i + 1, 1, 1, 2);
    if (diff >= 0 && diff <= 3) { range.setBackground('#f4c7c3'); count++; }
    else { range.setBackground(null); }
  }
  if (count > 0) {
    MailApp.sendEmail(Session.getActiveUser().getEmail(), '[마감 임박] ' + count + '건', '마감이 3일 이내인 할 일이 ' + count + '건 있습니다. 시트를 확인하세요.');
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
