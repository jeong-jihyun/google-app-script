/** 148. 빈 칸 노란색 표시 */
function highlightBlanks() {
  const sheet = getActiveSheetSafe_();
  const range = sheet.getDataRange();
  const values = range.getValues();
  let count = 0;
  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (values[r][c] === '') {
        range.getCell(r + 1, c + 1).setBackground('#fff59d');
        count++;
      }
    }
  }
  alertSafe_('빈 칸 ' + count + '개를 표시했습니다.');
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}

// [수정 2026-12-16] 화면이 없을 때(실행 URL·예약 실행)는 알림창 대신 실행 기록(로그)에 남깁니다.
function alertSafe_() {
  try {
    const ui = SpreadsheetApp.getUi();
    return ui.alert.apply(ui, arguments);
  } catch (e) {
    Logger.log(Array.prototype.slice.call(arguments).join(' '));
  }
}
