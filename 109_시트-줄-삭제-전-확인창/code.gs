/** 109. 선택한 줄을 확인 후 삭제 */
function deleteWithConfirm() {
  const ui = SpreadsheetApp.getUi();
  const range = getSelectedRangeSafe_();
  const first = range.getRow();
  const count = range.getNumRows();
  const answer = ui.alert('줄 삭제', first + '번 줄부터 ' + count + '줄을 지울까요?', ui.ButtonSet.YES_NO);
  if (answer === ui.Button.YES) {
    getActiveSheetSafe_().deleteRows(first, count);
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
