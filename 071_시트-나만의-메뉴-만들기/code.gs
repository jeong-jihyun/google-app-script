/** 071. 시트를 열 때 나만의 메뉴 만들기 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('내 도구')
    .addItem('선택한 칸에 오늘 날짜 넣기', 'insertToday')
    .addItem('선택한 칸 지우기', 'clearSelected')
    .addToUi();
}

function insertToday() {
  const range = getSelectedRangeSafe_();
  range.setValue(new Date());
  range.setNumberFormat('yyyy-MM-dd');
}

function clearSelected() {
  getSelectedRangeSafe_().clearContent();
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
