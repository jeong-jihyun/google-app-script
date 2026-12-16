/** 091. 선택한 칸에 오늘 날짜 넣기 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('내 도구')
    .addItem('선택한 칸에 오늘 날짜', 'putToday')
    .addToUi();
}

function putToday() {
  const range = getSelectedRangeSafe_();
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  range.setValue(today);
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
