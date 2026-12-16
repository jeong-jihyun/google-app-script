/** 119. 고른 범위의 서식만 지우기 (내용은 유지) */
function clearFormatOnly() {
  const range = getSelectedRangeSafe_();
  range.clearFormat();
  SpreadsheetApp.getActive().toast('서식을 지웠습니다.', '완료', 3);
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
