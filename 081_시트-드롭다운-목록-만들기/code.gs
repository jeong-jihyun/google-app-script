/** 081. 선택한 칸에 드롭다운 목록 만들기 */
function makeDropdown() {
  const range = getSelectedRangeSafe_(); // 지금 선택한 칸
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['진행 전', '진행 중', '완료'], true) // 고를 수 있는 값
    .setAllowInvalid(false)
    .build();
  range.setDataValidation(rule);
  SpreadsheetApp.getActive().toast('드롭다운을 만들었어요!');
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
