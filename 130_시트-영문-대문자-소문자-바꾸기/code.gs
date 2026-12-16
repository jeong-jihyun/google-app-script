/** 130. 영문 대소문자 바꾸기 */
function convertCase(mode) {
  const range = getSelectedRangeSafe_();
  const values = range.getValues().map(row => row.map(v => {
    if (typeof v !== 'string') return v;
    if (mode === 'upper') return v.toUpperCase();
    if (mode === 'lower') return v.toLowerCase();
    return v.toLowerCase().replace(/(^|\s)([a-z])/g, (m, a, b) => a + b.toUpperCase());
  }));
  range.setValues(values);
}
function toUpper() { convertCase('upper'); }   // ABC
function toLower() { convertCase('lower'); }   // abc
function toTitle() { convertCase('title'); }   // Abc Def

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
