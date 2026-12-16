/** 087. 전화번호 모양 통일 */
function fixPhones() {
  const range = getSelectedRangeSafe_();
  const values = range.getValues().map(function (row) {
    return row.map(function (v) {
      const d = String(v).replace(/[^0-9]/g, '');       // 숫자만 남기기
      if (d.length === 11) return d.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3');
      if (d.length === 10) return d.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3');
      return v; // 모양이 다르면 그대로 둠
    });
  });
  range.setNumberFormat('@'); // 글자로 저장해야 앞의 0이 안 사라져요
  range.setValues(values);
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
}
