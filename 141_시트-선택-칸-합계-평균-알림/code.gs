/** 141. 고른 칸의 합계·평균 알림 */
function showSum() {
  const values = getSelectedRangeSafe_().getValues().flat();
  const nums = values.filter(v => typeof v === 'number');
  if (nums.length === 0) {
    alertSafe_('숫자가 들어 있는 칸을 먼저 고르세요.');
    return;
  }
  const sum = nums.reduce((a, b) => a + b, 0);
  const avg = sum / nums.length;
  alertSafe_(
    '개수: ' + nums.length + '\n합계: ' + sum + '\n평균: ' + avg.toFixed(2));
}

// [수정 2026-12-16] 선택한 칸이 없으면(실행 URL·예약 실행 등) 알아보기 쉬운 오류를 냅니다.
function getSelectedRangeSafe_() {
  const range = SpreadsheetApp.getActiveRange();
  if (!range) throw new Error('선택한 칸이 없습니다. 시트를 열고 칸을 고른 뒤 메뉴나 편집기에서 실행하세요.');
  return range;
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
