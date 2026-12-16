/** 147. 문서 글자 수 세기 */
function countText() {
  const text = DocumentApp.getActiveDocument().getBody().getText();
  const withSpace = text.length;
  const noSpace = text.replace(/\s/g, '').length;
  const words = text.trim() === '' ? 0 : text.trim().split(/\s+/).length;
  alertSafe_(
    '공백 포함: ' + withSpace + '자\n공백 제외: ' + noSpace + '자\n단어: ' + words + '개');
}

// [수정 2026-12-16] 화면이 없을 때(실행 URL·예약 실행)는 알림창 대신 실행 기록(로그)에 남깁니다.
function alertSafe_() {
  try {
    const ui = DocumentApp.getUi();
    return ui.alert.apply(ui, arguments);
  } catch (e) {
    Logger.log(Array.prototype.slice.call(arguments).join(' '));
  }
}
