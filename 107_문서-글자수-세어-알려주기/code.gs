/** 107. 문서 글자 수 세기 */
function countText() {
  const text = DocumentApp.getActiveDocument().getBody().getText();
  const withSpace = text.length;
  const noSpace = text.replace(/\s/g, '').length;
  const words = text.trim() ? text.trim().split(/\s+/).length : 0;
  alertSafe_(
    '글자 수(공백 포함): ' + withSpace + '\n글자 수(공백 제외): ' + noSpace + '\n단어 수: ' + words);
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
