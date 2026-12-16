/** 136. 문서 단어 일괄 바꾸기 */
function replaceWords() {
  const FIND = '회사명';      // 바꾸세요: 찾을 단어
  const REPLACE = '우리회사'; // 바꾸세요: 새 단어
  const body = DocumentApp.getActiveDocument().getBody();
  body.replaceText(FIND, REPLACE);
  alertSafe_('바꾸기를 마쳤어요.');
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
