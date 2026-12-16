/** 115. '양식' 탭을 오늘 날짜 탭으로 복사 */
function copyTemplateToToday() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const template = ss.getSheetByName('양식');
  if (!template) {
    alertSafe_("'양식' 이라는 이름의 탭을 먼저 만들어 주세요.");
    return;
  }
  const name = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  if (ss.getSheetByName(name)) {
    alertSafe_('이미 오늘 탭이 있습니다: ' + name);
    return;
  }
  const copy = template.copyTo(ss).setName(name);
  ss.setActiveSheet(copy);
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
