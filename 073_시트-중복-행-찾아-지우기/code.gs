/** 073. 1열 기준으로 중복 줄 지우기 (1행은 제목이라 건드리지 않음) */
function removeDuplicates() {
  const sheet = getActiveSheetSafe_();
  const values = sheet.getDataRange().getValues();
  let removed = 0;
  // 아래에서부터 지워야 줄 번호가 밀리지 않습니다.
  const first = {};
  const toDelete = [];
  for (let i = 1; i < values.length; i++) {
    const key = values[i][0];
    if (first[key]) { toDelete.push(i + 1); } else { first[key] = true; }
  }
  toDelete.reverse().forEach(function (row) { sheet.deleteRow(row); removed++; });
  alertSafe_('중복 ' + removed + '줄을 지웠습니다.');
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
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
