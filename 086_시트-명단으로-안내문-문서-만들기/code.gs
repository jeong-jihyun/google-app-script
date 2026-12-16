/** 086. 명단(A:이름 B:날짜 C:장소)으로 안내문 문서 만들기 */
function makeNotices() {
  const rows = getActiveSheetSafe_().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const name = rows[i][0], date = rows[i][1], place = rows[i][2];
    if (!name) continue;
    const doc = DocumentApp.create('안내문_' + name);
    const body = doc.getBody();
    body.appendParagraph(name + '님께').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph('아래 일정에 참석해 주시기 바랍니다.');
    body.appendParagraph('날짜: ' + date);
    body.appendParagraph('장소: ' + place);
    doc.saveAndClose();
  }
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
