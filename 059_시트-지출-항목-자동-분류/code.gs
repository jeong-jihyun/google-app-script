/** 059. 지출 항목 자동 분류 */
const CATEGORIES = ['식비', '교통', '쇼핑', '문화', '건강', '주거', '기타'];

function classifyExpenses() {
  const sheet = getActiveSheetSafe_();
  const last = sheet.getLastRow();
  for (let r = 2; r <= last; r++) {
    const memo = sheet.getRange(r, 1).getValue();
    if (!memo || sheet.getRange(r, 3).getValue()) continue;
    const answer = askGemini_('지출 내용: "' + memo + '"\n다음 중 가장 알맞은 항목 하나만 단어로 답해 줘: ' + CATEGORIES.join(', ')).trim();
    sheet.getRange(r, 3).setValue(CATEGORIES.indexOf(answer) >= 0 ? answer : '기타');
  }
}

// ---- 공통 도우미 (Gemini) ----
function askGemini_(prompt) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) throw new Error('스크립트 속성에 GEMINI_API_KEY 가 없습니다.');
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Gemini 호출 실패: ' + res.getContentText());
  return JSON.parse(res.getContentText()).candidates[0].content.parts[0].text;
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
