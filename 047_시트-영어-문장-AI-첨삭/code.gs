/**
 * 047. 영어 문장(A열) 첨삭 → 고친 문장(B열), 이유(C열) (Claude 사용)
 */
function correctEnglish() {
  const sheet = getActiveSheetSafe_();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, 2).getValues();
  rows.forEach(function (row, i) {
    if (row[0] && !row[1]) {
      const out = askClaude_('아래 영어 문장을 자연스럽게 고쳐 줘. 반드시 이 형식으로만 답해:\n고친 문장 || 한국어로 이유 한 줄\n\n' + row[0]);
      const parts = out.split('||');
      sheet.getRange(i + 2, 2, 1, 2).setValues([[(parts[0] || '').trim(), (parts[1] || '').trim()]]);
    }
  });
}

// ---- 공통 도우미 (001번과 같은 방식) ----
const CLAUDE_MODEL = 'claude-sonnet-5-5';

function askClaude_(prompt) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('CLAUDE_API_KEY');
  if (!apiKey) throw new Error('스크립트 속성에 CLAUDE_API_KEY 가 없습니다.');
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': apiKey, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({
      model: CLAUDE_MODEL,
      max_tokens: 1024,
      messages: [{ role: 'user', content: prompt }]
    }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Claude 호출 실패: ' + res.getContentText());
  return JSON.parse(res.getContentText()).content[0].text;
}

// [수정 2026-12-16] 실행 URL·예약 실행처럼 열린 화면이 없으면 '열린 탭'이 비어 오류가 납니다.
// 그럴 때는 첫 번째 탭을 씁니다.
function getActiveSheetSafe_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트에 연결되어 있지 않습니다. 시트를 열고 확장 프로그램 → Apps Script 에서 만들거나, 시트 주소로 다시 등록하세요.');
  return SpreadsheetApp.getActiveSheet() || ss.getActiveSheet() || ss.getSheets()[0];
}
