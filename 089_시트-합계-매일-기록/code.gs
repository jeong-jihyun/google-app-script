/** 089. 매일 합계를 기록 탭에 쌓기 */
function logDailyTotal() {
  const ss = SpreadsheetApp.getActive();
  const data = sheetByNameSafe_(ss, '데이터').getRange('B:B').getValues().flat();
  const total = data.reduce(function (a, v) { return a + (typeof v === 'number' ? v : 0); }, 0);
  let log = ss.getSheetByName('기록');
  if (!log) { log = ss.insertSheet('기록'); log.appendRow(['날짜', '합계']); }
  log.appendRow([new Date(), total]);
}

function setLogTrigger() {
  ScriptApp.newTrigger('logDailyTotal').timeBased().everyDays(1).atHour(23).create();
}

// [수정 2026-12-16] 이름으로 찾는 탭이 없으면 알 수 없는 null 오류 대신 쉬운 안내를 냅니다.
function sheetByNameSafe_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('「' + name + '」 탭이 없습니다. 시트 아래쪽 탭 이름을 「' + name + '」(으)로 바꾸거나 새로 만들어 주세요.');
  return sh;
}
