/**
 * 임시 정리용 — 테스트로 남긴 좋아요(deal_like / deal_unlike) 행을 모두 지웁니다.
 * 사용: Apps Script 편집기에서 Code.gs 끝에 붙여넣고 'cleanupTestLikes' 실행 후 붙여넣은 부분을 다시 지웁니다.
 * (배포 버전에는 영향을 주지 않습니다.)
 */
function cleanupTestLikes() {
  var sheet = getSheet_();
  var last = sheet.getLastRow();
  if (last < 2) {
    Logger.log('rows=0 removed=0');
    return;
  }
  var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var keep = [];
  var removed = 0;
  for (var i = 0; i < values.length; i++) {
    var type = String(values[i][2]).trim();
    if (type === 'deal_like' || type === 'deal_unlike') {
      removed++;
      continue;
    }
    keep.push(values[i]);
  }
  sheet.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  if (keep.length) {
    sheet.getRange(2, 1, keep.length, HEADERS.length).setValues(keep);
  }
  Logger.log('removed=' + removed + ' kept=' + keep.length);
}
