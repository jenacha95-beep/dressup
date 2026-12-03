// Google Apps Script — 웨딩드레스 투어 기록 웹훅
//
// 설치 방법
// 1. 구글 시트를 새로 만든다 (또는 기존 시트를 써도 됨)
// 2. 메뉴 "확장 프로그램 → Apps Script"를 연다
// 3. 기본으로 있던 코드를 지우고 이 파일 내용을 전부 붙여넣는다
// 4. 저장 (Ctrl+S / Cmd+S)
// 5. 오른쪽 위 "배포 → 새 배포" 클릭
//    - 유형 선택(톱니바퀴)에서 "웹 앱" 선택
//    - 실행 권한: "나" (본인 계정)
//    - 액세스 권한이 있는 사용자: "모든 사용자"
//    - "배포" 클릭 → 권한 승인 화면이 뜨면 본인 계정으로 승인
// 6. 배포 완료 후 나오는 "웹 앱 URL"을 복사해서 Claude에게 전달
//    (예: https://script.google.com/macros/s/AKfycb.../exec)
//
// 이후 시트 내용을 지우거나 열을 바꾸고 싶으면 이 스크립트도 같이 맞춰서 고치면 된다.
// 코드만 수정하고 "배포 → 배포 관리 → 기존 배포 수정(연필 아이콘) → 새 버전"으로
// 다시 배포하면 URL은 그대로 유지된다 (URL이 바뀌면 Claude에게 다시 알려줘야 함).

// 앱(index.html)의 BACKUP_COLUMNS와 반드시 같은 순서로 맞춰야 한다
var HEADER = [
  '매장명', '방문일', '드레스명', '가격', '별점', '실루엣', '넥라인', '소매',
  '스커트 원단', '보디스 원단', '소매 원단', '뒷모습', '트레인', '메모', 'AI 프롬프트', '_raw',
];

function doPost(e) {
  // 동시에 여러 사람이 거의 같은 순간에 제출해도 한 줄씩 순서대로 쓰이게 짧게 잠근다
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    // 시트가 비어있으면(처음 한 번) 헤더 행부터 써둔다
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADER);
    }

    var row = JSON.parse(e.postData.contents);
    sheet.appendRow(row);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
