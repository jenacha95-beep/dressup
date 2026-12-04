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
// 이미 한 번 배포했고 코드만 바뀐 경우 (URL은 그대로 유지됨):
// "배포 → 배포 관리" → 기존 배포 옆 연필(수정) 아이콘 → 버전: "새 버전" → 배포
//
// 이후 시트 내용을 지우거나 열을 바꾸고 싶으면 이 스크립트도 같이 맞춰서 고치면 된다.

// 앱(index.html)의 BACKUP_COLUMNS와 반드시 같은 순서로 맞춰야 한다.
// '상태'는 맨 앞 칸 — 기록이 앱에서 삭제되면 이 칸에 "삭제됨"이라고 표시된다
// (행 자체는 안 지운다 — 영구 기록 + 삭제 여부를 한눈에 보기 위해)
var HEADER = [
  '상태', '매장명', '방문일', '드레스명', '가격', '별점', '실루엣', '넥라인', '소매',
  '스커트 원단', '보디스 원단', '소매 원단', '뒷모습', '트레인', '메모', 'AI 프롬프트', '_raw',
];
var STATUS_COL = 1; // '상태' 열 번호 (1-based, 시트 A열)
var RAW_COL_INDEX0 = HEADER.indexOf('_raw'); // 0-based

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

    var payload = JSON.parse(e.postData.contents);

    // 기록 삭제 알림 — 행을 지우지 않고 '상태' 칸만 "삭제됨"으로 표시
    if (payload && payload.type === 'delete') {
      var rowToMark = findRowById(sheet, payload.id);
      if (rowToMark) {
        sheet.getRange(rowToMark, STATUS_COL).setValue('삭제됨');
      }
      return respond({ ok: true });
    }

    // 기록 저장 — 같은 id의 기존 행이 있으면 덮어쓰고(upsert), 없으면 새로 추가.
    // 같은 카드를 수정 없이 다시 열었다 나가기만 해도 매번 저장이 호출돼서,
    // 그냥 매번 추가(appendRow)하면 똑같은 카드가 행만 계속 쌓이는 문제가 있었다
    var row = (payload && payload.type === 'upsert') ? payload.row : payload;
    var incomingId = extractId(row[RAW_COL_INDEX0]);
    var existingRow = findRowById(sheet, incomingId);
    if (existingRow) {
      sheet.getRange(existingRow, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return respond({ ok: true });
  } catch (err) {
    return respond({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function respond(body) {
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

function extractId(rawJson) {
  try {
    return JSON.parse(rawJson).id;
  } catch (e) {
    return null;
  }
}

// _raw 열(JSON)에서 id를 꺼내 비교해, 일치하는 첫 행 번호(1-based)를 찾는다.
// 없으면 null
function findRowById(sheet, id) {
  if (!id) return null;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var values = sheet.getRange(2, RAW_COL_INDEX0 + 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (extractId(values[i][0]) === id) return i + 2;
  }
  return null;
}
