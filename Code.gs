// ============================================================
// Google Apps Script — 고객 정보 수집 백엔드
// 이 파일은 Google Apps Script 편집기에 붙여넣어 사용합니다.
// ============================================================

// ============================
// 설정: 구글 스프레드시트 ID를 여기에 입력하세요.
// 스프레드시트 URL에서 /d/ 뒤, /edit 앞의 긴 문자열이 ID입니다.
// 예) https://docs.google.com/spreadsheets/d/[여기가_ID]/edit
// ============================
var SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID';

// 데이터를 저장할 시트 이름 (스프레드시트 하단 탭 이름과 동일하게)
var SHEET_NAME = '고객정보';

// ============================
// doPost: 프론트엔드에서 POST 요청이 오면 자동으로 실행되는 함수
// ============================
function doPost(e) {
  // CORS 헤더 설정 — 외부 도메인(HTML 파일)에서 요청이 가능하도록 허용
  var output = ContentService.createTextOutput();
  output.setMimeType(ContentService.MimeType.JSON);

  try {
    // 전송된 데이터 꺼내기
    var params   = e.parameter;
    var name     = params.name     || '';
    var phone    = params.phone    || '';
    var email    = params.email    || '';
    var category = params.category || '선택 안 함';
    var agreed   = params.agreed   || '';

    // 필수값 서버측 재검증 (프론트엔드 우회 방지)
    if (!name || !phone || !email || agreed !== '동의') {
      output.setContent(JSON.stringify({ status: 'error', message: '필수 항목 누락' }));
      return output;
    }

    // 스프레드시트 열기
    var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      // 시트가 없으면 자동 생성 후 헤더 추가
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(['접수일시', '이름', '전화번호', '이메일', '관심분류', '동의여부']);
    }

    // ============================
    // 중복 확인 (이메일 또는 전화번호가 이미 있는지 체크)
    // ============================
    var lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      // 2행부터 마지막 행까지의 데이터를 읽어옴 (1행은 헤더)
      var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();

      for (var i = 0; i < data.length; i++) {
        var existingPhone = data[i][2]; // 3번째 컬럼 = 전화번호
        var existingEmail = data[i][3]; // 4번째 컬럼 = 이메일

        if (existingPhone === phone || existingEmail === email) {
          // 중복 발견 — 프론트엔드에 duplicate 상태 반환
          output.setContent(JSON.stringify({ status: 'duplicate' }));
          return output;
        }
      }
    }

    // ============================
    // 접수일시 생성 (한국 시간 기준)
    // ============================
    var now = new Date();
    // Google Apps Script는 UTC 기준이므로 +9시간 보정
    var kst = new Date(now.getTime() + (9 * 60 * 60 * 1000));
    var timestamp =
      kst.getFullYear() + '-' +
      pad(kst.getMonth() + 1) + '-' +
      pad(kst.getDate()) + ' ' +
      pad(kst.getHours()) + ':' +
      pad(kst.getMinutes()) + ':' +
      pad(kst.getSeconds());

    // ============================
    // 시트 마지막 행에 데이터 추가
    // 컬럼 순서: 접수일시 | 이름 | 전화번호 | 이메일 | 관심분류 | 동의여부
    // ============================
    sheet.appendRow([timestamp, name, phone, email, category, agreed]);

    // 성공 응답 반환
    output.setContent(JSON.stringify({ status: 'success' }));

  } catch (err) {
    // 오류 발생 시 에러 메시지 반환
    output.setContent(JSON.stringify({ status: 'error', message: err.toString() }));
  }

  return output;
}

// ============================
// doGet: 브라우저 주소창에 URL을 직접 입력했을 때 실행
// 배포 URL이 정상인지 테스트할 때 사용합니다.
// ============================
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'API가 정상 동작 중입니다.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================
// 숫자를 2자리로 만드는 헬퍼 함수 (예: 9 → "09")
// ============================
function pad(n) {
  return n < 10 ? '0' + n : String(n);
}
