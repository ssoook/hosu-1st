/**
 * 호수 돌잔치 초대장 — 투표 저장용 구글 Apps Script
 *
 * 세팅 방법 (5분):
 * 1. sheets.new 접속 → 새 구글 시트 생성 (이름 아무거나)
 * 2. 상단 메뉴 [확장 프로그램] → [Apps Script] 클릭
 * 3. 기존 코드 지우고 이 파일 전체를 붙여넣기 → 저장
 * 4. 우측 상단 [배포] → [새 배포] → 유형: 웹 앱
 *    - 실행 계정: 나
 *    - 액세스 권한: "모든 사용자"  ← 중요!
 * 5. [배포] 누르고 권한 승인 → 생성된 웹 앱 URL 복사
 * 6. 초대장 HTML의 CONFIG.SCRIPT_URL 에 붙여넣기 → 끝!
 *
 * 투표가 들어오면 시트에 실시간으로 쌓입니다.
 */

const SHEET_NAME = 'votes';

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['시간', '이름', '돌잡이', '붕어빵']);
  }
  return sh;
}

// 투표 저장
function doPost(e) {
  const p = e.parameter;
  getSheet().appendRow([new Date(), p.name || '', p.poll1 || '', p.poll2 || '']);
  return json({ ok: true });
}

// 결과 조회
function doGet(e) {
  if (e.parameter.action === 'results') {
    const rows = getSheet().getDataRange().getValues().slice(1); // 헤더 제외
    const votes = rows.map(r => ({ name: r[1], poll1: r[2], poll2: r[3] }));
    return json({ votes: votes });
  }
  return json({ ok: true, info: 'hosu-dol-votes' });
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
