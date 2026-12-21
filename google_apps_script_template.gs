// 일오그룹건축사사무소 - 무료 사전상담 구글 시트 자동 백업 & 이메일 실시간 알림 스크립트
// 설치 방법: 구글 시트 생성 -> [확장 프로그램] -> [Apps Script] -> 아래 코드 붙여넣기 -> [배포] -> [새 배포] -> [웹 앱] (실행 주체: 나 / 액세스 권한: 모든 사용자)

const TARGET_EMAIL = "ikw7494@naver.com";

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || "{}");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheets()[0];

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["접수일시", "건물 주소", "위반 추정 내용", "회신 연락처", "추가 문의", "자가진단 선택"]);
      sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#0B1320").setFontColor("#FFFFFF");
    }

    const now = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
    sheet.appendRow([
      now,
      data.address || "",
      data.issue || "",
      data.reply || "",
      data.memo || "",
      data.diag || ""
    ]);

    const subject = "[일오그룹 홈페이지 상담접수] " + (data.address || "신규 문의");
    const body = [
      "일오그룹건축사사무소 홈페이지(ilogroup.kr)에서 새로운 무료 사전상담이 접수되었습니다.",
      "",
      "■ 접수일시: " + now,
      "■ 건물 주소: " + (data.address || "-"),
      "■ 위반 추정 내용: " + (data.issue || "-"),
      "■ 회신 연락처: " + (data.reply || "-"),
      "■ 추가 문의: " + (data.memo || "-"),
      data.diag ? "■ 자가진단: " + data.diag : "",
      "",
      "※ 본 내용은 일오그룹 구글 시트에도 자동 저장되었습니다."
    ].filter(Boolean).join("\n");

    MailApp.sendEmail(TARGET_EMAIL, subject, body);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
