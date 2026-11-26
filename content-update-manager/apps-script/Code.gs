// 업데이트 관리 — 허락한 구글 계정만 보는 웹앱
// 볼 수 있는 메일: Allowed.gs(또는 스크립트 속성 ALLOWED)에 쉼표로(예: a@gmail.com, b@squarenet.co.kr). '@회사도메인'이면 그 도메인 전체 허용
// 배포: 웹 앱 · 실행 = 웹 앱에 액세스하는 사용자 · 액세스 = Google 계정이 있는 모든 사용자

function doGet() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const allowed = String(PropertiesService.getScriptProperties().getProperty('ALLOWED') || ALLOWED_DEFAULT)
    .split(/[,\s]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
  const ok = email && allowed.some((a) => (a.charAt(0) === '@' ? email.endsWith(a) : email === a));
  if (!ok) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:48px;text-align:center">' +
      '<h2 style="font-size:20px">볼 수 있는 계정이 아닙니다</h2>' +
      '<p style="color:#6b7280">' + (email ? email.replace(/[<>&"]/g, '') + ' 계정은 등록되지 않았습니다. 담당자에게 요청하세요.' : '구글 계정으로 로그인한 뒤 다시 열어 주세요.') + '</p></div>'
    ).setTitle('업데이트 관리');
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('업데이트 관리')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
