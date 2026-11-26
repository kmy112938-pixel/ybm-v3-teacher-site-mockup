// Microsoft Graph(OneDrive/SharePoint) 어댑터 — 미구현(개발사 기존 연동 재사용 예정)
// 감지기는 아래 두 함수만 사용한다. 기존 연동이 같은 형태로 값을 돌려주면 그대로 연결된다.
//
// list(sim) → [{ driveId, path, name, size, modifiedAt, versionKey, complete, error? }]
//   driveId    : driveItem.id
//   path       : 감시 루트 기준 상대 경로 (parentReference.path + name)
//   size       : driveItem.size (없으면 null → '용량 비교 미실시')
//   modifiedAt : lastModifiedDateTime
//   versionKey : cTag(내용 변경 시에만 바뀜) 우선, 없으면 eTag
//   complete   : file 패싯이 있고 업로드 세션이 끝난 항목만 true
//   error      : 조회 실패 시 메시지(파일은 등록하지 않고 '재조회' 업무로 표시)
//   권장: /drives/{drive-id}/root:/{감시폴더}:/delta 로 변경분만 조회, 또는 변경 알림(subscription) + delta
//
// stat(path, sim) → 위와 같은 단일 항목 (재조회용)
//
// 확인 필요(개발사): 인증 방식(앱 권한/위임), 감시 대상 드라이브·폴더, 조회 주기, 변경 알림 사용 가능 여부
export function createGraphAdapter() {
  const notReady = () => { throw new Error('Graph 연동 미구현 — 개발사 기존 OneDrive 연동 확인 후 연결 필요'); };
  return { kind: 'graph', root: '(미설정)', list: notReady, stat: notReady };
}
