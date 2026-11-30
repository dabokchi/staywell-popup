# staywell-popup

'잠시 살아도 잘 살도록 · 드림이룸 페스타 — 나만의 아지트 지도' 사전 설문 사이트
(GitHub Pages: https://dabokchi.github.io/staywell-popup/)

- `index.html` — 사이트 전체 (둥지 남기기 · 전국 둥지 지도 · 관리자)
- `apps-script-code.gs` — 구글 시트에 붙여넣는 Apps Script 웹 앱 코드
  (둥지 저장 / 철새 한마디 / 삭제 / 사진을 구글 드라이브 `staywell-popup-photos`에 저장 /
  `category` 열에 5대 분류 분리 저장 + 기존 행 일괄 정리 `migrateSheetCategories` /
  철새 스티커 좋아요 `likes` 열 자동 생성·증감)
- 사이트는 `category` 열이 분리된 행과, 예전처럼 `reason` 안에 `[분류] 본문` 이 들어 있는 행을
  모두 같은 분류로 읽습니다.
- 철새 스티커 좋아요: 장소 팝업과 목록 카드의 철새 스티커를 누르면 `likes` 가 오르내립니다.
  코드를 붙여넣기 전(예전 웹 앱)에는 서버로 보내지 않고 그 기기에만 표시됩니다.
