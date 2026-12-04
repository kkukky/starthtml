# 엘리트 시작화면 (starthtml)

A+에셋 크롬 시작화면 HTML과 구글 시트용 `Code.gs`를 보관하는 저장소입니다.

| 파일 | 설명 |
|---|---|
| `start.html` | 시작화면 최신 버전 (탭 제목과 `app-version` 메타에 버전이 적혀 있음) |
| `Code.gs` | 구글 시트 Apps Script 코드 (시트에 붙여 넣고 새 버전으로 배포) |
| `update.bat` / `update.ps1` | 내 컴퓨터 폴더의 시작화면을 최신으로 바꾸는 도구 (윈도우) |

## 내 컴퓨터에서 업데이트하기
1. `update.bat`, `update.ps1` 두 파일을 시작화면을 둘 폴더에 같이 둡니다. (드롭박스 폴더 추천 — 다른 컴퓨터에도 자동 반영)
2. `update.bat`을 더블클릭하면 그 폴더에 `엘리트 시작화면.html`이 최신 버전으로 만들어집니다.
3. 이전 파일은 같은 폴더의 `이전버전` 폴더에 `엘리트 시작화면_v1.12.html`처럼 보관됩니다. 이미 최신이면 아무것도 바꾸지 않습니다.
4. 크롬 시작 페이지(또는 즐겨찾기)는 항상 `엘리트 시작화면.html` 한 파일만 가리키면 됩니다.

윈도우를 켤 때마다 자동으로 받으려면 작업 스케줄러에서 [로그온할 때] 실행하는 작업을 만들고, 프로그램에 `powershell`, 인수에 `-NoProfile -ExecutionPolicy Bypass -File "update.ps1 이 있는 폴더 경로\update.ps1" -Quiet`를 넣으세요.

## 저장소를 비공개로 바꾼 뒤
GitHub > Settings > Developer settings > Personal access tokens > Fine-grained tokens에서 이 저장소 하나만, `Contents: Read-only` 권한으로 토큰을 만들고, 그 글자를 `update.bat`과 같은 폴더의 `github-token.txt` 파일에 한 줄로 저장하세요. (이 파일은 저장소에 올라가지 않습니다.)

## 새 버전 올리기 (Claude)
`start.html`을 새 버전으로 바꾸고 커밋한 뒤 `v1.xx` 태그를 붙입니다. 업데이트 도구는 항상 `main`의 `start.html`을 받아 갑니다.
