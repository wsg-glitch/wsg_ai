# WSG AI 관리 상태 (`wsg_ai`)

> **클로드 규칙:** 이 파일만 먼저 읽고 작업한다. 무관한 파일 전체 스캔은 하지 않는다. 작업 후 최근 완료 작업(최대 3건)과 다음 할 일을 갱신한다. 작업은 단계별로 나누고 단계가 끝날 때마다 바로 저장한다.

- **최종 업데이트:** 2026-12-17
- **대상 폴더:** `wsg_ai` (관제 프로그램) / 하위 4-1: `wsg_ai_auto` (확장이 보낸 값 수신·대화이력, `wsg_ai_auto/status_ai_auto.md`)
- **업무 범위:** 클로드, 제미나이 등 AI 사용현황 관리

## 구성 (코드 확인: Code.js, appsscript.json)
- **Claude ID 관제 프로그램:** 구글 시트에 붙은 앱스 스크립트. 시트 메뉴(팝업·독립 창·사이드바)와 웹앱(`doGet` → `ControlPanel.html`)으로 열린다.
- **시트:** `통합현황`(Claude), `통합현황_서비스명`(Gemini 등, 서비스마다 1장), `작업이력`, `메모처리내역`. 계정은 9행부터이며 A=ID, B·C=최근 대화 시각·제목, D=상태, E·F=재사용 예정, G=최근 확인, H=비고, K=최종사용, L=메모, N=표시이름, O=브라우저, P=최근 대화 5건.
- **Code.js 서버 함수:** 조회 `getDashboardData` / 계정·서비스 추가 `addNewAccount`, `addService` / 상태 변경 `updateAccountStatus`, `updateStatusSimple` / 메모 `memoOp`, `getMemoHistory` / 로그인 `Login.js`(`login`, `logout`, `whoAmI`, `requireAuth_`, 시트 `직원코드`, 편집기 실행 `setupStaffSheet`, `applyStaffCodes`)
- **Receiver.gs (정리 필요):** 2026-11-26에 이 폴더에 둔 **구버전 사본**이다. 확인 결과 이 폴더(`wsg_ai`)와 `wsg_ai_auto`는 서로 다른 Apps Script 프로젝트(scriptId 다름)이고, 실제 수신 코드는 `wsg_ai_auto\Receiver.js`(대화이력 누적 포함, 12-17 최신)다. 이 폴더에서 `clasp push` 하면 `.gs`도 관제 프로젝트로 올라가 `parseRecent_` 등 이름이 Code.js와 겹치므로 push 전에 이 폴더에서 빼야 한다.
- **현재 웹앱 액세스:** `나만`(MYSELF). 서버 함수에 개인 코드 검사를 넣었고 배포·로그인 시험을 통과했다(2단계 완료). 액세스 확대는 3단계에서 하며, 확대 후에는 로그인 없이 데이터가 보이지 않는지 다른 기기에서 확인한다. 시트 편집 권한이 있는 사람은 시트 메뉴로 열 때 코드 없이 관리자 권한이라 시트는 관리자만 갖는다.

## 최근 완료 작업 (최대 3건)
- [2026-12-17] 데스크톱 앱용 '대화 기록 남기기' 반영: `ChatNote.js`(noteChat), `ControlPanel.html`(popHtml 버튼, `act === "note"` 분기, `noteSave` 함수). 배포·시험 전. 되돌리려면 ControlPanel.html의 이 3곳만 삭제
- [2026-12-17] 2단계 로그인(Login.js, Code.js, ControlPanel.html) 작성·배포·시험 통과
- [2026-12-17] 관제 프로그램 구성 확인 및 상태 파일 정리

## 다음 할 일
- [ ] [높음] '대화 기록 남기기' `clasp push` → 기존 배포 새 버전 → 시험 (push 전에 웹앱 액세스를 이미 넓혔다면 appsscript.json의 `access`를 `ANYONE_ANONYMOUS`로 맞출 것)
- [ ] [높음] 3단계: 웹앱 액세스 확대 후 직원에게 링크·개인 코드 전달. 상세는 `wsg_ai_auto/status_ai_auto.md`
- [ ] [높음] 클로드·제미나이 등 AI 사용현황 수집 및 집계 기준 확인
- [ ] [보통] 사용자별·모델별 사용량 표시 및 관리 화면/로직 점검
- [x] 관제 화면 갱신을 화면이 보일 때만 하도록 변경 (2-b에 포함)

## 주의사항
- 사용량 집계 기준과 계정/플랜별 구분이 혼동되지 않도록 명확히 유지한다.
- 웹앱 액세스는 서버 함수의 코드 검사가 끝나기 전에는 '나만'에서 넓히지 않는다. 배포는 새 배포가 아니라 기존 배포의 새 버전으로 올린다(주소가 바뀌면 연결이 끊긴다).
