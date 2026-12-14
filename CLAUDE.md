# CLAUDE.md — 팀 예산관리

구글 시트를 DB로 쓰고, Apps Script 웹앱이 읽기·쓰기를 맡고, GitHub Pages 정적 페이지가 화면을 맡는 팀 예산관리 도구.

## 작업 규칙

1. **작업을 시작하면 먼저 읽는다**: `prd.md` → `plan.md` → `status.md` 순서로 읽고 현재 단계를 확인한 뒤 시작한다.
2. **구현 전에 plan 확인받기**: 단계를 구현하기 전에 그 단계에서 할 일을 사용자에게 보여 주고 확인을 받는다. 확인 없이 코드를 쓰지 않는다.
3. **단계가 끝나면 status 갱신**: 단계를 마치면 `status.md`의 단계 표, 완료 내용, 다음 할 일, 결정 사항을 고친다.
4. **가상 데이터만 쓴다**: 실제 부서명·사람 이름·금액·개인정보를 넣지 않는다. 웹앱 주소를 아는 누구나 읽고 쓸 수 있기 때문이다.
5. **비밀값을 파일에 쓰지 않는다**: API 키, 토큰, 비밀번호, 스프레드시트 ID 같은 값을 코드·문서·커밋에 넣지 않는다.
   - 예외: `docs/config.js`의 웹앱 주소는 공개 페이지에 들어가야 동작하므로 **비밀값으로 취급하지 않는다**(=공개된 값이라고 전제한다). 그래서 4번 규칙이 필요하다.
6. **모르면 묻는다**: 요구가 모호하거나 문서에 없는 결정이 필요하면 추측하지 말고 사용자에게 묻는다.

## 파일 구조 (예정)

```
prd.md            요구사항
plan.md           단계별 계획 (사용자가 직접 할 일 포함)
status.md         진행 상황
apps-script/
  Code.gs         Apps Script 웹앱 (시트 읽기·쓰기, setupSheets)
docs/             GitHub Pages 공개 폴더
  index.html
  app.js
  config.js       웹앱 주소 (API_URL)
```

## 기술 약속

- 화면 → Apps Script 요청은 **`POST` + `Content-Type: text/plain`**, 본문은 JSON 문자열. (preflight 없는 단순 요청이라 CORS 차단을 피한다)
- 응답은 항상 JSON: `{ "ok": true, "data": ... }` 또는 `{ "ok": false, "error": "메시지" }`.
- 쓰기 작업(등록·수정·삭제)은 `LockService.getScriptLock()`으로 감싸고, 같은 잠금 안에서 변경이력을 남긴다.
- 삭제는 행을 지우지 않고 `상태`를 `삭제`로 바꾼다.
- 빌드 도구·프레임워크·외부 라이브러리 없이 순수 HTML/JS로 만든다.
- Apps Script 코드는 Claude가 `apps-script/Code.gs`에 쓰고, 사용자가 Apps Script 편집기에 붙여 넣는다. Claude는 배포를 직접 할 수 없다.
