# LOG.antigravity.md — corelib 작업 기록 (Antigravity)

> 대표 문서 `LOG.md`(2026-10-16까지 보관)와 함께 읽는다. 규칙: `WORKSPACE_RULES.md` 2절.

## 2026-11-18 17:28 KST · antigravity · am_Inspect 사용 프로시저·작성 예시 열 추가 · 완료

**배경**: `UI_창목록`·`UI_트리`·`UI_커서` 시트의 `지원 패턴` 열은 UI Automation 내부 패턴명(`SelectionItem`, `ExpandCollapse`, `Value`)만 표시되어 실제 `am_Automation` / `ref_Automation` 프로시저 이름(`SelectItemByUIA`, `ExpandItemByUIA`, `SetValueByUIA`)과 달라 검색·코드 작성 시 혼동이 발생함(사용자 지적 및 `1A, 2A` 선택으로 3종 시트 모두 반영 확정).

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Inspect.bas`
  - 버전 줄 갱신: `2026-11-18 17:28 · 사용 프로시저·작성 예시 열 추가` (CP949 호환 확인, `—` 미사용)
  - `ListWindows` / `prv_ListWindows`: 우측 끝에 `사용 프로시저`, `작성 예시` 2열 추가(`prv_WindowHint` 호출). 실행 경로가 있으면 `OpenAppWindow, IsWindowOpen` 및 `OpenAppWindow("창이름", "실행경로")`, 없으면 `IsWindowOpen, ForceActivateWindow` 및 `IsWindowOpen("창이름")` 출력
  - `GetElementTree` / `prv_GetElementTree` / `prv_Walk` / `prv_GetElementAtCursor` / `prv_ElementHeaders` / `prv_ElementRow`: 최상위 창 이름을 요소 행 생성 시 함께 전달하고, 우측 끝에 `사용 프로시저`, `작성 예시` 2열 추가(`prv_ElementHint` 호출)
  - `prv_ElementHint` / `prv_CleanTargetName` / `prv_Quote`:
    - `Edit`·`Value`(`TitleBar` 제외) → `SetValueByUIA`, `SelectionItem`+`ExpandCollapse` → `SelectItemByUIA, ExpandItemByUIA`(+ `TreeItem`/`ListItem`일 때 `ClickContextMenuByUIA`), `SelectionItem` → `SelectItemByUIA`, `Invoke` → `InvokeByUIA`, `ExpandCollapse` → `ExpandItemByUIA`, `Text` → `WaitElementByUIA` 매핑
    - 이름 앞뒤 공백 및 뒤쪽 가변 괄호 상태값(예: `"TARGET (50/175)"` → `"TARGET"`) 제거, 이름이 비어 있으면 `#AutomationId` 자동 적용
    - `prv_Quote`로 VBA 문자열 리터럴 큰따옴표 이스케이프 처리
  - `prv_WriteSheet`: 예시 코드가 잘리지 않도록 열 너비 상한을 `60` → `75`로 상향
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`
  - `모듈 버전` 표의 `am_Inspect` 행 버전을 `2026-11-18 17:28`로 갱신

**검증 상태**
- 정적 점검 완료: `am_Inspect.bas` 내 `—`(U+2014) 부재, `Option Explicit` 기준 모든 변수·시그니처 선언 일치 확인
- Excel VBE 컴파일 및 실측 실행(`DumpWindows`, `DumpElementTree`, `DumpElementAtCursor`)은 사용자 PC의 `corelib.xlam` 반영 후 검증 대기

## 2026-11-18 17:42 KST · antigravity · 복사용 코드 출력 시 모듈별 분리·상단 명칭·교체 대상 모듈 리스트 표기 규칙 확정 · 완료

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\PROJECT_RULES.md`
  - `12. 작업 진행 방식`에 규칙 확정·보완: 복사용 코드를 출력할 때 모듈별로 코드블록을 분리하고 각 코드블록 바로 위에 소속(`corelib.xlam` / `CWB`)과 정확한 모듈 명칭(예: `#### [corelib.xlam] am_Inspect`)을 함께 기록하며, 답변 마지막에는 교체·추가할 모듈 리스트(소속·모듈명·작업 구분·버전)를 표로 정리하도록 확정(2026-11-18 사용자 지정 — 루트 공통 규칙 5절의 본문 식별자 배제보다 우선 적용).

## 2026-11-18 17:45 KST · antigravity · 작업 마무리 (커밋·푸시 및 미커밋 변경 보존) · 완료

**커밋 포함 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Inspect.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\LOG.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\HANDOFF.antigravity.md`

**커밋 제외 및 보존 사유**
- `corelib/INDEX.md` (93행 `am_Inspect` 버전 갱신 포함) 및 `corelib/PROJECT_RULES.md` (536행 코드 출력 규칙 추가 포함)는 작업 시작 전부터 다른 작업자의 규칙 문서 전환 변경(`CLAUDE.md` → `PROJECT_RULES.md` 이름 변경 및 링크 수정)이 함께 섞여 있어, `DEVELOPMENT/WORKSPACE_RULES.md`에 따라 커밋하지 않고 작업 트리에 그대로 보존함.
- 기타 기존 미커밋 변경(`AGENTS.md`, `corelib/CLAUDE.md` 이름 변경 스테이징, `corelib/AGENTS.md`, `corelib/CLAUDE.md`)도 동일하게 보존함.
