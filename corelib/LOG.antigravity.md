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

## 2026-11-19 15:37 KST · antigravity · 파일 저장 코드 인라인 출력 생략 및 파일 링크 제공 규칙 반영 · 완료

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\PROJECT_RULES.md`
  - `12. 작업 진행 방식`의 코드 출력 규칙을 개정하여, 토큰 소모와 중복 작성을 줄이기 위해 VS Code 확장과 데스크톱 앱 모두에서 파일에 저장된 모듈 코드의 대화창 인라인 전체 출력을 생략하고, 답변 마지막의 교체·추가 모듈 리스트 표에 클릭 가능한 파일 링크를 제공하도록 확정함(2026-11-19 사용자 제안 및 논리 검증 후 반영).
  - 파일로 저장하지 않는 일회성 실행 구문이나 사용자가 명시적으로 코드블록 출력을 요청한 경우에만 기존 모듈 분리·명칭 표기 방식으로 인라인 출력하도록 예외를 둠.

## 2026-11-19 16:23 KST · antigravity · UIA 요소 동적 좌표 클릭 ClickElementByUIA 및 @값 탐색 추가 · 완료

**배경**: 그리드(표) 내 버튼형 셀(예: `친구찾기` 창 결과 행의 `바로가기` `Edit` 셀, `값="이동"`)처럼 `Invoke` 패턴을 지원하지 않아 `InvokeByUIA`로 클릭할 수 없고 창 이동에 따라 화면 좌표가 달라지는 요소를 제어하기 위해, UIA로 요소를 먼저 인식한 뒤 실시간 `BoundingRectangle` 중심 좌표를 계산해 마우스 좌클릭(또는 더블클릭)하고 커서를 원위치로 되돌리는 범용 프로시저를 추가함.

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas` (버전 `2026-11-19 16:23`)
  - `UIA_ValueValuePropertyId` (`30045`) 상수 추가
  - `ClickElementByUIA(strWindowName, strElement, [strType], [lngMatchIndex=1], [blnDoubleClick=False])` 신설: UIA로 대상 요소를 찾고 필요 시 스크롤 및 대상 창 활성화(`prv_ActivateHwnd`) 후 `prv_UIA_Center`로 현재 중심 좌표를 계산해 좌클릭/더블클릭 후 커서 원위치 복원
  - `prv_UIA_FindItem` / `prv_UIA_Search` 확장: `"@값"` 접두로 `Value` 속성 일치 탐색 지원 및 `lngMatchIndex`(N번째 일치 항목 선택) 인수 추가(기존 호출부는 Optional 기본값 `1`로 호환 유지)
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Automation.bas` (버전 `2026-11-19 16:23`)
  - `ClickElementByUIA` 래퍼 함수 추가
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`
  - `am_Automation` 설명 및 `am_Automation`·`ref_Automation` 버전 표를 `2026-11-19 16:23`으로 갱신

## 2026-11-19 16:38 KST · antigravity · UIA 현재 선택(포커스) 항목 탐색(:선택 / :selected) 추가 · 완료

**배경**: `친구찾기` 창에서 `[이동]` 클릭 후 `WMC Messenger` 창에 파랗게 선택(포커스)된 대상(`TreeItem`)의 이름을 미리 알지 못하거나 동명이인이 있는 경우에도 바로 우클릭 메뉴(`쪽지보내기` 등)를 실행할 수 있도록 현재 선택/포커스 항목 탐색 기능을 추가함.

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas` (버전 `2026-11-19 16:38`)
  - `prv_UIA_Search`에 `":선택"` / `":selected"` 지정자 추가 및 `prv_UIA_IsSelected` 헬퍼 신설(`SelectionItem.CurrentIsSelected` 또는 `CurrentHasKeyboardFocus` 확인)
  - `ClickContextMenuByUIA`에서 이미 선택된 항목(`CurrentIsSelected <> 0`)은 불필요하게 `Select`를 재호출하지 않도록 보완
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Automation.bas` (버전 `2026-11-19 16:38`)
  - `ClickContextMenuByUIA` 주석에 `":선택"` / `":selected"` 안내 반영
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`
  - `am_Automation`·`ref_Automation` 버전 표를 `2026-11-19 16:38`으로 갱신

## 2026-11-19 16:55 KST · antigravity · 우클릭 메뉴 및 UIA 요소 탐색 범용 속도 최적화 (A안) · 완료

**배경**: `ClickContextMenuByUIA` 실행 시 약 10초 가까이 걸리는 지연 원인을 분석한 결과, 1차 `WM_CONTEXTMENU` 대기(1500ms) 동안 루프가 `Sleep 100` 시간만 합산하고 UIA 트리 순회 시간을 계산하지 않은 점과, `친구찾기` 창 등 같은 프로세스 내 표·트리 컨트롤(`Tree`, `DataItem`, `Edit` 등)까지 매 반복마다 전수 탐색한 점이 병목이었음(사용자 A안 승인).

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas` (버전 `2026-11-19 16:55`)
  - `ClickContextMenuByUIA`: 1차 `WM_CONTEXTMENU` 대기 제한을 `1500`ms → `300`ms로 단축
  - `prv_UIA_WaitMenuItem`: `Timer` 기준으로 실제 경과 시간을 측정하여 트리 순회 시간까지 제한 시간에 포함하고, 대기 간격을 `50`ms로 조정
  - `prv_UIA_CollectMenuKeys` / `prv_UIA_FindNewMenu` / `prv_UIA_CanContainMenu`: `Tree`, `TreeItem`, `DataGrid`, `DataItem`, `List`, `ListItem`, `Edit`, `Text`, `ScrollBar`, `Header`, `HeaderItem`, `Table`, `TitleBar` 등 팝업 메뉴를 담지 않는 하위 트리는 탐색을 생략하고 `FindNewMenu`에서도 `MenuItem`일 때만 `CurrentName`을 읽도록 최적화(특정 앱·창 이름 의존 없는 100% 범용 구조)
  - `prv_UIA_Search`: `lngTypeId`가 지정된 경우 종류가 일치할 때만 `CurrentAutomationId` / `Value` / `CurrentName` / `prv_UIA_IsSelected` 속성을 읽도록 순서 개선
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`
  - `am_Automation` 버전 표를 `2026-11-19 16:55`로 갱신 (`ref_Automation.bas`는 시그니처 변경 없어 `2026-11-19 16:38` 유지)

## 2026-11-19 17:06 KST · antigravity · 작업 마무리 (트러블슈팅 기록·커밋·푸시) · 완료

**오늘 완료 요약**
- `am_Inspect` VBE 반영 안내 및 `친구찾기`(`frmFriendSearch`) 창 UIA 요소 구조 분석(`#tbFindID`, `#btnSearchID`, 그리드 `[이동]` 버튼 `Edit` 셀, `WMC Messenger` 우클릭 메뉴 `컨텍스트` > `쪽지보내기`)
- `am_Automation.bas` / `ref_Automation.bas` 기능 확장 및 속도 최적화(버전 `2026-11-19 16:55` / `2026-11-19 16:38`)
  - `ClickElementByUIA`: `Invoke` 미지원 요소(그리드 `[이동]` 셀 등)를 UIA로 인식해 실시간 중심 좌표 계산 후 좌클릭/더블클릭
  - `"@값"`(`Value` 속성 일치) 및 `":선택"` / `":selected"`(현재 선택/포커스 항목) 탐색 지원, `lngMatchIndex` 지원
  - 우클릭 메뉴(`ClickContextMenuByUIA`)·일반 요소 탐색 범용 속도 최적화(A안) — 사용자 PC 실측 체감 속도 개선 확인 완료
- 규칙 반영: `corelib/PROJECT_RULES.md` 및 상위 `WORKSPACE_RULES.md`·`DEVELOPMENT/WORKSPACE_RULES.md`에 "파일 저장 코드는 인라인 중복 출력 생략 + 파일 링크 제공, 파일 수정 전 사용자 의견 제시·확인" 기준 확립
- `TROUBLESHOOTING.antigravity.md` 신규 작성: 오늘 발생한 이슈 3건(`DumpWindows` wb 누락 경고, `ClickContextMenuByUIA` 10초 지연, VS Code Diff 복사 중복 선언 오류) 기록

**커밋 포함 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Automation.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\LOG.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\HANDOFF.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\TROUBLESHOOTING.antigravity.md`

**커밋 제외 및 보존 사유**
- `AGENTS.md`, `corelib/INDEX.md`, `corelib/PROJECT_RULES.md`, `corelib/CLAUDE.md` → `corelib/PROJECT_RULES.md` 스테이징(`RM`), `corelib/AGENTS.md`, `corelib/CLAUDE.md`: 작업 시작 전부터 타 작업자의 규칙 전환 변경이 섞여 있어 `DEVELOPMENT/WORKSPACE_RULES.md` 원칙에 따라 커밋하지 않고 보존함.
- 저장소 밖 공통 규칙 파일(`WORKSPACE_RULES.md`, `DEVELOPMENT/WORKSPACE_RULES.md`, `DEVELOPMENT/workspace/LOG.antigravity.md`)은 별도 영역(`DEVELOPMENT/workspace` 포함)으로 `scripts-vba` 커밋 대상에 포함하지 않음.
