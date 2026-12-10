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

## 2026-12-07 15:54 KST · antigravity · SetValueByUIA RichEdit 중복 입력 방지 · 완료

**배경**: `쪽지보내기` 창 본문(`RichEdit Control`, `WindowsForms10.RICHEDIT50W...`, `#rtbCONTENT`)에 `SetValueByUIA`로 값을 넣으면 1단계 `ValuePattern.SetValue`로 값이 들어간 뒤에도 `RichEdit`가 반환하는 끝 줄바꿈·공백 때문에 `CurrentValue = strValue` 검증이 `False`가 되어, 3단계 `SendKeys`가 한 번 더 실행되며(`{HOME}+{END}{DEL}`이 다중 줄을 지우지 못함) 값이 두 번 연달아 입력되는 문제 확인(사용자 `1A` 승인).

**변경 파일 및 상세 이유**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas` (버전 `2026-12-07 15:54`)
  - `prv_UIA_TrySetValue` / `prv_NormalizeValueText`: 검증 시 `vbCrLf`/`vbCr` 통일 및 끝부분 줄바꿈·공백을 제거한 뒤 비교하여 `RichEdit` 등에서 1단계 성공을 정상 판정
  - `SetValueByUIA`: 3단계 키보드 대체 입력 시 기존 한 줄 삭제(`{HOME}+{END}{DEL}`) 대신 전체 선택 후 삭제(`^a{DEL}`)로 보완
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`
  - `am_Automation` 버전 표를 `2026-12-07 15:54`로 갱신

## 2026-12-07 16:15 KST · antigravity · am_Word / ref_Word 신설 및 SetRichValueByUIA·PasteClipboardByUIA 추가 · 완료

**배경**: `쪽지보내기` 본문(`RichEdit Control`)에 엑셀 셀 서식 또는 Word 양식(예약어 치환) 서식을 그대로 붙여 넣기 위해, `am_Automation`에 클립보드 붙여넣기·셀 서식 RTF 변환을 추가하고 `am_Excel`과 같은 구조로 `am_Word`(+ `ref_Word`)를 신설함(사용자 `1C`, `1A` 승인).

**변경 및 추가 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas` (버전 `2026-12-07 16:15`)
  - Win32 클립보드 API(`OpenClipboard`, `SetClipboardData`, `RegisterClipboardFormatA`, `GlobalAlloc`/`Lock`/`CopyMemory` 등) 추가
  - `PasteClipboardByUIA`: 대상 요소 포커스 후 선택 삭제(`^a{DEL}`) 및 클립보드 붙여넣기(`^v`)
  - `SetRichValueByUIA`: 단일 셀의 문자별 서식(`Name`, `Size`, `Bold`, `Italic`, `Underline`, `Color`, 줄바꿈)을 RTF 문자열로 변환해 클립보드(`Rich Text Format` + `CF_UNICODETEXT`)에 올린 뒤 붙여넣기
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Automation.bas` (버전 `2026-12-07 16:15`)
  - `PasteClipboardByUIA`, `SetRichValueByUIA` 래퍼 추가
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Word.bas` (버전 `2026-12-07 16:15`, 신규)
  - Late Binding(`CreateObject("Word.Application")`) 기반 `WordOpen`(읽기 전용 원본 + 메모리 전용 작업 문서), `WordCopyReplaced`(`FormattedText` 메모리 복제 후 예약어 치환 및 클립보드 복사 — 255자 초과 긴 문장 지원, 사본 파일 미생성), `WordClose`, `WordReplaceText`, `WordExportPDF` 구현
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Word.bas` (버전 `2026-12-07 16:15`, 신규)
  - `am_Word` `Application.Run` 래퍼 모듈 신설
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`
  - `am_Word`, `ref_Word` 추가 및 `am_Automation`, `ref_Automation` 버전 표를 `2026-12-07 16:15`로 갱신

## 2026-12-07 16:25 KST · antigravity · 작업 마무리 (메신저 쪽지 본문 서식 입력·am_Word 신설·커밋·푸시) · 완료

**오늘 완료 요약**
- `친구찾기` 창 `[이동]` 버튼 클릭 방법(`ClickElementByUIA("친구찾기", "@이동", "Edit", 1)`) 재정리 및 `Test_WmcFindFriend`(실행 → 친구찾기 → ID 입력/검색 → `[이동]` → `:선택` 우클릭 → `[쪽지보내기]`) 전체 6단계 코드 정리
- `쪽지보내기` 창(`frmGpMsgSend`) 제목(`#txtTITLE_EmbeddableTextBox` / `#txtTITLE`)·본문(`#rtbCONTENT`, `RICHEDIT50W`) 구조 분석 및 `SetValueByUIA` `RichEdit` 중복 입력 버그 수정(`2026-12-07 15:54`)
- 서식 있는 본문 입력 구현(`2026-12-07 16:15`): `am_Automation`/`ref_Automation`에 `PasteClipboardByUIA`·`SetRichValueByUIA`(셀 문자별 서식 RTF 변환) 추가, `am_Word`/`ref_Word` 신설(원본 읽기 전용 + 메모리 작업 문서 예약어 치환·복사, 사본 파일 0개)
- `TROUBLESHOOTING.antigravity.md`에 `TS-V-20261207-1554` 추가, `HANDOFF.antigravity.md`에 메신저 자동화 이어받기 상태 및 다음 할 일 기록

**커밋 포함 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Automation.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\xlam\am_Word.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Automation.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\ref_Word.bas`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\LOG.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\HANDOFF.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\TROUBLESHOOTING.antigravity.md`

**커밋 제외 및 보존 사유**
- `AGENTS.md`, `corelib/INDEX.md`, `corelib/PROJECT_RULES.md`, `corelib/CLAUDE.md` → `corelib/PROJECT_RULES.md` 스테이징(`RM`), `corelib/AGENTS.md`, `corelib/CLAUDE.md`: 작업 시작 전부터 타 작업자의 규칙 전환 변경이 섞여 있어 커밋하지 않고 보존함.

## 2026-12-08 16:05 KST · antigravity · 쪽지 자동화 이어받기 · 범용 조합 안내 및 마무리 · 완료

**작업 내용**
- 이전 세션(`2026-12-07`) 쪽지보내기 자동화 작업 다이제스트 정리 및 재개 안내
- Word 양식 치환·쪽지 붙여넣기 요청에 따라 `cwb/tpl_Messenger.bas`에 `WmcPasteWordBody`·`WmcTestWordNote`를 추가했으나, `corelib.xlam`·`ref_*` 범용성 유지 및 사용자 모듈 직접 조합 원칙에 대한 사용자 결정(`1A`)으로 `git checkout` 원복 완료
- 사용자 업무 모듈에서 `ref_Word`(`WordOpen` → `WordCopyReplaced` → `WordClose`)와 `ref_Automation`(`SetValueByUIA`·`PasteClipboardByUIA`)을 직접 조합하는 패턴 안내
- VBE 반영 대상 모듈 4개(`am_Automation.bas`, `am_Word.bas`, `ref_Automation.bas`, `ref_Word.bas`, 모두 버전 `2026-12-07 16:15`) 목록 및 복붙·컴파일 절차 안내

**임시 자료 정리**
- 이번 세션에서 생성한 임시 자료 없음

**커밋 포함 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\LOG.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\HANDOFF.antigravity.md`

**커밋 제외 및 보존 사유**
- `AGENTS.md`, `corelib/INDEX.md`, `corelib/PROJECT_RULES.md`, `corelib/CLAUDE.md` → `corelib/PROJECT_RULES.md` 스테이징(`RM`), `corelib/AGENTS.md`, `corelib/CLAUDE.md`: 작업 시작 전부터 타 작업자의 규칙 전환 변경이 섞여 있어 보존함.


## 2026-12-09 11:15 KST · antigravity · prj_ 폴더 분리 및 prj_Messenger 모듈 전환 · 완료

**배경**: `cwb/` 아래 `tpl_` 모듈은 기본 템플릿 공통 골격용으로 유지하고, 메신저 제어처럼 필요한 특정 업무 파일에만 선택적으로 넣는 모듈은 별도 폴더(`prj/`)와 접두사(`prj_`)로 분리하기로 사용자 확정(`1A`).

**변경 및 이동 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\tpl_Messenger.bas` → `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\prj\prj_Messenger.bas` (`git mv` 이동 및 내부 `Attribute VB_Name`, 주석, `PROC` 상수 `prj_Messenger`로 변경, 버전 `2026-12-09 11:15`)
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\PROJECT_RULES.md`: 2절 폴더 구조, 3절 모듈 구성, 4절 네이밍 규칙에 `prj/` 폴더 및 `prj_` 접두사(2026-12-09 신설)와 **신규 모듈 소속 확인 원칙**(2026-12-09 사용자 확정) 반영
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\INDEX.md`: 폴더 구조 요약, `prj_` 모듈 섹션, 모듈 버전 표(`prj_Messenger`, `2026-12-09 11:15`) 갱신


## 2026-12-10 14:17 KST · antigravity · 작업 마무리 (prj_ 폴더 분리 커밋·푸시) · 완료

**작업 요약**
- `corelib/prj/` 폴더 신설 및 `cwb/tpl_Messenger.bas` → `prj/prj_Messenger.bas` 이동·모듈명/버전(`2026-12-09 11:15`) 변경
- `PROJECT_RULES.md`·`INDEX.md`에 `prj_` 접두사 규칙 및 **신규 모듈 소속 확인 원칙**(2026-12-09 사용자 확정) 반영
- `prj_Messenger.bas` 프로시저 변경 사항 없음 확인(모듈명·주석·`PROC` 상수만 변경)

**임시 자료 정리**
- 이번 세션에서 생성한 임시 자료 없음

**커밋 포함 파일**
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\cwb\tpl_Messenger.bas` (이동 삭제)
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\prj\prj_Messenger.bas` (이동 추가)
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\LOG.antigravity.md`
- `f:\My Drive\DIEL_WORKSPACE\DEVELOPMENT\Git\scripts-vba\corelib\HANDOFF.antigravity.md`

**커밋 제외 및 보존 사유**
- `AGENTS.md`, `corelib/INDEX.md`, `corelib/CLAUDE.md` → `corelib/PROJECT_RULES.md` 스테이징(`RM`), `corelib/AGENTS.md`, `corelib/CLAUDE.md`: 작업 시작 전부터 타 작업자의 규칙 전환 변경이 섞여 있어 `DEVELOPMENT/WORKSPACE_RULES.md` 원칙에 따라 커밋하지 않고 보존함.