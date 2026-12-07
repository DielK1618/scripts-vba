# TROUBLESHOOTING.antigravity.md — scripts-vba (Antigravity)

> 대표 문서 `TROUBLESHOOTING.md`(2026-10-16까지 보관)와 함께 읽는다. 규칙: `Git/WORKSPACE_RULES.md` 4절.

## TS-V-20261119-1354 · 직접 실행 창에서 ?DumpWindows 실행 시 "결과를 기록할 통합문서가 지정되지 않았습니다" 경고
작성: 2026-11-19 17:06 KST · antigravity

**증상**: VBE 직접 실행 창(`Ctrl+G`)에서 `?DumpWindows`를 실행하면 결과 시트가 생성되지 않고 `"결과를 기록할 통합문서가 지정되지 않았습니다."` 경고 창이 뜸.
**원인**: VBE 프로젝트 탐색기에서 `corelib.xlam` 쪽 모듈(`am_Inspect` 등)이 선택(활성화)된 상태로 `?DumpWindows`를 실행하면, `ThisWorkbook`을 자동 입력하는 CWB의 `ref_Inspect.DumpWindows` 래퍼 대신 `corelib.xlam` 본체의 `am_Inspect.DumpWindows(strKeyword:="", wb:=Nothing)`가 직접 호출되어 `wb` 인수가 `Nothing`으로 전달됨.
**해결**: `?ref_Inspect.DumpWindows`처럼 CWB 래퍼 모듈명을 명시해 호출하거나, `?Application.Run("corelib.xlam!am_Inspect.DumpWindows", "", ActiveWorkbook)`으로 대상 통합문서를 직접 전달해 실행함.
**재발 방지 / 다른 PC 적용**: 다른 PC에서도 CWB에 `ref_Inspect.bas`를 가져온 뒤 직접 실행 창에서는 항상 `?ref_Inspect.DumpWindows`, `?ref_Inspect.DumpElementTree("창이름")`, `?ref_Inspect.DumpElementAtCursor(5)`처럼 `ref_Inspect.` 접두사를 붙여 실행한다.
**적용 프로젝트**: `scripts-vba / corelib` (`am_Inspect`, `ref_Inspect`)

## TS-V-20261119-1655 · ClickContextMenuByUIA 실행 시 약 10초 지연 후 우클릭 메뉴 동작
작성: 2026-11-19 17:06 KST · antigravity

**증상**: `WMC Messenger`와 `친구찾기` 창이 함께 열려 있는 상태에서 `ClickContextMenuByUIA`를 실행하면 우클릭 메뉴가 실행되기까지 약 10초 가까이 지연됨.
**원인**:
1. 1차 `WM_CONTEXTMENU` 대기 루프(`prv_UIA_WaitMenuItem`, 1500ms)가 트리 순회 시간을 빼고 `Sleep 100` 횟수(16회)만 합산하여 실제 경과 시간이 훨씬 길어짐.
2. 매 반복마다 같은 프로세스(`WMC_Msg.exe`)의 모든 최상위 창(`WMC Messenger` 본창 + `친구찾기` 창의 수백 개 표·트리 셀)을 전수 순회하여 마우스 우클릭 대체 단계로 넘어가기 전까지 7~8초가 소모됨.
**해결**: `am_Automation.bas`(버전 `2026-11-19 16:55`)에서 ① `prv_UIA_CanContainMenu`로 팝업 메뉴를 포함할 수 없는 데이터·트리·표·입력칸(`Tree`, `TreeItem`, `DataGrid`, `DataItem`, `List`, `Edit` 등) 하위 탐색 생략 및 `FindNewMenu`에서 `MenuItem`일 때만 이름 조회, ② `Timer` 기준 실제 경과 시각 측정(`Sleep 50`), ③ 1차 메시지 대기 시간을 `300`ms로 단축, ④ `prv_UIA_Search`에서 `ControlType` 우선 비교로 개선.
**재발 방지 / 다른 PC 적용**: 다른 PC의 `corelib.xlam` VBE에서 `am_Automation` 모듈을 버전 `2026-11-19 16:55` 이상으로 교체한 뒤 `디버그 > VBAProject 컴파일` 및 저장.
**적용 프로젝트**: `scripts-vba / corelib` (`am_Automation`)

## TS-V-20261119-1703 · VS Code 편집기에서 모듈 복사 후 VBE 붙여넣기 시 변수 중복 선언 컴파일 오류
작성: 2026-11-19 17:06 KST · antigravity

**증상**: AI가 수정한 `.bas` 파일을 VS Code 편집기에서 전체 선택(`Ctrl+A`)해 엑셀 VBE에 붙여 넣으면 `Dim objWin As IUIAutomationElement` 등 같은 변수 선언이 두 번씩 들어가 `"컴파일 오류입니다: 현재 범위에서 선언이 중복되었습니다"` 오류 발생.
**원인**: VS Code의 AI 변경 미리보기(Diff) 화면에서 `Accept`(수락)를 누르기 전에 복사하면 화면에 함께 표시된 삭제 줄(빨간색)과 추가 줄(초록색)이 모두 클립보드에 복사됨.
**해결**: VS Code에서 `Accept`(변경 수락)를 먼저 눌러 빨간색 삭제 줄을 없앤 뒤 2번째 줄(`Option Explicit`)부터 복사하거나, VBE에서 `파일 > 파일 가져오기`로 디스크 `.bas` 파일을 직접 임포트.
**재발 방지 / 다른 PC 적용**: 다른 PC에서 VS Code 확장으로 작업할 때도 VBE로 코드를 복사하기 전 반드시 `Accept`(변경 수락) 여부를 확인한다.
**적용 프로젝트**: `scripts-vba / corelib` (전 모듈 공통)

## TS-V-20261207-1554 · SetValueByUIA로 RichEdit 본문 입력 시 값이 두 번 연달아 입력됨
작성: 2026-12-07 16:25 KST · antigravity

**증상**: `쪽지보내기` 본문(`RichEdit Control`, `WindowsForms10.RICHEDIT50W...`, `#rtbCONTENT`)에 `SetValueByUIA`를 실행하면 `"본문_입력값본문_입력값"`처럼 값이 두 번 연달아 들어감.
**원인**:
1. 1단계 `ValuePattern.SetValue`로 값이 정상 입력되었으나, `RichEdit`가 값을 다시 돌려줄 때 끝에 줄바꿈 또는 공백을 붙여 반환하므로 `objValue.CurrentValue = strValue` 엄격 비교가 `False`가 되어 실패로 오판함.
2. 이어서 3단계 `SendKeys` 대체 입력이 실행되는데, 기존 한 줄 삭제 키(`{HOME}+{END}{DEL}`)가 다중 줄 `RichEdit` 전체를 지우지 못해 1단계에서 들어간 글자 뒤에 한 번 더 입력됨.
**해결**: `am_Automation.bas`(버전 `2026-12-07 15:54` 이상)에서 ① `prv_NormalizeValueText`로 줄바꿈 통일 및 끝부분 줄바꿈·공백을 제거한 뒤 비교하도록 수정하고, ② 3단계 키보드 삭제를 `^a{DEL}`(전체 선택 후 삭제)로 변경함.
**재발 방지 / 다른 PC 적용**: 다른 PC의 `corelib.xlam` VBE에서 `am_Automation` 모듈을 버전 `2026-12-07 15:54` 이상(`2026-12-07 16:15` 포함)으로 교체 후 컴파일·저장.
**적용 프로젝트**: `scripts-vba / corelib` (`am_Automation`)
