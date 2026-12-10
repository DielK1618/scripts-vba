# HANDOFF.antigravity.md — corelib 인수인계 (Antigravity)

> 대표 문서 `HANDOFF.md`(2026-10-16까지 보관)와 함께 읽는다. 규칙: `WORKSPACE_RULES.md` 2절.

## 2026-11-18 17:28 KST · antigravity · am_Inspect 사용 프로시저·작성 예시 열 추가 · 완료

**현재 상태**
- ✅ `xlam/am_Inspect.bas` 수정 완료 — `UI_창목록`(9~10열), `UI_트리`·`UI_커서`(13~14열)에 `사용 프로시저` 및 `작성 예시` 열 출력 추가 (버전 `2026-11-18 17:28`)
- ✅ `INDEX.md` 모듈 버전 표 갱신, `LOG.antigravity.md` 기록 완료
- ⬜ 사용자 PC `corelib.xlam`에 수정된 `am_Inspect.bas` 코드 덮어붙이기·VBE 컴파일·실측 테스트 대기
- ⬜ 커밋 보류 (사용자 마무리 요청 시 본인이 변경한 파일만 경로 지정 커밋 예정; 기존 `AGENTS.md`, `PROJECT_RULES.md` 등의 타 작업자 변경 사항 보존)

**다음 할 일 (사용자 PC Excel VBE)**
1. ⬜ `corelib.xlam`의 `am_Inspect` 모듈 전체를 최신 코드(버전 `2026-11-18 17:28`)로 교체
2. ⬜ VBE에서 `디버그 > VBAProject 컴파일` 통과 확인
3. ⬜ CWB 직접 실행 창에서 `?DumpWindows`, `?DumpElementTree("WMC Messenger")`, `?DumpElementAtCursor(3)` 실행 후 맨 오른쪽 `사용 프로시저`·`작성 예시` 열 출력 확인

## 2026-11-18 17:45 KST · antigravity · 작업 마무리 (커밋·푸시 및 다음 할 일 정리) · 완료

**현재 상태**
- ✅ `PROJECT_RULES.md` 12절에 2026-11-18 사용자 확정 규칙 반영 완료 — 복사용 코드는 모듈별로 분리하고 코드블록 바로 위에 소속과 모듈명을 표기하며, 답변 마지막에 교체·추가할 모듈 리스트(소속·모듈명·작업 구분·버전) 표를 정리 (`LOG.antigravity.md` 기록 완료)
- ✅ 순수 이번 세션 신규·수정 파일 3개(`corelib/xlam/am_Inspect.bas`, `corelib/LOG.antigravity.md`, `corelib/HANDOFF.antigravity.md`)만 경로 지정 커밋 및 `origin/main` 푸시 예정
- ⏸️ 작업 시작 전부터 타 작업자의 규칙 전환 변경(`CLAUDE.md` → `PROJECT_RULES.md` 이름 변경·링크 수정)이 섞여 있던 파일들(`AGENTS.md`, `corelib/INDEX.md`, `corelib/PROJECT_RULES.md`, `corelib/AGENTS.md`, `corelib/CLAUDE.md`)은 미커밋 상태로 그대로 보존(93행·536행 이번 세션 변경 포함)

**다음 할 일 (사용자 PC Excel VBE)**
1. ⬜ `corelib.xlam`의 `am_Inspect` 모듈 전체를 최신 코드(버전 `2026-11-18 17:28`)로 교체 후 `디버그 > VBAProject 컴파일`
2. ⬜ CWB 직접 실행 창에서 `?DumpWindows`, `?DumpElementTree("WMC Messenger")`, `?DumpElementAtCursor(3)` 실행 및 `사용 프로시저`·`작성 예시` 열 검증
3. ⬜ (선택) `WMC Messenger` 상단 메뉴 `[친구찾기]` 클릭 후 뜨는 팝업 창을 `DumpWindows`·`DumpElementTree`로 추가 분석해 `tpl_Messenger` 후속 단계 자동화 작성
4. ⬜ 기존 규칙 문서 전환 미커밋 변경(`AGENTS.md`, `corelib/INDEX.md`, `corelib/PROJECT_RULES.md` 등)은 해당 작업자가 이어서 일괄 커밋 정리

## 2026-11-19 17:06 KST · antigravity · UIA 동적 좌표 클릭(ClickElementByUIA)·포커스 항목 탐색(:선택)·속도 최적화 및 마무리 · 완료

**현재 상태**
- ✅ 사용자 PC 실측·동작 확인 완료:
  - `am_Inspect.bas` (`2026-11-18 17:28`): VBE 반영 후 `UI_트리`·`UI_커서` 14열(`사용 프로시저`, `작성 예시` 포함) 출력 정상 확인
  - `친구찾기`(`frmFriendSearch`) ID 검색 흐름: `#tbFindID` 입력(`SetValueByUIA`), `#btnSearchID` 클릭(`InvokeByUIA`), 그리드 `[이동]` 셀 클릭(`ClickElementByUIA("친구찾기", "@이동", "Edit", 1)`) 확인
  - `WMC Messenger` 포커스 대상 우클릭 메뉴: `ClickContextMenuByUIA("WMC Messenger", ":선택", "쪽지보내기", "TreeItem")` 실행 및 `컨텍스트 > 쪽지보내기` (`MenuItem`, `Invoke`) 정상 동작 확인
  - `am_Automation.bas` (`2026-11-19 16:55`): A안 범용 속도 최적화(비메뉴 하위 트리 생략, `Timer` 기준 경과 시간 측정, 1차 대기 300ms, `ControlType` 우선 비교) 반영 후 사용자 PC에서 체감 속도 개선 확인 완료
- ✅ 트러블슈팅 기록(`../TROUBLESHOOTING.antigravity.md`), 작업 로그(`LOG.antigravity.md`), 순수 이번 세션 변경 5개 파일 커밋·푸시 예정(기존 타 작업자 미커밋 변경 보존)
- ℹ️ 참고: `corelib/INDEX.md`의 `am_Automation`·`ref_Automation` 버전 표와 `corelib/PROJECT_RULES.md` 12절(파일 저장 코드 인라인 출력 생략 및 링크 표 제공 원칙)은 파일 상 이미 갱신되어 있으나, 기존 타 작업자의 규칙 전환 변경과 섞여 있어 작업 트리에 그대로 보존함

**다음 할 일**
1. ⬜ (필요 시) `[쪽지보내기]` 클릭 후 열리는 **쪽지 작성 창**의 제목/내용 입력칸·보내기 버튼을 `DumpWindows`·`DumpElementTree`로 분석해 자동화 연결
2. ⬜ (필요 시) 오늘 검증된 ID 검색 → `[이동]` → `:선택` → `쪽지보내기` 흐름(`OpenNoteByUserId`)을 `cwb/tpl_Messenger.bas` 정식 프로시저로 편입 여부 협의 후 반영
3. ⬜ 기존 규칙 문서 전환 미커밋 변경(`AGENTS.md`, `corelib/INDEX.md`, `corelib/PROJECT_RULES.md`, `corelib/CLAUDE.md` 등) 및 `DEVELOPMENT/workspace` 공통 규칙 변경(`WORKSPACE_RULES.md`, `DEVELOPMENT/WORKSPACE_RULES.md`, `DEVELOPMENT/workspace/LOG.antigravity.md`) 정리·커밋

## 2026-12-07 16:25 KST · antigravity · WMC Messenger 쪽지 자동화 이어받기 (제목/본문 서식·am_Word) · 완료

**현재 상태 (다음 새 세션 시작점)**
- ✅ **실행 ~ 쪽지보내기 창 열기까지 흐름 확립**:
  1. `OpenAppWindow("WMC Messenger", "C:\Program Files (x86)\WMC\WMC MSG V4\WMC_Msg.exe", "TARGET", 60)`
  2. `If Not IsWindowOpen("친구찾기") Then InvokeByUIA("WMC Messenger", "친구찾기", "MenuItem")`
  3. `WaitElementByUIA("친구찾기", "#tbFindID", 5)` → `SetValueByUIA("친구찾기", "#tbFindID", "<아이디>")` → `InvokeByUIA("친구찾기", "#btnSearchID", "Button")`
  4. `WaitElementByUIA("친구찾기", "@이동", 5)` → `ClickElementByUIA("친구찾기", "@이동", "Edit", 1)`
  5. `WaitTime "00:00:01"` → `ClickContextMenuByUIA("WMC Messenger", ":선택", "쪽지보내기", "TreeItem")` → `쪽지보내기`(`frmGpMsgSend`) 창 열림
- ✅ **`쪽지보내기` 창(`frmGpMsgSend`) 파악된 요소**:
  - 제목 입력칸: `#txtTITLE_EmbeddableTextBox` (`WindowsForms10.EDIT...`, 안쪽 본체 — 권장) / `#txtTITLE` (바깥쪽 껍데기)
  - 본문 입력칸: `#rtbCONTENT` (`RichEdit Control`, `WindowsForms10.RICHEDIT50W...`, `Value`·`Text` 지원)
  - 보내기 버튼 등 나머지 컨트롤: **아직 미조회**
- ✅ **신규·수정 코드 작성 완료 (사용자 PC VBE 반영 및 실측 테스트 대기)**:
  - `xlam/am_Automation.bas` (`2026-12-07 16:15`): `SetValueByUIA` `RichEdit` 중복 입력 수정(`prv_NormalizeValueText` + `^a{DEL}`), `PasteClipboardByUIA`, `SetRichValueByUIA`(엑셀 셀 문자별 서식 RTF 변환 붙여넣기) 추가
  - `cwb/ref_Automation.bas` (`2026-12-07 16:15`): `PasteClipboardByUIA`, `SetRichValueByUIA` 래퍼 추가
  - `xlam/am_Word.bas` (`2026-12-07 16:15`, 신규): Late Binding Word 제어 — `WordOpen`(읽기 전용 원본 + 메모리 작업 문서), `WordCopyReplaced`(`FormattedText` 메모리 복제 후 예약어 치환·복사, 255자 초과 지원, 디스크 사본 0개), `WordClose`, `WordReplaceText`, `WordExportPDF`
  - `cwb/ref_Word.bas` (`2026-12-07 16:15`, 신규): `am_Word` 래퍼
- ✅ 순수 이번 세션 변경·신규 7개 파일 커밋·푸시 완료 (`corelib/INDEX.md`는 기존 타 작업자 미커밋 변경과 섞여 작업 트리에 보존)

**다음 할 일 (새 세션에서 이어서 진행)**
1. ⬜ **VBE 반영·컴파일·테스트**: `corelib.xlam`에 `am_Automation`(교체)·`am_Word`(신규 추가), CWB에 `ref_Automation`(교체)·`ref_Word`(신규 추가) 반영 후 컴파일·저장
2. ⬜ **서식 본문 입력 검증**: `SetRichValueByUIA("쪽지보내기", "#rtbCONTENT", Range("..."))` 및 `WordOpen` → `WordCopyReplaced` → `PasteClipboardByUIA("쪽지보내기", "#rtbCONTENT")` → `WordClose` 실측 확인
3. ⬜ **보내기 버튼 요소 조회**: `DumpElementTree("쪽지보내기")` 또는 `DumpElementAtCursor(5)`로 `쪽지보내기` 창의 전송(보내기) 버튼 `AutomationId`/이름 확인
4. ⬜ **단체 발송 프로시저 통합**: `cwb/tpl_Messenger.bas`에 `ID 검색 → [이동] → :선택 우클릭 → 쪽지보내기 → 제목·서식 본문 입력 → 보내기` 전체 루프 편입 및 검증

## 2026-12-08 16:05 KST · antigravity · 쪽지 자동화 이어받기 및 범용 조합 구조 정리 · 진행 중

**현재 상태 (재개 지점)**
- ✅ **설계 원칙 확정**: `corelib.xlam`(`am_Word`, `am_Automation`)과 `CWB`(`ref_Word`, `ref_Automation`)는 100% 범용으로 유지하고, Word 양식 치환 → UI 붙여넣기는 사용자가 만드는 업무 모듈에서 `ref_Word`·`ref_Automation`을 직접 조합해 사용하기로 확정 (`tpl_Messenger.bas` 임시 추가분은 원복)
- ✅ **사용자 VBE 반영 안내 완료**: 반영 대상 모듈 4개(`am_Automation`, `am_Word`, `ref_Automation`, `ref_Word`, 버전 `2026-12-07 16:15`) 전달
- ⬜ **사용자 실측 테스트 대기**: 사용자가 엑셀 파일에 4개 모듈을 반영·컴파일하고, Word 양식 치환 후 `[쪽지보내기]` 창 붙여넣기 테스트 예정

**결과물·참고 자료 인계**
- 별도 아티팩트·시안·미디어·외부 참고 자료: 해당 자료 없음

**다음 할 일 (새 세션에서 이어서 진행)**
1. ⬜ **서식 본문 입력 테스트 결과 확인**: `WordOpen` → `WordCopyReplaced` → `PasteClipboardByUIA("쪽지보내기", "#rtbCONTENT")` 실측 결과 확인 (줄바꿈·서식·예약어 치환 정상 여부)
2. ⬜ **보내기 버튼 요소 조회**: `DumpElementTree("쪽지보내기")` 또는 `DumpElementAtCursor(5)`로 `[쪽지보내기]` 창의 전송(보내기) 버튼 `AutomationId`/이름 확인
3. ⬜ **단체 발송 흐름 통합**: 사용자 업무 모듈(또는 협의된 위치)에서 `ID 검색 → [이동] → :선택 우클릭 → 쪽지보내기 → 제목·서식 본문 입력 → 보내기` 반복 구조 완성 및 검증


## 2026-12-09 11:15 KST · antigravity · prj_ 폴더 분리 및 prj_Messenger 전환 반영 · 진행 중

**현재 상태 (재개 지점)**
- ✅ **폴더·접두사 분리 완료**: `corelib/prj/` 폴더를 신설하고 기존 `cwb/tpl_Messenger.bas`를 `prj/prj_Messenger.bas`(버전 `2026-12-09 11:15`)로 이동·변경함. `PROJECT_RULES.md`와 `INDEX.md`에도 `prj_` 규칙 및 신규 모듈 소속 확인 원칙 반영 완료 (모듈 이동·기록 커밋·푸시 완료, `PROJECT_RULES.md`·`INDEX.md`는 기존 타 작업자 미커밋 변경과 섞여 작업 트리에 보존)
- ⬜ **사용자 VBE 반영 유의**: 기존 엑셀 파일에 `tpl_Messenger`로 들어가 있다면 VBE에서 기존 모듈을 제거한 뒤 `prj_Messenger.bas`로 교체 필요 (나머지 4개 모듈 `am_Automation`, `am_Word`, `ref_Automation`, `ref_Word`는 `2026-12-07 16:15` 버전 유지)
- ⬜ **사용자 실측 테스트 대기**: Word 양식 치환 → `[쪽지보내기]` 창 붙여넣기 테스트 및 보내기 버튼 요소 조회 대기

**결과물·참고 자료 인계**
- 별도 아티팩트·시안·미디어·외부 참고 자료: 해당 자료 없음

**다음 할 일 (새 세션에서 이어서 진행)**
1. ⬜ **서식 본문 입력 테스트 결과 확인**: `WordOpen` → `WordCopyReplaced` → `PasteClipboardByUIA("쪽지보내기", "#rtbCONTENT")` 실측 결과 확인
2. ⬜ **보내기 버튼 요소 조회**: `DumpElementTree("쪽지보내기")` 또는 `DumpElementAtCursor(5)`로 `[쪽지보내기]` 창의 전송(보내기) 버튼 `AutomationId`/이름 확인
3. ⬜ **단체 발송 흐름 통합**: 사용자 업무 모듈(또는 `prj_Messenger.bas`)에서 `ID 검색 → [이동] → :선택 우클릭 → 쪽지보내기 → 제목·서식 본문 입력 → 보내기` 반복 구조 완성 및 검증