# INDEX.md — corelib 기능→파일 매핑

일반적인 기능 탐색용 인덱스다. 모듈/기능명으로 파일 경로를 바로 찾을 때 참조한다.

> **이식(마이그레이션) 작업 시**에는 이 파일 대신 [`MIGRATE.md`](MIGRATE.md)를 참조한다 — 원본→am_ 이식 상태(⬜/✅) 체크리스트는 그쪽이 기준이다.
> 코딩 규칙은 [`PROJECT_RULES.md`](PROJECT_RULES.md), 진행 로그는 [`LOG.md`](LOG.md), 세션 시작 브리핑은 [`HANDOFF.md`](HANDOFF.md) 참조.

---

## 폴더 구조 요약

| 폴더 | 내용 | xlam 대상 여부 |
|---|---|---|
| `xlam/` | corelib.xlam 실제 모듈 소스 | 대상 (xlam 본체) |
| `cwb/` | cwb_01.xlsm(클라이언트 워크북) 기본 모듈 소스 | 아님 — xlam을 호출하는 소비자 |
| `prj/` | 특정 업무·프로젝트용 선택 모듈 소스 (2026-12-09 신설) | 아님 — 필요한 파일에만 선택 포함 |
| `refer/export/` | vba.xlsm 원본 소스(이식 전 참고용) | 아님 — 참고 자료 |

---

## xlam 대상 모듈 (`xlam/`)

corelib.xlam 본체를 구성하는 모듈이다. `am_` 접두사를 쓴다.

| 모듈 | 파일 경로 | 역할 |
|---|---|---|
| `ThisWorkbook` | `xlam/현재_통합_문서.cls` | xlam 열림/닫힘 이벤트 |
| `am_Core` | `xlam/am_Core.bas` | 전역 상수, Property, 초기화/정리 |
| `am_Path` | `xlam/am_Path.bas` | 경로 토큰 변환, 경로 정규화 |
| `am_File` | `xlam/am_File.bas` | 파일/폴더 생성·삭제·복사·검색, 다이얼로그 |
| `am_DB` | `xlam/am_DB.bas` | DB 연결, 쿼리 실행, 스키마 조회, Access/MySQL/MsSQL 처리 |
| `am_Range` | `xlam/am_Range.bas` | FindRange, FindCellsByColor, GetUsedRange |
| `am_Sheet` | `xlam/am_Sheet.bas` | 시트 백업, 표시/숨김, 정렬, SheetLock/SheetUnLock |
| `am_Table` | `xlam/am_Table.bas` | 테이블(ListObject) CRUD·필터·정렬·검색 |
| `am_Format` | `xlam/am_Format.bas` | 조건부 서식, 유효성 검사 |
| `am_Excel` | `xlam/am_Excel.bas` | 인쇄/내보내기, 차트, 도형 등 Excel 객체 모델 자동화 |
| `am_Word` | `xlam/am_Word.bas` | Word 백그라운드 제어, 양식 예약어 치환(사본 미생성)·복사, PDF 내보내기 |
| `am_Automation` | `xlam/am_Automation.bas` | 키보드/마우스 입력 시뮬레이션, 창 탐색·활성화·버튼 제어(Win32 API, Excel 비종속), UI Automation 항목 선택·펼치기·우클릭 메뉴 실행(`SelectItemByUIA`/`ExpandItemByUIA`/`ClickContextMenuByUIA`), 프로그램 실행·창 준비 대기(`OpenAppWindow`/`IsWindowOpen`/`WaitElementByUIA`), 입력칸 값 입력·버튼 실행(`SetValueByUIA`/`SetRichValueByUIA`/`PasteClipboardByUIA`/`InvokeByUIA`), 동적 좌표 클릭(`ClickElementByUIA`) |
| `am_Credential` | `xlam/am_Credential.bas` | 로그인 정보 입력 창(`PromptCredential`), 자격 증명 관리자(`SaveCredential`/`ReadCredential`/`HasCredential`/`DeleteCredential`) |
| `am_Inspect` | `xlam/am_Inspect.bas` | 외부 프로그램 UI 요소 인식 — 창 목록(`ListWindows`/`DumpWindows`), 요소 트리(`GetElementTree`/`DumpElementTree`), 커서 위치 요소(`GetElementAtCursor`/`DumpElementAtCursor`) |
| `am_Utils` | `xlam/am_Utils.bas` | 배열·검사·코드생성·날짜·외부앱·수식 등 범용 유틸리티 |
| `am_Error` | `xlam/am_Error.bas` | 공통 에러 핸들링, 로그 기록 |

---

## CWB 전용 모듈 (`cwb/`) — xlam 대상 아님

cwb_01.xlsm(클라이언트 워크북) 쪽 모듈이다. xlam을 소비하는 쪽이므로 xlam 본체에는 포함되지 않는다.

### ref_ 모듈 — am_ 1:1 래퍼 (기본 포함, xlam 업데이트 시 통째로 교체)

| 모듈 | 파일 경로 | 대응 xlam 모듈 |
|---|---|---|
| `ref_Core` | `cwb/ref_Core.bas` | `am_Core` |
| `ref_Path` | `cwb/ref_Path.bas` | `am_Path` |
| `ref_File` | `cwb/ref_File.bas` | `am_File` |
| `ref_DB` | `cwb/ref_DB.bas` | `am_DB` |
| `ref_Range` | `cwb/ref_Range.bas` | `am_Range` |
| `ref_Sheet` | `cwb/ref_Sheet.bas` | `am_Sheet` |
| `ref_Table` | `cwb/ref_Table.bas` | `am_Table` |
| `ref_Format` | `cwb/ref_Format.bas` | `am_Format` |
| `ref_Excel` | `cwb/ref_Excel.bas` | `am_Excel` |
| `ref_Word` | `cwb/ref_Word.bas` | `am_Word` |
| `ref_Automation` | `cwb/ref_Automation.bas` | `am_Automation` |
| `ref_Inspect` | `cwb/ref_Inspect.bas` | `am_Inspect` |
| `ref_Credential` | `cwb/ref_Credential.bas` | `am_Credential` |
| `ref_Utils` | `cwb/ref_Utils.bas` | `am_Utils` |
| `ref_Error` | `cwb/ref_Error.bas` | `am_Error` |

### tpl_ 모듈 — CWB 비즈니스 로직 (필요시 작성)

| 모듈 | 파일 경로 | 역할 |
|---|---|---|
| `ThisWorkbook` | `cwb/현재_통합_문서.cls` | xlam 로드, 이벤트 처리 |
| `tpl_Path` | `cwb/tpl_Path.bas` | 경로 관련 CWB 전용 유틸리티 |
| `tpl_Test` | `cwb/tpl_Test.bas` | 전 am_ 모듈 자동화 테스트 프로시저 모음 |

### prj_ 모듈 — 선택 포함 프로젝트 모듈 (필요한 파일에만 포함, 2026-12-09 신설)

| 모듈 | 파일 경로 | 역할 |
|---|---|---|
| `prj_Messenger` | `prj/prj_Messenger.bas` | WMC Messenger 실행·로그인·그룹 우클릭 메뉴 (`WmcOpen`/`WmcAddFriend`/`WmcRunGroupMenu`) |

---

## 모듈 버전 (2026-10-16 도입)

각 모듈 `Option Explicit` 바로 아래 `' 버전 : YYYY-MM-DD HH:mm · 변경 요약` 줄과 이 표가 같으면 최신이다.
VBE 에 붙여 넣은 모듈의 3번째 줄(ThisWorkbook 은 `Option Explicit` 다음 줄)을 이 표와 비교한다. 규칙은 [`PROJECT_RULES.md`](PROJECT_RULES.md) §5 "버전 줄".

| 모듈 | 파일 경로 | 버전 | 마지막 변경 |
|---|---|---|---|
| `am_Automation` | `xlam/am_Automation.bas` | 2026-12-07 16:15 | PasteClipboardByUIA·SetRichValueByUIA(셀 서식 RTF) 추가 |
| `am_Core` | `xlam/am_Core.bas` | 2026-06-16 16:54 |  |
| `am_Credential` | `xlam/am_Credential.bas` | 2026-10-16 16:32 | 신규 - 로그인 정보 입력 창·자격 증명 관리자 |
| `am_DB` | `xlam/am_DB.bas` | 2026-06-16 14:40 |  |
| `am_Error` | `xlam/am_Error.bas` | 2026-06-11 10:51 |  |
| `am_Excel` | `xlam/am_Excel.bas` | 2026-07-24 15:46 |  |
| `am_File` | `xlam/am_File.bas` | 2026-09-15 14:00 |  |
| `am_Format` | `xlam/am_Format.bas` | 2026-06-02 15:10 |  |
| `am_Inspect` | `xlam/am_Inspect.bas` | 2026-11-18 17:28 | 사용 프로시저·작성 예시 열 추가 |
| `am_Path` | `xlam/am_Path.bas` | 2026-09-15 14:00 |  |
| `am_Range` | `xlam/am_Range.bas` | 2026-06-16 14:10 |  |
| `am_Sheet` | `xlam/am_Sheet.bas` | 2026-06-16 16:54 |  |
| `am_Table` | `xlam/am_Table.bas` | 2026-06-16 14:40 |  |
| `am_Utils` | `xlam/am_Utils.bas` | 2026-06-05 17:40 |  |
| `am_Word` | `xlam/am_Word.bas` | 2026-12-07 16:15 | 신규 - Word 백그라운드 제어·예약어 치환(사본 미생성)·복사·PDF |
| `현재_통합_문서` | `xlam/현재_통합_문서.cls` | 2026-06-02 15:10 |  |
| `ref_Automation` | `cwb/ref_Automation.bas` | 2026-12-07 16:15 | PasteClipboardByUIA·SetRichValueByUIA 래퍼 추가 |
| `ref_Core` | `cwb/ref_Core.bas` | 2026-06-16 16:46 |  |
| `ref_Credential` | `cwb/ref_Credential.bas` | 2026-10-16 16:32 | 신규 - am_Credential 래퍼 |
| `ref_DB` | `cwb/ref_DB.bas` | 2026-06-16 14:40 |  |
| `ref_Error` | `cwb/ref_Error.bas` | 2026-06-16 14:10 |  |
| `ref_Excel` | `cwb/ref_Excel.bas` | 2026-07-24 15:46 |  |
| `ref_File` | `cwb/ref_File.bas` | 2026-09-15 14:00 |  |
| `ref_Format` | `cwb/ref_Format.bas` | 2026-06-16 14:10 |  |
| `ref_Inspect` | `cwb/ref_Inspect.bas` | 2026-10-16 16:32 | 신규 - am_Inspect 래퍼 |
| `ref_Path` | `cwb/ref_Path.bas` | 2026-09-15 14:00 |  |
| `ref_Range` | `cwb/ref_Range.bas` | 2026-06-16 14:10 |  |
| `ref_Sheet` | `cwb/ref_Sheet.bas` | 2026-06-16 16:46 |  |
| `ref_Table` | `cwb/ref_Table.bas` | 2026-06-16 14:40 |  |
| `ref_Utils` | `cwb/ref_Utils.bas` | 2026-06-16 14:10 |  |
| `ref_Word` | `cwb/ref_Word.bas` | 2026-12-07 16:15 | 신규 - am_Word 래퍼 |
| `prj_Messenger` | `prj/prj_Messenger.bas` | 2026-12-09 11:15 | prj_ 폴더 분리 및 모듈명 변경 (tpl_Messenger -> prj_Messenger) |
| `tpl_Path` | `cwb/tpl_Path.bas` | 2026-09-15 14:00 |  |
| `tpl_Test` | `cwb/tpl_Test.bas` | 2026-09-15 14:00 |  |
| `현재_통합_문서` | `cwb/현재_통합_문서.cls` | 2026-06-02 15:10 |  |

---

## frm_ 폼 모듈 — CWB 전용, xlam 대상 아님

`frm_` 접두사 모듈은 항상 특정 워크북(CWB)에 종속되는 사용자 정의 폼이며 xlam 이식 대상에서 원칙적으로 제외된다(`MIGRATE.md` "CWB 전용(이식 제외)" 참조). 현재는 `refer/export/`에 vba.xlsm 원본 소스로만 존재하고, `cwb/`에는 아직 임포트되지 않은 상태다.

| 폼 | 파일 경로 |
|---|---|
| `frm_AddList` | `refer/export/frm_AddList.frm` |
| `frm_AddReasonForAbsence` | `refer/export/frm_AddReasonForAbsence.frm` |
| `frm_DBinfo` | `refer/export/frm_DBinfo.frm` |
| `frm_GetPath` | `refer/export/frm_GetPath.frm` |
| `frm_IndividualCourseStatus` | `refer/export/frm_IndividualCourseStatus.frm` |
| `frm_Navigation` | `refer/export/frm_Navigation.frm` |
| `frm_RowsAddOrDelete` | `refer/export/frm_RowsAddOrDelete.frm` |
| `frm_Stop` | `refer/export/frm_Stop.frm` |
| `frm_TableArrayFilter` | `refer/export/frm_TableArrayFilter.frm` |
| `frm_TextBox` | `refer/export/frm_TextBox.frm` |
| `frm_UnProtect` | `refer/export/frm_UnProtect.frm` |

---

## 참고: refer/export/ 원본 소스 (이식 전, xlam 대상 아님)

vba.xlsm에서 내보낸 원본 모듈이다. 이식 여부·수정 사항은 [`refer/SOURCES.md`](refer/SOURCES.md)에 정리되어 있으며, 개별 함수 단위 이식 대상 여부는 이 파일이 아니라 `SOURCES.md`/`MIGRATE.md`를 기준으로 판단한다.

- `refer/export/*.cls` — DB_*, 시즌/챕터/학생명단 등 CWB 업무 클래스 (xlam 대상 아님)
- `refer/export/tpl_*.bas` — am_ 모듈로 이식되는 원본 템플릿 모듈 (일부만 이식, 세부는 `SOURCES.md`)
- `refer/export/prj_*.bas` — Selenium/Upload/Form 등 프로젝트 전용 모듈 (xlam 대상 아님)
- `refer/export/frm_*.frm/.frx` — 위 "frm_ 폼 모듈" 표 참조
- `refer/export/vba.xlsm` — 원본 워크북 (직접 열 필요 없음, `export/*.bas` Read로 대체)
