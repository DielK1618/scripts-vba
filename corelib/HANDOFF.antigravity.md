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
