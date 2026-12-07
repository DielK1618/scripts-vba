Attribute VB_Name = "ref_Word"
Option Explicit
' 버전 : 2026-12-07 16:15 · 신규 - am_Word 래퍼

' ┌─────────────────────────────────────────────────────────┐
' │  ref_Word                                                │
' │  역할 : am_Word Application.Run 래퍼                     │
' └─────────────────────────────────────────────────────────┘
' 참고 : Late Binding 방식이므로 CWB·xlam 모두 별도 Word 참조가 불필요함

Private Const REF As String = "corelib.xlam!am_Word."

' ── 양식 세션 제어 (사본 파일 없는 메모리 치환·복사용) ────────

' 목적   : Word 를 백그라운드로 실행하고 원본 양식을 읽기 전용으로 연 뒤 메모리 작업 문서를 준비
' 인수   : strDocPath - 원본 Word 파일 전체 경로 (.docx / .doc)
'          blnVisible - Word 창 표시 여부 (기본 False)
' 반환   : Boolean
' 예시   : WordOpen "D:\양식\안내문.docx"
Public Function WordOpen(ByVal strDocPath As String, _
                         Optional ByVal blnVisible As Boolean = False) As Boolean
    WordOpen = Application.Run(REF & "WordOpen", strDocPath, blnVisible)
End Function

' 목적   : 원본 양식을 메모리 작업 문서로 복제해 예약어를 치환한 뒤 클립보드에 복사 (사본 파일 미생성)
' 인수   : vntReplacements - Array("{이름}", "홍길동", ...) / 2D 배열 / Dictionary
'          strDocPath      - 양식 파일 경로 (WordOpen 을 먼저 호출했으면 생략 가능)
' 반환   : Boolean
' 예시   : WordCopyReplaced Array("{이름}", "홍길동", "{부서}", "관리부"), "D:\양식\안내문.docx"
Public Function WordCopyReplaced(ByVal vntReplacements As Variant, _
                                 Optional ByVal strDocPath As String = "") As Boolean
    WordCopyReplaced = Application.Run(REF & "WordCopyReplaced", vntReplacements, strDocPath)
End Function

' 목적   : 열어 둔 Word 양식·작업 문서 및 백그라운드 Word 프로세스를 저장 없이 종료
Public Sub WordClose()
    Application.Run REF & "WordClose"
End Sub

' ── 범용 문서 유틸리티 ───────────────────────────────────────

' 목적   : Word 문서의 예약어를 치환하여 저장
' 인수   : strDocPath      - 원본 Word 파일 경로
'          vntReplacements - 치환 목록 (짝수 배열 / 2차원 배열 / Dictionary)
'          strSaveAsPath   - 저장 경로 (생략 시 원본 덮어쓰기)
' 반환   : Boolean
Public Function WordReplaceText(ByVal strDocPath As String, _
                                ByVal vntReplacements As Variant, _
                                Optional ByVal strSaveAsPath As String = "") As Boolean
    WordReplaceText = Application.Run(REF & "WordReplaceText", strDocPath, vntReplacements, strSaveAsPath)
End Function

' 목적   : Word 문서를 PDF 로 내보내기
' 인수   : strDocPath - 원본 Word 파일 경로
'          strPdfPath - 출력 PDF 경로 (생략 시 같은 폴더에 .pdf 생성)
' 반환   : String - 생성된 PDF 경로 (실패 시 "")
Public Function WordExportPDF(ByVal strDocPath As String, _
                              Optional ByVal strPdfPath As String = "") As String
    WordExportPDF = Application.Run(REF & "WordExportPDF", strDocPath, strPdfPath)
End Function
