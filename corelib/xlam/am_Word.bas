Attribute VB_Name = "am_Word"
Option Explicit
' 버전 : 2026-12-07 16:15 · 신규 - Word 문서 제어·예약어 치환(사본 미생성)·복사·PDF 변환

' ┌─────────────────────────────────────────────────────────┐
' │  am_Word                                                │
' │  역할 : Microsoft Word 백그라운드 제어 (Late Binding)   │
' └─────────────────────────────────────────────────────────┘
' ※ Late Binding 방식 - VBE 참조 추가 없이 동작 (Word 설치 필요)
'
' ■ 단체 발송 표준 사용 순서 (원본 파일 1개만 유지, 디스크 사본 파일 0개)
'   1. WordOpen "C:\...\양식.docx"         ' 백그라운드 실행 + 원본 읽기 전용 열기 + 메모리 작업창 준비
'   2. WordCopyReplaced Array("{이름}", "홍길동", "{부서}", "관리부")   ' 메모리에서 치환 후 클립보드 복사
'   3. (am_Automation) PasteClipboardByUIA "쪽지보내기", "#rtbCONTENT"  ' 본문에 서식 그대로 붙여넣기
'   4. 2~3번 반복 후 마지막에 WordClose    ' 저장 안 하고 닫기 (원본 무손상, 사본 없음)

Private Const WD_ALERTS_NONE          As Long = 0
Private Const WD_REPLACE_ALL          As Long = 2
Private Const WD_FIND_CONTINUE        As Long = 1
Private Const WD_EXPORT_FORMAT_PDF    As Long = 17
Private Const WD_DO_NOT_SAVE_CHANGES  As Long = 0

Private m_objWord    As Object
Private m_objSrcDoc  As Object
Private m_objWorkDoc As Object
Private m_strSrcPath As String

' ══════════════════════════════════════════════════════════
'  양식 세션 제어 (사본 파일 없는 메모리 치환·복사용)
' ══════════════════════════════════════════════════════════

' 목적   : Word 를 백그라운드로 실행하고, 원본 양식을 읽기 전용으로 연 뒤 메모리 작업 문서를 준비
' 인수   : strDocPath - 원본 Word 파일 전체 경로 (.docx / .doc)
'          blnVisible - Word 창 표시 여부 (기본 False = 백그라운드 실행)
' 반환   : Boolean - 준비 성공 여부
' 예시   : WordOpen "D:\양식\안내문.docx"
Public Function WordOpen(ByVal strDocPath As String, _
                         Optional ByVal blnVisible As Boolean = False) As Boolean
    Const PROC As String = "am_Word.WordOpen: "

    On Error GoTo ErrHandler

    If Len(Trim(strDocPath)) = 0 Then
        Debug.Print PROC & "문서 경로가 비어 있음"
        Exit Function
    End If
    If Len(Dir(strDocPath)) = 0 Then
        Debug.Print PROC & "문서 파일을 찾을 수 없음 - " & strDocPath
        Exit Function
    End If

    ' 이미 같은 문서가 열려 있으면 재사용
    If Not m_objWord Is Nothing And Not m_objSrcDoc Is Nothing And Not m_objWorkDoc Is Nothing Then
        If StrComp(m_strSrcPath, strDocPath, vbTextCompare) = 0 Then
            WordOpen = True
            Exit Function
        End If
    End If

    prv_CloseDocs

    If m_objWord Is Nothing Then
        Set m_objWord = CreateObject("Word.Application")
        m_objWord.DisplayAlerts = WD_ALERTS_NONE
    End If
    m_objWord.Visible = blnVisible

    Set m_objSrcDoc = m_objWord.Documents.Open( _
        FileName:=strDocPath, _
        ReadOnly:=True, _
        AddToRecentFiles:=False, _
        Visible:=blnVisible)

    ' 디스크에 저장하지 않는 메모리 전용 빈 문서 생성
    Set m_objWorkDoc = m_objWord.Documents.Add(Visible:=blnVisible)
    m_strSrcPath = strDocPath

    WordOpen = True
    Exit Function

ErrHandler:
    Debug.Print PROC & "오류 " & Err.Number & ": " & Err.Description
    prv_CloseDocs
    WordOpen = False
End Function

' 목적   : 원본 양식의 서식·내용을 메모리 작업 문서로 복제한 뒤 예약어를 치환하고 클립보드에 복사
'          (원본 파일은 건드리지 않으며, 디스크에 사본 파일도 만들지 않음)
' 인수   : vntReplacements - 치환 목록
'                            ① 1차원 짝수 배열: Array("{이름}", "홍길동", "{부서}", "총무부")
'                            ② 2차원 배열 (N행 × 2열)
'                            ③ Scripting.Dictionary (Key=예약어, Item=바꿀 값)
'          strDocPath      - 양식 파일 경로 (WordOpen 을 미리 호출했으면 생략 가능)
' 반환   : Boolean - 치환 및 클립보드 복사 성공 여부
' 예시   : WordCopyReplaced Array("{이름}", "홍길동"), "D:\양식\안내문.docx"
Public Function WordCopyReplaced(ByVal vntReplacements As Variant, _
                                 Optional ByVal strDocPath As String = "") As Boolean
    Const PROC As String = "am_Word.WordCopyReplaced: "

    On Error GoTo ErrHandler

    Dim dicMap As Object
    Dim vntKey As Variant

    If Len(strDocPath) > 0 Then
        If Not WordOpen(strDocPath) Then Exit Function
    ElseIf m_objWord Is Nothing Or m_objSrcDoc Is Nothing Or m_objWorkDoc Is Nothing Then
        Debug.Print PROC & "열린 양식 문서가 없습니다. WordOpen 또는 strDocPath 를 지정하세요."
        Exit Function
    End If

    Set dicMap = prv_ToDictionary(vntReplacements)
    If dicMap Is Nothing Then
        Debug.Print PROC & "치환 목록 형식이 올바르지 않습니다."
        Exit Function
    End If

    ' 1. 원본 서식째 메모리 작업 문서로 복제 (디스크 저장 없음)
    m_objWorkDoc.Content.FormattedText = m_objSrcDoc.Content.FormattedText

    ' 2. 예약어 일괄 치환 (예약어에 지정된 서식 자동 유지)
    For Each vntKey In dicMap.Keys
        If Len(CStr(vntKey)) > 0 Then
            prv_ReplaceInRange m_objWorkDoc.Content, CStr(vntKey), CStr(dicMap(vntKey))
        End If
    Next vntKey

    ' 3. 마지막 빈 줄(문단 기호)을 제외하고 클립보드에 복사
    If m_objWorkDoc.Content.End > 1 Then
        m_objWorkDoc.Range(0, m_objWorkDoc.Content.End - 1).Copy
    Else
        m_objWorkDoc.Content.Copy
    End If

    WordCopyReplaced = True
    Exit Function

ErrHandler:
    Debug.Print PROC & "오류 " & Err.Number & ": " & Err.Description
    WordCopyReplaced = False
End Function

' 목적   : 열어 둔 Word 양식·작업 문서 및 백그라운드 Word 프로세스를 저장 없이 정리 종료
Public Sub WordClose()
    On Error Resume Next
    prv_CloseDocs
    If Not m_objWord Is Nothing Then
        m_objWord.Quit WD_DO_NOT_SAVE_CHANGES
        Set m_objWord = Nothing
    End If
End Sub

' ══════════════════════════════════════════════════════════
'  범용 문서 유틸리티
' ══════════════════════════════════════════════════════════

' 목적   : Word 문서의 예약어를 치환하여 저장 (새 경로 지정 시 다른 이름으로 저장)
' 인수   : strDocPath      - 원본 Word 파일 경로
'          vntReplacements - 치환 목록 (짝수 배열 / 2차원 배열 / Dictionary)
'          strSaveAsPath   - 저장 경로 (생략 시 원본 파일에 덮어쓰기 저장)
' 반환   : Boolean
Public Function WordReplaceText(ByVal strDocPath As String, _
                                ByVal vntReplacements As Variant, _
                                Optional ByVal strSaveAsPath As String = "") As Boolean
    Const PROC As String = "am_Word.WordReplaceText: "

    On Error GoTo ErrHandler

    Dim objApp   As Object
    Dim objDoc   As Object
    Dim dicMap   As Object
    Dim vntKey   As Variant
    Dim blnOwn   As Boolean

    If Len(Dir(strDocPath)) = 0 Then
        Debug.Print PROC & "파일을 찾지 못함 - " & strDocPath
        Exit Function
    End If

    Set dicMap = prv_ToDictionary(vntReplacements)
    If dicMap Is Nothing Then Exit Function

    Set objApp = CreateObject("Word.Application")
    blnOwn = True
    objApp.Visible = False
    objApp.DisplayAlerts = WD_ALERTS_NONE

    Set objDoc = objApp.Documents.Open(FileName:=strDocPath, ReadOnly:=False, AddToRecentFiles:=False, Visible:=False)

    For Each vntKey In dicMap.Keys
        If Len(CStr(vntKey)) > 0 Then
            prv_ReplaceInRange objDoc.Content, CStr(vntKey), CStr(dicMap(vntKey))
        End If
    Next vntKey

    If Len(Trim(strSaveAsPath)) > 0 Then
        objDoc.SaveAs2 FileName:=strSaveAsPath
    Else
        objDoc.Save
    End If

    WordReplaceText = True

CleanUp:
    On Error Resume Next
    If Not objDoc Is Nothing Then objDoc.Close WD_DO_NOT_SAVE_CHANGES
    Set objDoc = Nothing
    If blnOwn And Not objApp Is Nothing Then objApp.Quit WD_DO_NOT_SAVE_CHANGES
    Set objApp = Nothing
    Exit Function

ErrHandler:
    Debug.Print PROC & "오류 " & Err.Number & ": " & Err.Description
    WordReplaceText = False
    Resume CleanUp
End Function

' 목적   : Word 문서를 PDF 로 내보내기
' 인수   : strDocPath - 원본 Word 파일 경로
'          strPdfPath - 출력 PDF 경로 (생략 시 원본과 같은 폴더에 .pdf 로 저장)
' 반환   : String - 생성된 PDF 경로 (실패 시 "")
Public Function WordExportPDF(ByVal strDocPath As String, _
                              Optional ByVal strPdfPath As String = "") As String
    Const PROC As String = "am_Word.WordExportPDF: "

    On Error GoTo ErrHandler

    Dim objApp  As Object
    Dim objDoc  As Object
    Dim lngDot  As Long
    Dim blnOwn  As Boolean

    If Len(Dir(strDocPath)) = 0 Then
        Debug.Print PROC & "파일을 찾지 못함 - " & strDocPath
        Exit Function
    End If

    If Len(Trim(strPdfPath)) = 0 Then
        lngDot = InStrRev(strDocPath, ".")
        If lngDot > 0 Then
            strPdfPath = Left(strDocPath, lngDot - 1) & ".pdf"
        Else
            strPdfPath = strDocPath & ".pdf"
        End If
    End If

    Set objApp = CreateObject("Word.Application")
    blnOwn = True
    objApp.Visible = False
    objApp.DisplayAlerts = WD_ALERTS_NONE

    Set objDoc = objApp.Documents.Open(FileName:=strDocPath, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    objDoc.ExportAsFixedFormat OutputFileName:=strPdfPath, ExportFormat:=WD_EXPORT_FORMAT_PDF

    WordExportPDF = strPdfPath

CleanUp:
    On Error Resume Next
    If Not objDoc Is Nothing Then objDoc.Close WD_DO_NOT_SAVE_CHANGES
    Set objDoc = Nothing
    If blnOwn And Not objApp Is Nothing Then objApp.Quit WD_DO_NOT_SAVE_CHANGES
    Set objApp = Nothing
    Exit Function

ErrHandler:
    Debug.Print PROC & "오류 " & Err.Number & ": " & Err.Description
    WordExportPDF = ""
    Resume CleanUp
End Function

' ══════════════════════════════════════════════════════════
'  내부 헬퍼
' ══════════════════════════════════════════════════════════

Private Sub prv_CloseDocs()
    On Error Resume Next
    If Not m_objWorkDoc Is Nothing Then m_objWorkDoc.Close WD_DO_NOT_SAVE_CHANGES
    If Not m_objSrcDoc Is Nothing Then m_objSrcDoc.Close WD_DO_NOT_SAVE_CHANGES
    Set m_objWorkDoc = Nothing
    Set m_objSrcDoc = Nothing
    m_strSrcPath = ""
End Sub

' 목적   : Word 범위 내 문자열 치환 (255자 초과 긴 문장도 오류 없이 치환, 예약어 서식 유지)
Private Sub prv_ReplaceInRange(ByVal objRange As Object, _
                               ByVal strFind As String, _
                               ByVal strReplace As String)
    Dim objFind As Object
    Dim strSafe As String

    ' Word 찾기/바꾸기에서 줄바꿈은 ^p 로 통일
    strSafe = Replace(Replace(strReplace, vbCrLf, vbCr), vbLf, vbCr)

    If Len(strSafe) <= 255 Then
        Set objFind = objRange.Find
        objFind.ClearFormatting
        objFind.Replacement.ClearFormatting
        objFind.Execute FindText:=strFind, _
                        MatchCase:=False, _
                        MatchWholeWord:=False, _
                        MatchWildcards:=False, _
                        Forward:=True, _
                        Wrap:=WD_FIND_CONTINUE, _
                        Format:=False, _
                        ReplaceWith:=strSafe, _
                        Replace:=WD_REPLACE_ALL
    Else
        ' 255자 초과 시 찾은 범위에 직접 대입 (Word 오류 5854 회피)
        Dim objWork As Object
        Set objWork = objRange.Duplicate
        With objWork.Find
            .ClearFormatting
            .Text = strFind
            .MatchCase = False
            .MatchWholeWord = False
            .MatchWildcards = False
            .Forward = True
            .Wrap = WD_FIND_CONTINUE
            Do While .Execute
                objWork.Text = strSafe
                objWork.Collapse 0    ' wdCollapseEnd
            Loop
        End With
    End If
End Sub

' 목적   : 다양한 입력 형태(Dictionary / 1D 짝수 배열 / 2D 배열)를 Dictionary 로 통일
Private Function prv_ToDictionary(ByVal vntReplacements As Variant) As Object
    Dim dicMap As Object
    Dim i      As Long
    Dim lngDims As Long

    Set dicMap = CreateObject("Scripting.Dictionary")

    If IsObject(vntReplacements) Then
        If TypeName(vntReplacements) = "Dictionary" Then
            Set prv_ToDictionary = vntReplacements
            Exit Function
        End If
        Exit Function
    End If

    If Not IsArray(vntReplacements) Then Exit Function

    On Error Resume Next
    lngDims = 0
    lngDims = 1
    Dim lngTmp As Long
    lngTmp = UBound(vntReplacements, 2)
    If Err.Number = 0 Then lngDims = 2
    Err.Clear
    On Error GoTo 0

    If lngDims = 2 Then
        Dim lngColBase As Long
        lngColBase = LBound(vntReplacements, 2)
        For i = LBound(vntReplacements, 1) To UBound(vntReplacements, 1)
            dicMap(CStr(vntReplacements(i, lngColBase))) = CStr(vntReplacements(i, lngColBase + 1))
        Next i
    Else
        For i = LBound(vntReplacements) To UBound(vntReplacements) - 1 Step 2
            dicMap(CStr(vntReplacements(i))) = CStr(vntReplacements(i + 1))
        Next i
    End If

    Set prv_ToDictionary = dicMap
End Function
