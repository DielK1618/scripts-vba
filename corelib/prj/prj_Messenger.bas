Attribute VB_Name = "prj_Messenger"
Option Explicit
' 버전 : 2026-12-29 16:50 · 결과를 B열에 기록, 결과가 있는 줄은 건너뛰어 이어서 실행

' ┌─────────────────────────────────────────────────────────┐
' │  prj_Messenger                                           │
' │  역할 : WMC Messenger 자동화 (실행 → 로그인 → 그룹 메뉴)  │
' └─────────────────────────────────────────────────────────┘
' ■ 필요 모듈
'   CWB  : ref_Automation, ref_Credential
'   prj  : prj_Messenger(이 모듈)
'   xlam : am_Automation, am_Credential + VBE 참조 "UIAutomationClient"
'
' ■ 사용법 (직접 실행 창)
'   ?WmcRun          ' 1번 단계부터 끝까지 차례로 실행
'   결과 True = 성공 / False = 실패 → 직접 실행 창에 "실패 - 단계 이름" 이 찍힘
'
' ■ 단계를 추가하는 방법
'   WmcRun 안의 "── 6. 여기에 다음 작업 추가 ──" 자리에 아래 두 줄 모양으로 적는다
'       strStep = "6. 단계 이름"                 ' 실패하면 이 이름이 출력됨
'       If Not 할일(...) Then GoTo Fail          ' 실패하면 바로 끝냄
'   단계가 늘면 7, 8 ... 로 이어 적고, 다 채우면 다시 정리를 맡긴다
'
' ■ 5번 친구추가 단계 준비
'   활성 시트의 WMC_ID_FIRST_CELL(기본 A1)부터 아래로 아이디를 적어 둔 뒤 ?WmcRun (빈 칸은 건너뜀)
'   없는 아이디는 건너뛰고 직접 실행 창에 "없는 아이디라 건너뜀 - 아이디 (칸)" 으로 출력
'   결과는 오른쪽 칸(B열)에 "추가" / "없음". 결과가 이미 있는 줄은 건너뜀
'   → 중간에 멈추면 그대로 다시 ?WmcRun 하면 결과가 빈 줄부터 이어서 진행 (처음부터 다시 하려면 B열을 지움)
'   → 머리글 줄은 B열에도 머리글("결과" 등)을 적어 두면 자동으로 건너뜀
'
' ■ 로그인 방식 - 아래 WMC_LOGIN_MODE 상수로 선택
'   "prompt" (기본) : 로그인할 때마다 입력 창(비밀번호 ● 표시)으로 받음. 어디에도 저장 안 함
'   "stored"        : Windows 자격 증명 관리자에 저장된 값으로 자동 로그인 (처음 한 번 WmcSaveCredential)
'                     ※ 회사 보안 정책 확인 후 사용 (2026-10-16 협의: 지금은 "prompt" 로 사용)
'   "manual"        : 로그인 창만 띄우고 사람이 직접 로그인할 때까지 기다림
'
' ■ WMC 화면 구조 (2026-10-16 am_Inspect 로 확인 - 바뀌면 DumpWindows / DumpElementTree 로 다시 확인)
'   로그인 창 : 제목 "Login" / 입력칸 #teUserID, #tePassword, #txLifeDispNo / 로그인 버튼 #btnLogIn
'   메인 창   : 제목 "WMC Messenger" / 사용자 탭 트리의 그룹 = TreeItem (이름 "Target (52/212)" 형식)
'   우클릭 메뉴 : 실제 마우스 우클릭에서만 열림 (KM Link 로 입력을 넘긴 상태에서는 실패할 수 있음, TS-V16)
'   친구추가 창 (2026-12-29 확인) : 따로 떨어진 창이 아니라 메인 창 안쪽에 들어 있음 → 창 이름은 "WMC Messenger" 로 지정
'                 아이디 칸 #tbFind / 검색 #btnSearch / 친구 추가 #btnFriendAdd / 닫기 #btnCancel
'                 없는 아이디 → 메시지 창 "Can't find the correct user. 조건에 맞는 사용자가 없습니다." + [확인]
'                 있는 아이디 → [친구 추가] → 창 "추가" "OOO님을 추가하겠습니까 ?" [예(Y)]/[아니요(N)]
'                               → 제목 없는 창 "OOO님을 친구로 추가하였습니다." [확인]  (여기까지가 한 사이클)
'                 ※ "닫기" 버튼이 여러 개라 친구추가 창 닫기는 #btnCancel 로 지정
'                 ※ 누르면 팝업이 뜨는 버튼(검색·친구 추가·예)은 InvokeByUIA 가 팝업이 닫힐 때까지 멈춤
'                   → ClickElementByUIA(마우스 클릭) 사용. 클릭 순간 마우스가 잠깐 움직였다 돌아옴

' ── 설정 (바꿀 값은 여기만) ────────────────────────────────────
Private Const WMC_EXE             As String = "C:\Program Files (x86)\WMC\WMC MSG V4\WMC_Msg.exe"
Private Const WMC_WINDOW          As String = "WMC Messenger"        ' 메인 창 제목 (부분 일치)
Private Const WMC_LOGIN_WINDOW    As String = "=Login"               ' 로그인 창 제목 (완전 일치)
Private Const WMC_READY_ITEM      As String = "Target"               ' 목록 불러오기 완료 확인용 항목
Private Const WMC_GROUP           As String = "Target"               ' 우클릭할 그룹 (앞부분 일치)
Private Const WMC_MENU            As String = "친구추가"             ' 실행할 우클릭 메뉴 (앞부분 일치)
Private Const WMC_LOGIN_MODE      As String = "prompt"               ' "prompt" / "stored" / "manual"
Private Const WMC_LIFEDISPNO      As String = ""                     ' 로그인 세 번째 칸 고정값 (비우면 매번 입력)
Private Const WMC_CRED_TARGET     As String = "corelib/WMC_Messenger" ' 자격 증명 관리자 저장 이름
Private Const WMC_START_WAIT_SEC  As Long = 60                       ' 실행 후 창 대기
Private Const WMC_LOGIN_WAIT_SEC  As Long = 30                       ' 로그인 버튼 후 로그인 창이 닫힐 때까지
Private Const WMC_MANUAL_WAIT_SEC As Long = 180                      ' "manual" 방식에서 사람이 로그인할 시간
Private Const WMC_LIST_WAIT_SEC   As Long = 90                       ' 로그인 후 사용자 목록 대기
Private Const WMC_ID_FIRST_CELL   As String = "A1"                   ' 아이디 목록 첫 칸 (활성 시트, 아래로 이어진 칸까지)
Private Const WMC_RESULT_OFFSET   As Long = 1                        ' 결과 칸 = 아이디 오른쪽 몇 번째 칸 (1 = B열)
Private Const WMC_RESULT_ADDED    As String = "추가"                 ' 결과 칸에 적을 글자 - 추가함
Private Const WMC_RESULT_NOTFOUND As String = "없음"                 ' 결과 칸에 적을 글자 - 없는 아이디
Private Const WMC_NOTFOUND_TEXT  As String = "Can't find the correct user" ' 없는 아이디 메시지 (앞부분 일치)
Private Const WMC_NOTFOUND_WAIT_SEC As Long = 1                     ' [검색] 후 위 메시지를 기다리는 시간
Private Const WMC_CONFIRM_TEXT    As String = "*님을 추가하겠습니까*"    ' [친구 추가] 후 확인 창 문구 (* = 아무 글자)
Private Const WMC_ADDED_TEXT      As String = "*님을 친구로 추가하였습니다*" ' [예] 후 완료 창 문구
Private Const WMC_POPUP_WAIT_SEC  As Long = 5                        ' 확인·완료 창을 기다리는 시간

Private Const PROC As String = "prj_Messenger."

' ══════════════════════════════════════════════════════════
'  메인 - 이 프로시저 하나로 처음부터 끝까지 실행
' ══════════════════════════════════════════════════════════

' 목적   : WMC 실행 → 로그인 → 목록 대기 → 그룹 우클릭 메뉴 → 친구추가 반복 → (추가 단계)
' 반환   : Boolean - 모든 단계 성공 여부
' 예시   : ?WmcRun
Public Function WmcRun() As Boolean
    Dim strStep As String     ' 지금 하는 단계 이름 (실패하면 이 이름이 출력됨)
    Dim vntCred As Variant    ' 로그인 정보 (0 = 아이디, 1 = 비밀번호)
    Dim strNo   As String     ' 로그인 창 세 번째 칸 값
    Dim lngWait As Long       ' 로그인 창이 닫히기를 기다릴 시간(초)
    Dim dtLimit As Date       ' 기다림 마감 시각
    Dim rngIds  As Range      ' 아이디 목록 칸
    Dim rngCell As Range      ' 지금 처리하는 아이디 칸
    Dim strId   As String     ' 지금 처리하는 아이디
    Dim lngAdd  As Long       ' 추가한 수
    Dim lngSkip As Long       ' 없는 아이디라 건너뛴 수
    Dim lngDone As Long       ' 결과 칸이 이미 차 있어 건너뛴 수 (이어서 실행)

    On Error GoTo Fail

    ' ── 1. 메신저 실행 (이미 켜져 있으면 앞으로 가져옴) ─────────────
    strStep = "1. 메신저 실행"
    If Not OpenAppWindow(WMC_WINDOW & "|" & WMC_LOGIN_WINDOW, WMC_EXE, "", WMC_START_WAIT_SEC) Then GoTo Fail

    ' ── 2. 로그인 (로그인 창이 떠 있을 때만) ──────────────────────
    If IsWindowOpen(WMC_LOGIN_WINDOW) Then

        ' 2-1. 아이디·비밀번호 받기
        strStep = "2-1. 로그인 정보 받기"
        lngWait = WMC_LOGIN_WAIT_SEC
        Select Case WMC_LOGIN_MODE
            Case "manual"
                Debug.Print PROC & "WmcRun: 로그인 창에서 직접 로그인하세요 (" & WMC_MANUAL_WAIT_SEC & "초 대기)"
                lngWait = WMC_MANUAL_WAIT_SEC
            Case "stored"
                vntCred = ReadCredential(WMC_CRED_TARGET)
                If Not IsArray(vntCred) Then strStep = strStep & " (저장된 정보 없음 - WmcSaveCredential 먼저)": GoTo Fail
            Case Else    ' "prompt"
                vntCred = PromptCredential("WMC Messenger 로그인", "WMC Messenger 아이디와 비밀번호를 입력하세요.")
                If Not IsArray(vntCred) Then strStep = strStep & " (입력 취소)": GoTo Fail
        End Select

        If WMC_LOGIN_MODE <> "manual" Then
            ' 2-2. 세 번째 칸 값 받기
            strStep = "2-2. 세 번째 칸 값 받기"
            strNo = WMC_LIFEDISPNO
            If Len(strNo) = 0 Then strNo = InputBox("로그인 창 세 번째 칸에 넣을 값을 입력하세요.", "WMC Messenger 로그인")
            If Len(strNo) = 0 Then strStep = strStep & " (입력 취소)": GoTo Fail

            ' 2-3. 로그인 창에 입력하고 로그인 버튼 누르기
            strStep = "2-3. 로그인 창 입력"
            If Not SetValueByUIA(WMC_LOGIN_WINDOW, "#teUserID", vntCred(0)) Then GoTo Fail
            If Not SetValueByUIA(WMC_LOGIN_WINDOW, "#tePassword", vntCred(1)) Then GoTo Fail
            If Not SetValueByUIA(WMC_LOGIN_WINDOW, "#txLifeDispNo", strNo) Then GoTo Fail
            vntCred = Empty
            If Not InvokeByUIA(WMC_LOGIN_WINDOW, "#btnLogIn") Then GoTo Fail
        End If

        ' 2-4. 로그인 창이 닫힐 때까지 기다리기 (남아 있으면 비밀번호 오류 등)
        strStep = "2-4. 로그인 완료 대기 (아이디·비밀번호·세 번째 칸 확인)"
        dtLimit = Now + TimeSerial(0, 0, lngWait)
        Do While IsWindowOpen(WMC_LOGIN_WINDOW)
            If Now > dtLimit Then GoTo Fail
            DoEvents
            Application.Wait Now + TimeSerial(0, 0, 1)
        Loop
    End If

    ' ── 3. 사용자 목록이 다 불러와질 때까지 기다리기 ──────────────
    strStep = "3. 사용자 목록 대기 (" & WMC_READY_ITEM & ")"
    If Not WaitElementByUIA(WMC_WINDOW, WMC_READY_ITEM, WMC_LIST_WAIT_SEC) Then GoTo Fail

    ' ── 4. 그룹 우클릭 → 메뉴 실행 ─────────────────────────────
    strStep = "4. 그룹 우클릭 메뉴 (" & WMC_GROUP & " / " & WMC_MENU & ")"
    If Not ClickContextMenuByUIA(WMC_WINDOW, WMC_GROUP, WMC_MENU, "TreeItem") Then GoTo Fail

    ' ── 5. 친구추가 창에서 아이디 목록 차례로 추가 ─────────────────
    ' 5-1. 친구추가 창이 뜰 때까지 기다리기 (아이디 칸이 보이면 준비 끝)
    strStep = "5-1. 친구추가 창 대기"
    If Not WaitElementByUIA(WMC_WINDOW, "#tbFind", 10) Then GoTo Fail

    ' 5-2. 아이디 목록 칸 정하기 (첫 칸부터 아래로 마지막 값이 있는 칸까지)
    With ActiveSheet
        Set rngIds = .Range(WMC_ID_FIRST_CELL, _
                            .Cells(.Rows.Count, .Range(WMC_ID_FIRST_CELL).Column).End(xlUp))
    End With

    ' 5-3. 아이디마다 : 입력 → [검색] → (없는 아이디면 [확인] 후 건너뜀) → [친구 추가] → [예] → [확인]
    '      결과는 바로 오른쪽 칸(B열)에 기록. 결과가 이미 있는 줄은 건너뜀 → 중간에 멈춰도 다시 실행하면 이어서 진행
    For Each rngCell In rngIds.Cells
        strId = Trim$(CStr(rngCell.Value))
        If Len(strId) > 0 And Len(CStr(rngCell.Offset(0, WMC_RESULT_OFFSET).Value)) > 0 Then
            lngDone = lngDone + 1                                   ' 이전 실행에서 처리한 줄 (머리글 줄 포함)
        ElseIf Len(strId) > 0 Then
            strStep = "5-3. 친구추가 - " & strId & " (" & rngCell.Address(False, False) & ")"

            If Not SetValueByUIA(WMC_WINDOW, "#tbFind", strId) Then GoTo Fail
            ' ※ 누르면 팝업이 뜨는 버튼은 ClickElementByUIA(마우스 클릭) 사용
            '   InvokeByUIA 는 그 팝업이 닫힐 때까지 돌아오지 않아 매크로가 멈춤 (2026-12-29 추가 창에서 멈춤 발생)
            If Not ClickElementByUIA(WMC_WINDOW, "#btnSearch") Then GoTo Fail

            If WaitElementByUIA(WMC_WINDOW, WMC_NOTFOUND_TEXT, WMC_NOTFOUND_WAIT_SEC) Then
                ' 없는 아이디 → 메시지 창 [확인] 누르고 닫힐 때까지 잠깐 기다림
                If Not InvokeByUIA(WMC_WINDOW, "확인", "Button") Then GoTo Fail
                dtLimit = Now + TimeSerial(0, 0, 3)
                Do While WaitElementByUIA(WMC_WINDOW, WMC_NOTFOUND_TEXT, 0)
                    If Now > dtLimit Then GoTo Fail
                    DoEvents
                Loop
                lngSkip = lngSkip + 1
                rngCell.Offset(0, WMC_RESULT_OFFSET).Value = WMC_RESULT_NOTFOUND
                Debug.Print PROC & "WmcRun: 없는 아이디라 건너뜀 - " & strId & " (" & rngCell.Address(False, False) & ")"
            Else
                ' 있는 아이디 → [친구 추가] → "OOO님을 추가하겠습니까 ?" [예(Y)] → "OOO님을 친구로 추가하였습니다." [확인]
                If Not ClickElementByUIA(WMC_WINDOW, "#btnFriendAdd") Then GoTo Fail

                strStep = "5-3. 추가 확인 창 [예] - " & strId
                If Not WaitElementByUIA(WMC_WINDOW, WMC_CONFIRM_TEXT, WMC_POPUP_WAIT_SEC) Then GoTo Fail
                If Not ClickElementByUIA(WMC_WINDOW, "예(Y)", "Button") Then GoTo Fail

                strStep = "5-3. 추가 완료 창 [확인] - " & strId
                If Not WaitElementByUIA(WMC_WINDOW, WMC_ADDED_TEXT, WMC_POPUP_WAIT_SEC) Then GoTo Fail
                If Not InvokeByUIA(WMC_WINDOW, "확인", "Button") Then GoTo Fail
                dtLimit = Now + TimeSerial(0, 0, 3)
                Do While WaitElementByUIA(WMC_WINDOW, WMC_ADDED_TEXT, 0)
                    If Now > dtLimit Then GoTo Fail
                    DoEvents
                Loop
                lngAdd = lngAdd + 1
                rngCell.Offset(0, WMC_RESULT_OFFSET).Value = WMC_RESULT_ADDED
            End If
        End If
    Next rngCell

    ' 5-4. 친구추가 창 닫기 ([닫기] 버튼이 여러 개라 ID 로 지정)
    strStep = "5-4. 친구추가 창 닫기"
    If Not InvokeByUIA(WMC_WINDOW, "#btnCancel") Then GoTo Fail
    Debug.Print PROC & "WmcRun: 친구추가 " & lngAdd & "건 / 없는 아이디 " & lngSkip & "건 / 이미 처리되어 건너뜀 " & lngDone & "건"

    ' ── 6. 여기에 다음 작업 추가 ───────────────────────────────
    ' strStep = "6. 단계 이름"
    ' If Not 할일(...) Then GoTo Fail


    ' ── 끝 : 모든 단계 성공 ────────────────────────────────────
    WmcRun = True
    Debug.Print PROC & "WmcRun: 완료"
    Exit Function

Fail:
    vntCred = Empty
    If Err.Number <> 0 Then strStep = strStep & " (오류 " & Err.Number & ": " & Err.Description & ")"
    Debug.Print PROC & "WmcRun: 실패 - " & strStep
End Function

' ══════════════════════════════════════════════════════════
'  보조 - "stored" 로그인 방식을 쓸 때만 필요 (평소에는 안 씀)
' ══════════════════════════════════════════════════════════

' 목적   : 입력 창으로 아이디·비밀번호를 받아 자격 증명 관리자에 저장
Public Sub WmcSaveCredential()
    Dim vntCred As Variant

    vntCred = PromptCredential("WMC Messenger 로그인 정보 저장", _
                            "저장할 WMC Messenger 아이디와 비밀번호를 입력하세요." & vbCrLf & _
                            "(Windows 자격 증명 관리자에 '" & WMC_CRED_TARGET & "' 이름으로 저장)")
    If Not IsArray(vntCred) Then Exit Sub

    If SaveCredential(WMC_CRED_TARGET, vntCred(0), vntCred(1)) Then
        MsgBox "저장했습니다. WMC_LOGIN_MODE 를 ""stored"" 로 바꾸면 자동 로그인합니다.", vbInformation, "WMC Messenger"
    Else
        MsgBox "저장하지 못했습니다. 회사 정책으로 막혀 있을 수 있습니다.", vbExclamation, "WMC Messenger"
    End If
    vntCred = Empty
End Sub

' 목적   : 자격 증명 관리자에서 WMC 로그인 정보 삭제
Public Sub WmcDeleteCredential()
    If DeleteCredential(WMC_CRED_TARGET) Then
        MsgBox "삭제했습니다.", vbInformation, "WMC Messenger"
    Else
        MsgBox "저장된 로그인 정보가 없습니다.", vbInformation, "WMC Messenger"
    End If
End Sub
