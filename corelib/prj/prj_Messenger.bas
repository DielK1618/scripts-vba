Attribute VB_Name = "prj_Messenger"
Option Explicit
' 버전 : 2026-12-29 13:56 · 하나의 프로시저(WmcRun)로 합치고 단계별 섹션 구분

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
'   WmcRun 안의 "── 5. 여기에 다음 작업 추가 ──" 자리에 아래 두 줄 모양으로 적는다
'       strStep = "5. 단계 이름"                 ' 실패하면 이 이름이 출력됨
'       If Not 할일(...) Then GoTo Fail          ' 실패하면 바로 끝냄
'   단계가 늘면 6, 7 ... 로 이어 적고, 다 채우면 다시 정리를 맡긴다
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

Private Const PROC As String = "prj_Messenger."

' ══════════════════════════════════════════════════════════
'  메인 - 이 프로시저 하나로 처음부터 끝까지 실행
' ══════════════════════════════════════════════════════════

' 목적   : WMC 실행 → 로그인 → 목록 대기 → 그룹 우클릭 메뉴 → (추가 단계)
' 반환   : Boolean - 모든 단계 성공 여부
' 예시   : ?WmcRun
Public Function WmcRun() As Boolean
    Dim strStep As String     ' 지금 하는 단계 이름 (실패하면 이 이름이 출력됨)
    Dim vntCred As Variant    ' 로그인 정보 (0 = 아이디, 1 = 비밀번호)
    Dim strNo   As String     ' 로그인 창 세 번째 칸 값
    Dim lngWait As Long       ' 로그인 창이 닫히기를 기다릴 시간(초)
    Dim dtLimit As Date       ' 기다림 마감 시각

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

    ' ── 5. 여기에 다음 작업 추가 ───────────────────────────────
    ' strStep = "5. 단계 이름"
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
