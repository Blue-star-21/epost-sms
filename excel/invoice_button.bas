Option Explicit
' 체크리스트의 [계산서 만들기] / [새로고침] 버튼.
' 엑셀은 요청 파일만 구글 드라이브 동기화 폴더에 놓고, 서버(ecount_invoice.py)가 이카운트에 저장한 뒤 결과를 같은 파일에 적는다.
' 인증키는 서버에만 있고 이 파일에는 없다.

Private Const SHEET_LIST As String = "계산서 체크리스트"
Private Const SHEET_CONF As String = "설정"
Private Const SENT_MARK As String = "요청 보냄 "
Private Const POLL_SECONDS As Long = 10
Private Const POLL_MAX As Long = 60

Private mNextPoll As Date
Private mPolling As Boolean
Private mPollCount As Long

' ===== 공통 =====
Private Function ListSheet() As Object
    Set ListSheet = ThisWorkbook.Worksheets(SHEET_LIST)
End Function

Private Function Conf(ByVal label As String) As String
    Dim ws As Object, r As Long
    Set ws = ThisWorkbook.Worksheets(SHEET_CONF)
    For r = 2 To 20
        If Trim$(CStr(ws.Cells(r, 1).Value)) = label Then
            Conf = Trim$(CStr(ws.Cells(r, 2).Value))
            Exit Function
        End If
    Next r
End Function

Private Function ColOf(ByVal ws As Object, ByVal title As String) As Long
    Dim c As Long
    For c = 1 To 40
        If Left$(Trim$(CStr(ws.Cells(1, c).Value)), Len(title)) = title Then
            ColOf = c
            Exit Function
        End If
    Next c
    Err.Raise vbObjectError + 1, , "'" & title & "' 칸을 찾지 못했습니다. 첫 줄 제목을 확인해 주세요."
End Function

Private Function LastRow(ByVal ws As Object) As Long
    LastRow = ws.Cells(ws.Rows.Count, ColOf(ws, "파일명")).End(xlUp).Row
End Function

Private Function CellText(ByVal ws As Object, ByVal r As Long, ByVal c As Long) As String
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If IsError(v) Then Exit Function
    CellText = Trim$(CStr(v))
End Function

Private Function DigitsOnly(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then DigitsOnly = DigitsOnly & ch
    Next i
End Function

Private Function IsChecked(ByVal ws As Object, ByVal r As Long, ByVal c As Long) As Boolean
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If VarType(v) = vbBoolean Then IsChecked = v
End Function

Private Function CanWrite() As Boolean
    If ThisWorkbook.ReadOnly Then
        MsgBox "이 엑셀이 읽기 전용으로 열려 있습니다." & vbLf & "다른 곳에서 열려 있으면 닫고 다시 열어 주세요.", vbExclamation, "계산서"
    Else
        CanWrite = True
    End If
End Function

Private Function ReadUtf8(ByVal path As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    ReadUtf8 = st.ReadText
    st.Close
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
End Sub

Private Function RequestFolder() As String
    Dim fso As Object, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = Conf("요청 폴더")
    If p = "" Then Exit Function
    If Not fso.FolderExists(p) Then
        If Not fso.FolderExists(fso.GetParentFolderName(p)) Then Exit Function
        fso.CreateFolder p
    End If
    RequestFolder = p
End Function

Private Function RequestPath(ByVal id As String) As String
    RequestPath = Conf("요청 폴더") & "\요청_" & id & ".txt"
End Function

' ===== 계산서 만들기 =====
Public Sub MakeInvoices()
    On Error GoTo Fail
    Dim ws As Object, r As Long, n As Long, total As Double
    Dim cChk As Long, cDone As Long, cRes As Long, cNo As Long, cCust As Long, cBiz As Long
    Dim colDate As Long, cSup As Long, cVat As Long
    Dim body As String, listing As String, problems As String, warns As String
    Dim why As String, st As String, id As String, folder As String, k As Long
    Dim rowsPicked As New Collection, item As Variant

    If Not CanWrite() Then Exit Sub
    Set ws = ListSheet()
    If Not SettlePending(ws) Then Exit Sub

    cChk = ColOf(ws, "발행 요청"): cDone = ColOf(ws, "발행 완료"): cRes = ColOf(ws, "처리 결과")
    cNo = ColOf(ws, "견적번호"): cCust = ColOf(ws, "발행할 업체"): cBiz = ColOf(ws, "발행 사업자번호")
    colDate = ColOf(ws, "견적일자"): cSup = ColOf(ws, "공급가액"): cVat = ColOf(ws, "부가세")

    For r = 2 To LastRow(ws)
        st = CellText(ws, r, cRes)
        If IsChecked(ws, r, cChk) And CellText(ws, r, cDone) = "" And CanSend(st) Then
            why = RowProblem(ws, r, cCust, cBiz, colDate, cSup, cVat)
            If CellText(ws, r, cNo) = "" Then why = "견적번호 없음"
            If why <> "" Then
                problems = problems & vbLf & "- " & CellText(ws, r, cNo) & " " & ShortName(CellText(ws, r, cCust)) & ": " & why
            Else
                rowsPicked.Add r
                n = n + 1
                total = total + ws.Cells(r, cSup).Value + ws.Cells(r, cVat).Value
                If n <= 12 Then
                    listing = listing & vbLf & CellText(ws, r, cNo) & "  " & ShortName(CellText(ws, r, cCust)) & "  " & _
                        Format$(ws.Cells(r, colDate).Value, "m/d") & "  " & Format$(ws.Cells(r, cSup).Value + ws.Cells(r, cVat).Value, "#,##0") & "원"
                End If
                If LooksDuplicate(ws, r, cChk, cDone, cRes, cBiz, colDate, cSup) Then
                    warns = warns & vbLf & "- " & CellText(ws, r, cNo) & " " & ShortName(CellText(ws, r, cCust))
                End If
                body = body & vbCrLf & "ROW" & vbTab & Clean(CellText(ws, r, cNo)) & vbTab & Format$(ws.Cells(r, colDate).Value, "yyyymmdd") & _
                    vbTab & DigitsOnly(CellText(ws, r, cBiz)) & vbTab & Clean(ShortName(CellText(ws, r, cCust))) & _
                    vbTab & Format$(ws.Cells(r, cSup).Value, "0") & vbTab & Format$(ws.Cells(r, cVat).Value, "0")
            End If
        End If
    Next r

    If n = 0 Then
        If problems <> "" Then
            MsgBox "보낼 수 있는 건이 없습니다." & vbLf & problems, vbExclamation, "계산서 만들기"
        Else
            MsgBox "'발행 요청'에 체크된 새 건이 없습니다." & vbLf & "(이미 저장했거나 완료된 건은 빠집니다)", vbInformation, "계산서 만들기"
        End If
        Exit Sub
    End If
    If n > 30 Then
        MsgBox "한 번에 30건까지만 보낼 수 있습니다. 체크를 줄여 주세요.", vbExclamation, "계산서 만들기"
        Exit Sub
    End If
    If n > 12 Then listing = listing & vbLf & "... 외 " & (n - 12) & "건"
    If warns <> "" Then listing = listing & vbLf & vbLf & "[주의] 업체·날짜·금액이 같은 다른 건이 있습니다:" & Left$(warns, 200)
    If problems <> "" Then listing = listing & vbLf & vbLf & "[제외] 아래 건은 보내지 않습니다:" & Left$(problems, 250)
    If MsgBox("이카운트에 매출전표 " & n & "건, 합계 " & Format$(total, "#,##0") & "원을 저장할까요?" & vbLf & _
              "(국세청 전송은 하지 않습니다)" & vbLf & listing, vbYesNo + vbQuestion + vbDefaultButton2, "계산서 만들기") <> vbYes Then Exit Sub

    folder = RequestFolder()
    If folder = "" Then
        MsgBox "요청 폴더를 찾지 못했습니다. 구글 드라이브가 켜져 있는지, '설정' 시트의 요청 폴더가 맞는지 확인해 주세요.", vbExclamation, "계산서 만들기"
        Exit Sub
    End If
    id = Format$(Now, "yyyymmdd_hhnnss")
    ' 먼저 표시·저장하고 나서 보낸다 (중간에 꺼져도 같은 건을 두 번 보내지 않게)
    For Each item In rowsPicked
        ws.Cells(CLng(item), cRes).Value = SENT_MARK & id
    Next item
    ThisWorkbook.Save
    WriteUtf8 folder & "\_" & id & ".tmp", "ECOUNT-INVOICE" & vbTab & "1" & vbTab & "REQUEST" & vbTab & id & vbTab & Format$(Now, "yyyy-mm-dd hh:nn:ss") & body & vbCrLf
    Name folder & "\_" & id & ".tmp" As RequestPath(id)
    StartPoll
    MsgBox n & "건을 보냈습니다. 보통 1~3분 안에 '처리 결과' 칸이 채워집니다." & vbLf & "엑셀은 켜 두고 다른 일을 하셔도 됩니다.", vbInformation, "계산서 만들기"
    Exit Sub
Fail:
    MsgBox "계산서 만들기 중 오류: " & Err.Description, vbExclamation, "계산서 만들기"
End Sub

Private Function CanSend(ByVal st As String) As Boolean
    CanSend = (st = "" Or Left$(st, 2) = "실패" Or Left$(st, 2) = "시험" Or Left$(st, 4) = "미리보기")
End Function

Private Function Clean(ByVal s As String) As String
    Clean = Trim$(Replace(Replace(Replace(s, vbTab, " "), vbCr, " "), vbLf, " "))
End Function

Private Function ShortName(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, "|")
    If p > 0 Then s = Left$(s, p - 1)
    ShortName = Trim$(s)
End Function

Private Function RowProblem(ByVal ws As Object, ByVal r As Long, ByVal cCust As Long, ByVal cBiz As Long, _
                            ByVal colDate As Long, ByVal cSup As Long, ByVal cVat As Long) As String
    Dim s As Variant, v As Variant
    s = ws.Cells(r, cSup).Value
    v = ws.Cells(r, cVat).Value
    If CellText(ws, r, cCust) = "" Then
        RowProblem = "발행할 업체를 골라 주세요"
    ElseIf Len(DigitsOnly(CellText(ws, r, cBiz))) <> 10 Then
        RowProblem = "사업자번호가 없는 임시등록 업체"
    ElseIf Not IsDate(ws.Cells(r, colDate).Value) Then
        RowProblem = "견적일자 확인"
    ElseIf IsEmpty(s) Or IsEmpty(v) Or Not IsNumeric(s) Or Not IsNumeric(v) Then
        RowProblem = "금액 확인"
    ElseIf s <= 0 Then
        RowProblem = "공급가액 확인"
    ElseIf Abs(v - s * 0.1) > 1 Then
        RowProblem = "부가세가 공급가액의 10%가 아님"
    End If
End Function

Private Function LooksDuplicate(ByVal ws As Object, ByVal r As Long, ByVal cChk As Long, ByVal cDone As Long, ByVal cRes As Long, _
                                ByVal cBiz As Long, ByVal colDate As Long, ByVal cSup As Long) As Boolean
    Dim i As Long
    For i = 2 To LastRow(ws)
        If i <> r Then
            If CellText(ws, i, cBiz) = CellText(ws, r, cBiz) And ws.Cells(i, colDate).Value = ws.Cells(r, colDate).Value _
               And ws.Cells(i, cSup).Value = ws.Cells(r, cSup).Value Then
                If CellText(ws, i, cDone) <> "" Or InStr(CellText(ws, i, cRes), "전표") > 0 Or IsChecked(ws, i, cChk) Then
                    LooksDuplicate = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' 앞서 보낸 요청이 남아 있으면 결과부터 받는다. 새로 보내도 되면 True
Private Function SettlePending(ByVal ws As Object) As Boolean
    Dim id As String, msg As String
    Do
        id = PendingId(ws)
        If id = "" Then
            SettlePending = True
            Exit Function
        End If
        If Not ApplyResult(ws, id, msg) Then Exit Do
    Loop
    If MsgBox("앞서 보낸 요청(" & id & ")의 결과가 아직 오지 않았습니다." & vbLf & vbLf & _
              "[예] 조금 더 기다리기" & vbLf & "[아니오] 그 요청을 취소하고 다시 고르기", vbYesNo + vbQuestion, "계산서 만들기") = vbYes Then
        StartPoll
    Else
        CancelRequest ws, id
    End If
End Function

Private Sub CancelRequest(ByVal ws As Object, ByVal id As String)
    Dim r As Long, c As Long, p As String
    p = RequestPath(id)
    If Dir$(p) <> "" Then Kill p
    c = ColOf(ws, "처리 결과")
    For r = 2 To LastRow(ws)
        If CellText(ws, r, c) = SENT_MARK & id Then ws.Cells(r, c).Value = "실패: 요청 취소함"
    Next r
    ThisWorkbook.Save
    MsgBox "취소했습니다. 버튼을 다시 누르면 새로 보냅니다." & vbLf & "(서버가 이미 저장한 건은 서버가 기억하고 있어 두 번 저장되지 않습니다)", vbInformation, "계산서 만들기"
End Sub

Private Function PendingId(ByVal ws As Object) As String
    Dim r As Long, c As Long, s As String
    c = ColOf(ws, "처리 결과")
    For r = 2 To LastRow(ws)
        s = CellText(ws, r, c)
        If Left$(s, Len(SENT_MARK)) = SENT_MARK Then
            PendingId = Mid$(s, Len(SENT_MARK) + 1)
            Exit Function
        End If
    Next r
End Function

' 결과가 와 있으면 표에 적고 True
Private Function ApplyResult(ByVal ws As Object, ByVal id As String, ByRef msg As String) As Boolean
    Dim p As String, lines() As String, f() As String, i As Long, r As Long
    Dim cNo As Long, cBiz As Long, cRes As Long, txt As String, okCnt As Long, badCnt As Long
    p = RequestPath(id)
    If Dir$(p) = "" Then Exit Function
    lines = Split(Replace(ReadUtf8(p), vbCr, ""), vbLf)
    If UBound(lines) < 0 Then Exit Function
    f = Split(lines(0), vbTab)
    If UBound(f) < 3 Then Exit Function
    If f(2) <> "DONE" Then Exit Function

    cNo = ColOf(ws, "견적번호"): cBiz = ColOf(ws, "발행 사업자번호"): cRes = ColOf(ws, "처리 결과")
    msg = ""
    For i = 1 To UBound(lines)
        f = Split(lines(i), vbTab)
        If UBound(f) >= 5 Then
            If f(0) = "RES" Then
                txt = ResultText(f(3), f(4), f(5))
                If f(3) = "SAVED" Or f(3) = "DUP" Or f(3) = "TEST" Or f(3) = "PREVIEW" Then okCnt = okCnt + 1 Else badCnt = badCnt + 1
                For r = 2 To LastRow(ws)
                    If CellText(ws, r, cRes) = SENT_MARK & id And CellText(ws, r, cNo) = f(1) And DigitsOnly(CellText(ws, r, cBiz)) = f(2) Then
                        ws.Cells(r, cRes).Value = txt
                    End If
                Next r
                If Len(msg) < 700 Then msg = msg & vbLf & f(1) & ": " & txt
            End If
        End If
    Next i
    ' 결과에 없는 줄은 사람이 확인하도록 남긴다 (자동으로 다시 보내지 않음)
    For r = 2 To LastRow(ws)
        If CellText(ws, r, cRes) = SENT_MARK & id Then ws.Cells(r, cRes).Value = "확인 필요: 서버 결과에 이 건이 없습니다"
    Next r
    msg = "정상 " & okCnt & "건, 확인할 것 " & badCnt & "건" & vbLf & msg
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save
    ApplyResult = True
End Function

Private Function ResultText(ByVal code As String, ByVal slip As String, ByVal note As String) As String
    Select Case code
        Case "SAVED": ResultText = "이카운트 저장 / 국세청 전송 전 / 전표 " & slip
        Case "DUP": ResultText = "이미 저장된 건 / 전표 " & slip
        Case "TEST": ResultText = "시험 저장(테스트 서버) " & slip
        Case "PREVIEW": ResultText = "미리보기 확인 (저장 안 함)"
        Case "CHECK": ResultText = "확인 필요: " & note
        Case Else: ResultText = "실패: " & note
    End Select
End Function

Private Sub StartPoll()
    StopPoll
    mPollCount = 0
    SchedulePoll
    Application.StatusBar = "계산서: 서버 결과를 기다리는 중..."
End Sub

Private Sub SchedulePoll()
    mNextPoll = Now + TimeSerial(0, 0, POLL_SECONDS)
    Application.OnTime mNextPoll, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PollResult"
    mPolling = True
End Sub

Public Sub StopPoll()
    If mPolling Then
        On Error Resume Next
        Application.OnTime mNextPoll, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PollResult", , False
        On Error GoTo 0
        mPolling = False
    End If
    Application.StatusBar = False
End Sub

Public Sub PollResult()
    On Error GoTo Again
    Dim ws As Object, id As String, msg As String
    mPolling = False
    mPollCount = mPollCount + 1
    Set ws = ListSheet()
    id = PendingId(ws)
    If id = "" Then
        Application.StatusBar = False
        Exit Sub
    End If
    If ApplyResult(ws, id, msg) Then
        Application.StatusBar = False
        MsgBox msg, vbInformation, "계산서 결과"
        If PendingId(ws) <> "" Then StartPoll
        Exit Sub
    End If
Again:
    If mPollCount < POLL_MAX Then
        SchedulePoll
    Else
        Application.StatusBar = False
        MsgBox "10분이 지나도 서버 결과가 없습니다. 구글 드라이브가 켜져 있는지 확인해 주세요." & vbLf & _
               "나중에 [계산서 만들기]를 다시 누르면 결과부터 확인합니다.", vbExclamation, "계산서 결과"
    End If
End Sub

Public Sub ResumePending()
    On Error Resume Next
    If Not ThisWorkbook.ReadOnly Then
        If PendingId(ListSheet()) <> "" Then StartPoll
    End If
End Sub

' ===== 새로고침 =====
Public Sub RefreshList()
    Dim ws As Object, files As Object, inList As Object, r As Long, nm As Variant, key As String
    Dim cFile As Long, cDone As Long, cRes As Long, cChk As Long
    Dim added As Long, updated As Long, kept As Long, unread As Long, changes As String
    Dim gone As New Collection, goneText As String, i As Long, wasCalc As Long, sec As Long, q As Variant
    Dim errText As String

    If Not CanWrite() Then Exit Sub
    On Error GoTo Fail
    Set ws = ListSheet()
    Set files = CreateObject("Scripting.Dictionary")
    files.CompareMode = 1
    ScanFolder files
    If files.Count = 0 Then
        MsgBox "견적서를 하나도 찾지 못해 목록을 바꾸지 않았습니다." & vbLf & "'설정' 시트의 견적 폴더를 확인해 주세요:" & vbLf & Conf("견적 폴더"), vbExclamation, "새로고침"
        Exit Sub
    End If

    wasCalc = Application.Calculation
    sec = Application.AutomationSecurity
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.AutomationSecurity = 3
    If ws.FilterMode Then ws.ShowAllData

    cFile = ColOf(ws, "파일명"): cDone = ColOf(ws, "발행 완료"): cRes = ColOf(ws, "처리 결과"): cChk = ColOf(ws, "발행 요청")
    Set inList = CreateObject("Scripting.Dictionary")
    inList.CompareMode = 1
    For r = 2 To LastRow(ws)
        inList(CellText(ws, r, cFile)) = r
    Next r

    ' 1) 파일 이름만 바뀐 줄은 새 이름으로 이어 준다
    For r = 2 To LastRow(ws)
        If Not files.Exists(CellText(ws, r, cFile)) Then
            key = FileKey(CellText(ws, r, cFile))
            For Each nm In files.Keys
                If Not inList.Exists(CStr(nm)) And FileKey(CStr(nm)) = key Then
                    ws.Cells(r, cFile).Value = CStr(nm)
                    inList(CStr(nm)) = r
                    Exit For
                End If
            Next nm
        End If
    Next r

    ' 2) 아직 처리하지 않은 줄은 견적서 금액·날짜를 다시 읽고, 폴더에서 빠진 줄은 모아 둔다
    For r = 2 To LastRow(ws)
        If CellText(ws, r, cDone) = "" And CanSend(CellText(ws, r, cRes)) Then
            If files.Exists(CellText(ws, r, cFile)) Then
                Application.StatusBar = "새로고침: 견적서 확인 중 " & (r - 1) & " / " & (LastRow(ws) - 1)
                q = ReadQuote(files(CellText(ws, r, cFile)), CellText(ws, r, ColOf(ws, "견적번호")))
                If q(0) Then
                    If UpdateRow(ws, r, q, changes) Then updated = updated + 1
                Else
                    unread = unread + 1
                End If
            ElseIf IsChecked(ws, r, cChk) Then
                kept = kept + 1
            Else
                gone.Add r
                If gone.Count <= 15 Then goneText = goneText & vbLf & "- " & CellText(ws, r, cFile)
            End If
        End If
    Next r

    ' 3) 새 견적서 추가
    For Each nm In files.Keys
        If Not inList.Exists(CStr(nm)) Then
            Application.StatusBar = "새로고침: 추가 중 " & CStr(nm)
            q = ReadQuote(files(nm), QuoteNoOf(CStr(nm)))
            If Not q(0) Then unread = unread + 1
            AppendRow ws, CStr(nm), q
            added = added + 1
        End If
    Next nm

    ' 4) 폴더에서 빠진 줄 정리 (물어보고)
    Application.ScreenUpdating = True
    If gone.Count > 0 And gone.Count < LastRow(ws) - 1 Then
        If gone.Count > 15 Then goneText = goneText & vbLf & "... 외 " & (gone.Count - 15) & "건"
        If MsgBox("아래 " & gone.Count & "건은 견적 폴더에 파일이 없습니다. 목록에서 뺄까요?" & vbLf & _
                  "(체크했거나 이미 저장·완료된 건은 그대로 둡니다)" & vbLf & goneText, vbYesNo + vbQuestion, "새로고침") = vbYes Then
            For i = gone.Count To 1 Step -1
                ws.Rows(gone(i)).Delete
            Next i
        Else
            Set gone = New Collection
        End If
    Else
        Set gone = New Collection
    End If
    For r = 2 To LastRow(ws)
        ws.Cells(r, 1).Value = r - 1
    Next r
    Application.Calculate
    ThisWorkbook.Save

Finish:
    Application.StatusBar = False
    Application.AutomationSecurity = sec
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If errText <> "" Then
        MsgBox "새로고침 중 오류: " & errText & vbLf & "저장하지 않았으니, 저장하지 말고 닫았다가 다시 열어 주세요.", vbExclamation, "새로고침"
    Else
        MsgBox "새로고침 완료" & vbLf & "새로 추가 " & added & "건, 금액·날짜 바뀜 " & updated & "건, 목록에서 뺌 " & gone.Count & "건" & _
               IIf(unread > 0, vbLf & "금액을 읽지 못한 견적서 " & unread & "건 (직접 확인 필요)", "") & _
               IIf(changes <> "", vbLf & vbLf & "바뀐 내용:" & changes, ""), vbInformation, "새로고침"
    End If
    Exit Sub
Fail:
    errText = Err.Description
    If sec = 0 Then sec = 1
    Resume Finish
End Sub

Private Function HasWord(ByVal s As String, ByVal words As String) As Boolean
    Dim w As Variant
    For Each w In Split(words, ",")
        If Trim$(CStr(w)) <> "" Then
            If InStr(1, s, Trim$(CStr(w)), vbTextCompare) > 0 Then HasWord = True
        End If
    Next w
End Function

Private Function IsQuoteFile(ByVal nm As String) As Boolean
    IsQuoteFile = (LCase$(Right$(nm, 5)) = ".xlsx" And UCase$(Left$(nm, 1)) = "Q" And InStr(nm, "-") > 0)
End Function

Private Sub ScanFolder(ByVal files As Object)
    Dim fso As Object, root As Object, f As Object, d As Object, w As Variant, skip As Boolean
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(Conf("견적 폴더")) Then Exit Sub
    Set root = fso.GetFolder(Conf("견적 폴더"))
    For Each f In root.Files
        If IsQuoteFile(f.Name) And HasWord(f.Name, Conf("파일 이름 단어")) Then files(f.Name) = f.Path
    Next f
    For Each d In root.SubFolders
        skip = False
        For Each w In Split(Conf("제외 폴더"), ",")
            If StrComp(Trim$(CStr(w)), d.Name, vbTextCompare) = 0 Then skip = True
        Next w
        If Not skip And HasWord(d.Name, Conf("폴더 이름 단어")) Then
            For Each f In d.Files
                If IsQuoteFile(f.Name) And Not files.Exists(f.Name) Then files(f.Name) = f.Path
            Next f
        End If
    Next d
End Sub

' "Q26-B2691(씨브이넷 - 부안) 택배.xlsx" -> "Q26-B2691(씨브이넷-부안)"
Private Function FileKey(ByVal nm As String) As String
    Dim p As Long
    p = InStr(nm, ")")
    If p > 0 Then nm = Left$(nm, p)
    FileKey = UCase$(Replace(nm, " ", ""))
End Function

Private Function QuoteNoOf(ByVal nm As String) As String
    Dim p As Long
    p = InStr(nm, "(")
    If p = 0 Then p = InStr(nm, ".")
    QuoteNoOf = Replace(Left$(nm, p - 1), " ", "")
End Function

Private Function Squash(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Squash = Replace(Replace(Replace(Replace(CStr(v), " ", ""), vbLf, ""), vbCr, ""), ChrW$(160), "")
End Function

Private Function ValueRight(ByRef g As Variant, ByVal r As Long, ByVal c As Long) As Variant
    Dim k As Long, s As String
    For k = c + 1 To UBound(g, 2)
        If k > c + 8 Then Exit For
        s = Squash(g(r, k))
        If s <> "" And s <> ":" Then
            ValueRight = g(r, k)
            Exit Function
        End If
    Next k
End Function

' 결과: (0)성공 (1)업체명 (2)담당자 (3)견적일자 (4)공급가액 (5)부가세 (6)합계 (7)파일 안 견적번호
' 시트가 여러 장이면 견적번호가 파일 이름과 같은 시트를, 없으면 저장할 때 보고 있던 시트를 쓴다
Private Function ReadQuote(ByVal path As String, ByVal quoteNo As String) As Variant
    Dim wb As Object, sh As Object, q As Variant, best As Variant, wasOpen As Boolean
    best = Array(False, "", "", Empty, Empty, Empty, Empty, "")
    On Error GoTo Done
    ' 사용자가 이미 열어 둔 견적서면 그대로 읽고 닫지 않는다
    For Each sh In Workbooks
        If StrComp(sh.FullName, path, vbTextCompare) = 0 Then
            Set wb = sh
            wasOpen = True
        End If
    Next sh
    If wb Is Nothing Then Set wb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    best = ReadQuoteSheet(wb.ActiveSheet)
    If Not SameNo(best(7), quoteNo) Then
        For Each sh In wb.Worksheets
            q = ReadQuoteSheet(sh)
            If q(0) And SameNo(q(7), quoteNo) Then
                best = q
                Exit For
            End If
        Next sh
    End If
Done:
    If Not wb Is Nothing And Not wasOpen Then wb.Close False
    ReadQuote = best
End Function

Private Function SameNo(ByVal a As String, ByVal b As String) As Boolean
    SameNo = (a <> "" And UCase$(Replace(a, " ", "")) = UCase$(Replace(b, " ", "")))
End Function

Private Function ReadQuoteSheet(ByVal sh As Object) As Variant
    Dim g As Variant, r As Long, c As Long, t As String, p As Long, who As String, d As Variant
    Dim q As Variant
    q = Array(False, "", "", Empty, Empty, Empty, Empty, "")
    g = sh.Range("A1:R150").Value
    For r = 1 To UBound(g, 1)
        For c = 1 To UBound(g, 2)
            t = Squash(g(r, c))
            Select Case t
                Case "업체명": If who = "" Then who = Trim$(CStr(ValueRight(g, r, c)))
                Case "견적번호": If q(7) = "" Then q(7) = Trim$(CStr(ValueRight(g, r, c)))
                Case "견적일자": If IsEmpty(q(3)) Then q(3) = ToDate(ValueRight(g, r, c))
                Case "합계": q(4) = ValueRight(g, r, c)
                Case "VAT": q(5) = ValueRight(g, r, c)
                Case "총합계": q(6) = ValueRight(g, r, c)
            End Select
        Next c
    Next r
    p = InStr(who, "/")
    If p > 0 Then
        q(1) = Trim$(Left$(who, p - 1))
        q(2) = Trim$(Replace(Mid$(who, p + 1), "귀중", ""))
    Else
        q(1) = Trim$(Replace(who, "귀중", ""))
    End If
    q(0) = (Not IsEmpty(q(3)) And IsAmount(q(4)) And IsAmount(q(5)) And IsAmount(q(6)))
    ReadQuoteSheet = q
End Function

Private Function IsAmount(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    IsAmount = IsNumeric(v)
End Function

Private Function ToDate(ByVal v As Variant) As Variant
    Dim s() As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        ToDate = v
        Exit Function
    End If
    s = Split(Replace(Replace(Replace(CStr(v), " ", ""), "-", "."), "/", "."), ".")
    If UBound(s) < 2 Then Exit Function
    If IsNumeric(s(0)) And IsNumeric(s(1)) And IsNumeric(s(2)) Then ToDate = DateSerial(CInt(s(0)), CInt(s(1)), CInt(s(2)))
End Function

Private Function NoteFor(ByVal oldNote As String, ByVal innerNo As String, ByVal quoteNo As String) As String
    Dim w As Variant, s As String
    If innerNo <> "" And Not SameNo(innerNo, quoteNo) Then s = "파일 안 견적번호 " & innerNo
    For Each w In Split(oldNote, ";")
        If Trim$(CStr(w)) <> "" And Left$(Trim$(CStr(w)), 9) <> "파일 안 견적번호" And Left$(Trim$(CStr(w)), 3) <> "금액을" Then
            s = s & IIf(s <> "", "; ", "") & Trim$(CStr(w))
        End If
    Next w
    NoteFor = s
End Function

' 업체명·체크·직접 선택은 건드리지 않는다
Private Function UpdateRow(ByVal ws As Object, ByVal r As Long, ByVal q As Variant, ByRef changes As String) As Boolean
    Dim cSup As Long, colDate As Long, cVat As Long, cNote As Long, cNo As Long
    cSup = ColOf(ws, "공급가액"): cVat = ColOf(ws, "부가세"): colDate = ColOf(ws, "견적일자"): cNote = ColOf(ws, "비고"): cNo = ColOf(ws, "견적번호")
    If ws.Cells(r, cSup).Value <> q(4) Or ws.Cells(r, cVat).Value <> q(5) Or ws.Cells(r, colDate).Value <> q(3) Then
        UpdateRow = True
        If Len(changes) < 500 Then
            changes = changes & vbLf & "- " & CellText(ws, r, cNo) & " " & CellText(ws, r, ColOf(ws, "업체명")) & ": " & _
                Format$(ws.Cells(r, cSup).Value, "#,##0") & " > " & Format$(q(4), "#,##0") & " (" & Format$(q(3), "m/d") & ")"
        End If
        ws.Cells(r, cSup).Value = q(4)
        ws.Cells(r, cVat).Value = q(5)
        ws.Cells(r, ColOf(ws, "합계")).Value = q(6)
        ws.Cells(r, colDate).Value = q(3)
    End If
    ws.Cells(r, cNote).Value = NoteFor(CellText(ws, r, cNote), q(7), CellText(ws, r, cNo))
End Function

Private Sub AppendRow(ByVal ws As Object, ByVal nm As String, ByVal q As Variant)
    Dim last As Long, c As Long, n As Long, isF() As Boolean
    ' 마지막 줄 바로 위에 한 줄을 끼워 넣어 수식 범위가 저절로 늘어나게 하고, 마지막 줄 내용을 위로 옮긴 뒤 새 건을 적는다
    last = LastRow(ws)
    n = ColOf(ws, "검색키")
    ws.Rows(last).Insert -4121, 0
    ws.Rows(last).RowHeight = ws.Rows(last + 1).RowHeight
    ReDim isF(1 To n)
    For c = 1 To n
        isF(c) = ws.Cells(last + 1, c).HasFormula
        If isF(c) Then
            ws.Cells(last + 1, c).Copy
            ws.Cells(last, c).PasteSpecial -4123
        Else
            ws.Cells(last, c).Value = ws.Cells(last + 1, c).Value
        End If
    Next c
    Application.CutCopyMode = False
    last = last + 1
    For c = 1 To n
        If Not isF(c) Then ws.Cells(last, c).ClearContents
    Next c
    ws.Cells(last, ColOf(ws, "발행 요청")).Value = False
    ws.Cells(last, ColOf(ws, "파일명")).Value = nm
    ws.Cells(last, ColOf(ws, "견적번호")).Value = QuoteNoOf(nm)
    ws.Cells(last, ColOf(ws, "배송")).Value = IIf(InStr(nm, "퀵") > 0, "퀵", IIf(InStr(nm, "택배") > 0, "택배", "완료"))
    ws.Cells(last, ColOf(ws, "업체명")).Value = q(1)
    ws.Cells(last, ColOf(ws, "담당자")).Value = q(2)
    If q(0) Then
        ws.Cells(last, ColOf(ws, "견적일자")).Value = q(3)
        ws.Cells(last, ColOf(ws, "공급가액")).Value = q(4)
        ws.Cells(last, ColOf(ws, "부가세")).Value = q(5)
        ws.Cells(last, ColOf(ws, "합계")).Value = q(6)
        ws.Cells(last, ColOf(ws, "비고")).Value = NoteFor("", q(7), QuoteNoOf(nm))
    Else
        ws.Cells(last, ColOf(ws, "비고")).Value = "금액을 읽지 못함 - 직접 입력"
    End If
    ws.Calculate
    ws.Cells(last, ColOf(ws, "ERP 후보")).Value = Candidates(CellText(ws, last, n))
End Sub

Private Function Candidates(ByVal key As String) As String
    Dim g As Variant, r As Long, n As Long, wsC As Object
    If key = "" Then Exit Function
    Set wsC = ThisWorkbook.Worksheets("거래처목록")
    g = wsC.Range("A1:B" & wsC.Cells(wsC.Rows.Count, 1).End(xlUp).Row).Value
    For r = 2 To UBound(g, 1)
        If InStr(1, CStr(g(r, 2)), key, vbTextCompare) > 0 Then
            Candidates = Candidates & IIf(n > 0, vbLf, "") & CStr(g(r, 1))
            n = n + 1
            If n = 5 Then Exit Function
        End If
    Next r
End Function
