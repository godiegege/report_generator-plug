Attribute VB_Name = "modBoundaryBugProbe3"
Option Explicit
Option Private Module

' 第三批审查探针（审查结束后删除）：与第二批相同的四组夹具，但断言"正确行为"——
' 伪表头行自身与其后的设备都必须被收集。用于验证修复副本
' （fixed-modules/modDeviceExpiryRefresh.bas，候选判定先于表头判定）。
' 预期（修复后代码）：Isolated=1, Splits=10, Control=9, Annotated=10。
' 注意 Splits/Annotated 是 10 而非 9：伪表头行 DEV-FAKE 在 R3 表头锚定下本身就是
' 一台合法过期设备（B10 设备名有效），正确行为 = 6+1+3 全部收集，无重复
' （伪表头自身扫描被行守卫 + 共享 seenDateCells 排除）。

Public Function RunBoundaryBugProbes3() As String
    Dim failures As String
    failures = vbNullString

    failures = failures & ProbeFakeHeaderIsolatedDevice()
    failures = failures & ProbeFakeHeaderSplitsTable()
    failures = failures & ProbeLegitSecondHeaderControl()
    failures = failures & ProbeAnnotatedExpiryText()

    If failures = vbNullString Then
        RunBoundaryBugProbes3 = "PASS"
    Else
        RunBoundaryBugProbes3 = "FAIL: " & failures
    End If
End Function

Private Function ProbeFakeHeaderIsolatedDevice() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 1
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteTextExpiryRow recordWs, 10, "DEV-FAKE", "有效期至2024-01-01"
    actual = CountRefreshIssues(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeFakeHeaderIsolatedDevice = "FakeHeaderIsolatedDevice=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeFakeHeaderIsolatedDevice = "FakeHeaderIsolatedDevice=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

Private Function ProbeFakeHeaderSplitsTable() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long, i As Long
    expected = 10
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    For i = 4 To 9
        WriteExpiredDeviceRow recordWs, i, "DEV-" & Format$(i, "00")
    Next i
    WriteTextExpiryRow recordWs, 10, "DEV-FAKE", "有效期至2024-01-01"
    For i = 11 To 13
        WriteExpiredDeviceRow recordWs, i, "DEV-" & Format$(i, "00")
    Next i
    actual = CountRefreshIssues(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeFakeHeaderSplitsTable = "FakeHeaderSplitsTable=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeFakeHeaderSplitsTable = "FakeHeaderSplitsTable=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

Private Function ProbeLegitSecondHeaderControl() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long, i As Long
    expected = 9
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    For i = 4 To 9
        WriteExpiredDeviceRow recordWs, i, "DEV-" & Format$(i, "00")
    Next i
    WriteBaseTable recordWs, 10
    For i = 11 To 13
        WriteExpiredDeviceRow recordWs, i, "DEV-" & Format$(i, "00")
    Next i
    actual = CountRefreshIssues(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeLegitSecondHeaderControl = "LegitSecondHeaderControl=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeLegitSecondHeaderControl = "LegitSecondHeaderControl=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

Private Function ProbeAnnotatedExpiryText() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long, i As Long
    expected = 10
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    For i = 4 To 9
        WriteExpiredDeviceRow recordWs, i, "DEV-" & Format$(i, "00")
    Next i
    WriteTextExpiryRow recordWs, 10, "DEV-FAKE", "已校准，有效期至2025-06-30"
    For i = 11 To 13
        WriteExpiredDeviceRow recordWs, i, "DEV-" & Format$(i, "00")
    Next i
    actual = CountRefreshIssues(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeAnnotatedExpiryText = "AnnotatedExpiryText=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeAnnotatedExpiryText = "AnnotatedExpiryText=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' ---- 夹具工具（与第二批一致） ----

Private Sub WriteBaseTable(ByVal ws As Worksheet, ByVal headerRow As Long)
    ws.Cells(headerRow, 1).Value2 = "设备编号"
    ws.Cells(headerRow, 2).Value2 = "设备名称"
    ws.Cells(headerRow, 3).Value2 = "有效期"
End Sub

Private Sub WriteExpiredDeviceRow( _
    ByVal ws As Worksheet, ByVal deviceRow As Long, ByVal deviceNumber As String)
    ws.Cells(deviceRow, 1).Value2 = deviceNumber
    ws.Cells(deviceRow, 2).Value2 = "电子天平"
    ws.Cells(deviceRow, 3).NumberFormat = "yyyy-mm-dd"
    ws.Cells(deviceRow, 3).Value = DateSerial(2024, 6, 1)
End Sub

Private Sub WriteTextExpiryRow( _
    ByVal ws As Worksheet, ByVal deviceRow As Long, _
    ByVal deviceNumber As String, ByVal expiryText As String)
    ws.Cells(deviceRow, 1).Value2 = deviceNumber
    ws.Cells(deviceRow, 2).Value2 = "电子天平"
    ws.Cells(deviceRow, 3).NumberFormat = "@"
    ws.Cells(deviceRow, 3).Value2 = expiryText
End Sub

Private Function CountRefreshIssues( _
    ByVal recordWs As Worksheet, ByVal sectionEndRow As Long) As Long

    Dim issues As Collection, issue As Variant, n As Long
    Dim refreshCode As String
    refreshCode = modEmissionReportCore.DecodeUnicodeText( _
        "8BBE,5907,6709,6548,671F,81EA,52A8,66F4,65B0")
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, 1, sectionEndRow, "Report", "TEST-PROBE3", DateSerial(2026, 1, 1), False)
    For Each issue In issues
        If CStr(issue("Code")) = refreshCode Then
            n = n + 1
        End If
    Next issue
    CountRefreshIssues = n
End Function
