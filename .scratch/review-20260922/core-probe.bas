' 本轮审查用的隔离夹具；只追加到临时工作簿中的核心模块。
Public Function ReviewNamelessBoundary(ByVal scenario As String) As String
    Dim fixture As Workbook, ws As Worksheet, resultWs As Worksheet
    Dim issues As Collection, issue As Variant, header As Variant
    Dim seen As Object, suspects As Object, parsed As Object
    Dim scanLastRow As Long, scanLastCol As Long, truncated As Boolean
    Dim timedOut As Boolean, warningAdded As Boolean, refreshBlocked As Long
    Dim outputRow As Long, issueCount As Long, dateCount As Long, expiredCount As Long
    Dim issueLog As String, failureText As String
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = "记录单"
    ws.PageSetup.PrintArea = "$A$1:$P$90"
    ws.Range("A3").Value2 = "编号"
    ws.Range("B3").Value2 = "设备名称"
    ws.Range("C3").Value2 = "有效期"
    ws.Range("B4").Value2 = "正常设备"
    ws.Range("C4").NumberFormat = "yyyy-mm-dd"
    ws.Range("C4").Value = DateSerial(2027, 1, 1)
    ws.Range("C5").NumberFormat = "@"
    ws.Range("C5").Value2 = "有效期至2024-01-01"
    If scenario = "plain-date" Then ws.Range("C5").Value2 = "2024-01-01"
    If scenario = "named-date" Then ws.Range("B5").Value2 = "文本日期设备"
    If scenario = "annotation" Then ws.Range("C5").Value2 = "有效期见证书"
    ws.Range("B6").Value2 = "过期设备"
    ws.Range("C6").NumberFormat = "yyyy-mm-dd"
    ws.Range("C6").Value = DateSerial(2024, 6, 1)
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modDeviceExpiryRefresh.ResolveCalibrationScanWindow ws, ws.Range("C3"), _
        90, 16, scanLastRow, scanLastCol, truncated, timedOut
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 90, "Report", "TEST-REVIEW", DateSerial(2026, 1, 1))
    For Each issue In issues
        If CLng(issue("Severity")) = 2 Then refreshBlocked = refreshBlocked + 1
    Next issue
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set resultWs = PrepareProofreadingSheet(fixture)
    Set seen = CreateObject("Scripting.Dictionary")
    Set suspects = CreateObject("Scripting.Dictionary")
    Set parsed = CreateObject("Scripting.Dictionary")
    outputRow = 5
    For Each header In Array("C3", "C5")
        ScanCalibrationDatesFromHeader ws, ws.Range(CStr(header)), _
            1, 90, True, DateSerial(2026, 1, 1), "Report", "TEST-REVIEW", _
            seen, dateCount, expiredCount, suspects, parsed, 16, warningAdded, _
            timedOut, resultWs, outputRow, issueLog, issueCount
    Next header
    ReviewNamelessBoundary = "lastRow=" & CStr(scanLastRow) & _
        ";truncated=" & CStr(truncated) & ";timedOut=" & CStr(timedOut) & _
        ";refreshBlocked=" & CStr(refreshBlocked) & ";dates=" & CStr(dateCount) & _
        ";expired=" & CStr(expiredCount)
    fixture.Close SaveChanges:=False
    Exit Function
Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    ReviewNamelessBoundary = "ERROR: " & failureText
End Function
