' 审查专用：仅追加到临时工作簿的核心模块，不导入业务工作簿。
Public Function ReviewIncompleteParallelTable() As String
    Dim fixture As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim item As Variant
    Dim blocking As Long
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Range("A1:F1").Value = Array("设备编号", "设备名称", "有效期", _
        "", "设备名称", "有效期")
    ws.Range("A2:F2").Value = Array("DEV-001", "左设备", "", _
        "", "右设备", "")
    ws.Range("C2,F2").NumberFormat = "yyyy-mm-dd"
    ws.Range("C2,F2").Value = DateSerial(2020, 1, 1)
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 2, "RDE", "TEST", DateSerial(2024, 6, 15))
    For Each item In issues
        If CLng(item("Severity")) = 2 Then blocking = blocking + 1
    Next item
    ReviewIncompleteParallelTable = "right_date=" & Format$(ws.Range("F2").Value, _
        "yyyy-mm-dd") & "; queries=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount()) & "; blocking=" & CStr(blocking)
    GoTo Cleanup
Failed:
    ReviewIncompleteParallelTable = "ERROR: " & CStr(Err.Number) & " - " & Err.Description
Cleanup:
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close False
    modQueryAdapter.EnableRealAdapters
End Function

Public Function ReviewUnhideRowCache() As String
    Dim fixture As Workbook
    Dim reportWs As Worksheet
    Dim recordWs As Worksheet
    Dim settingsWs As Worksheet
    Dim issueLog As String
    Dim issueCount As Long
    Dim firstErrors As Long
    Dim needsRefresh As Boolean
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set reportWs = fixture.Worksheets(1)
    reportWs.Name = "RDE"
    reportWs.Range("B1").Value2 = "TEST-001"
    reportWs.Range("A2:B2").Value = Array("VIN", "LS5A2DME5TA200024")
    reportWs.Range("C113").NumberFormat = "yyyy-mm-dd"
    reportWs.Range("C113").Value = DateSerial(2024, 6, 15)
    Set recordWs = fixture.Worksheets.Add(After:=reportWs)
    recordWs.Name = U("65B0,8BB0,5F55,5355")
    recordWs.Range("A1").Value2 = "RDE" & U("8BB0,5F55,5355")
    recordWs.Range("A2:B2").Value = reportWs.Range("A2:B2").Value
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Range("A4:B4").Value = Array("VALID-DEVICE", "有效设备")
    recordWs.Range("A5:B5").Value = Array("DEV-QUERY-FAIL", "过期设备")
    recordWs.Range("C4:C5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2027, 1, 1)
    recordWs.Range("C5").Value = DateSerial(2020, 1, 1)
    recordWs.Rows(5).Hidden = True
    Set settingsWs = fixture.Worksheets.Add(After:=recordWs)
    settingsWs.Name = SETTINGS_SHEET
    settingsWs.Range("A13").Value2 = "RDE"
    settingsWs.Range("D13").Value2 = "'RDE'!B1"
    modQueryAdapter.EnableControlledAdapters
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    firstErrors = CountProofreadingErrors(fixture)
    recordWs.Rows(5).Hidden = False
    needsRefresh = IsReportProofreadingRequired(fixture, vbNullString)
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    ReviewUnhideRowCache = "initial_errors=" & CStr(firstErrors) & _
        "; refresh_required=" & CStr(needsRefresh) & "; cached_errors=" & _
        CStr(CountProofreadingErrors(fixture))
    MarkReportContentChanged fixture, recordWs
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    ReviewUnhideRowCache = ReviewUnhideRowCache & "; forced_errors=" & _
        CStr(CountProofreadingErrors(fixture))
    GoTo Cleanup
Failed:
    ReviewUnhideRowCache = "ERROR: " & CStr(Err.Number) & " - " & Err.Description
Cleanup:
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close False
    modQueryAdapter.EnableRealAdapters
End Function
