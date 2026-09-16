Attribute VB_Name = "modLedgerReview"
Option Explicit

' 在隔离夹具中验证台账随布局变化后的行为；不访问真实设备服务。
Public Function ReviewLedgerScenario(ByVal scenario As String) As String
    Dim wb As Workbook, ws As Worksheet, issues As Collection
    Dim details As String
    On Error GoTo Failed
    Set wb = Workbooks.Add(xlWBATWorksheet)
    If scenario = "date1904" Then wb.Date1904 = True
    Set ws = wb.Worksheets(1)
    ws.Name = "记录单"
    ws.Range("A1:C1").Value = Array("编号", "设备名称", "有效期")
    ws.Range("A2:B2").Value = Array("DEV-LATE-CAL", "fixture-device")
    ws.Range("C2").NumberFormat = "yyyy-mm-dd"
    ws.Range("C2").Value = DateSerial(2023, 1, 1)
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "LateReport", "R-LATE", Date)
    details = "initialIssues=" & issues.Count & ";ledgerNames=" & wb.Names.Count
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    details = details & ";initialEarlyIssues=" & issues.Count
    Select Case scenario
        Case "insertrow"
            ws.Rows(2).Insert
        Case "rename"
            ws.Name = "新记录单"
        Case "hidden"
            ws.Rows(2).Hidden = True
        Case "printarea"
            ws.PageSetup.PrintArea = "$A$1:$B$20"
        Case "devicechanged"
            ws.Range("A2:B2").Value = Array("NEW-DEVICE", "replacement-device")
    End Select
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    details = details & ";nextIssues=" & issues.Count
    If issues.Count > 0 Then
        details = details & ";nextSeverity=" & issues(1)("Severity")
    End If
    details = details & ";nextLedgerNames=" & wb.Names.Count
    details = details & ";queryCount=" & modDeviceExpiryRefresh.GetControlledQueryCount()
    GoTo Cleanup
Failed:
    details = "ERROR: " & Err.Number & " " & Err.Description
Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    ReviewLedgerScenario = details
End Function
