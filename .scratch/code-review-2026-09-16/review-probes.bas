Attribute VB_Name = "modReviewProbes"
Option Explicit

' 跨轮校对探针：所有设备和日期均为受控夹具。
Public Function ReviewCrossRoundExpiry() As String
    Dim wb As Workbook, ws As Worksheet, issues As Collection
    Dim resultText As String
    On Error GoTo Failed
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1:C1").Value = Array("编号", "设备名称", "有效期")
    ws.Range("A2:B2").Value = Array("DEV-LATE-CAL", "fixture-device")
    ws.Range("C2").NumberFormat = "yyyy-mm-dd"
    ws.Range("C2").Value = DateSerial(2023, 1, 1)
    modQueryAdapter.EnableControlledAdapters
    modQueryAdapter.BeginControlledWritebackFixture
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "LateReport", "R-LATE", Date)
    resultText = "lateIssues=" & issues.Count
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    resultText = resultText & ";earlyFirstIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";earlyFirstSeverity=" & issues(1)("Severity")
    End If
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    resultText = resultText & ";earlyNextIssues=" & issues.Count
    resultText = resultText & ";nextRoundQueries=" & _
        modDeviceExpiryRefresh.GetControlledQueryCount()
    resultText = resultText & ";cell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")
    GoTo Cleanup
Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description
Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    ReviewCrossRoundExpiry = resultText
End Function
