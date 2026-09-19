Attribute VB_Name = "modFixProbes"
Option Explicit

' 审查修复验证探针（2026-09-16）：全部使用受控适配器与合成日期，不访问真实计量系统。
'   FixCrossRoundExpiry  —— 共享记录单的阻断结论必须在下一轮校对中保留
'   FixReopenExpiry      —— 同一结论必须在关闭并重新打开工作簿后仍然保留

Public Function FixCrossRoundExpiry() As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String

    On Error GoTo Failed

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    BuildProbeRecordSheet ws

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "LateReport", "R-LATE", Date)
    resultText = "lateIssues=" & issues.Count

    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    resultText = resultText & ";earlyFirstIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";earlyFirstSeverity=" & issues(1)("Severity")
    End If

    ' 下一轮：轮次状态清空，单元格里已是新有效期
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    resultText = resultText & ";earlyNextIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";earlyNextSeverity=" & issues(1)("Severity")
        resultText = resultText & ";earlyNextExpiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";earlyNextNamesLate=" & _
            ProbeSummaryContains(issues(1), "R-LATE")
    End If
    resultText = resultText & ";nextRoundQueries=" & _
        modDeviceExpiryRefresh.GetControlledQueryCount()

    ' 人工改过有效期之后台账失效，不得再按旧依据阻断
    ws.Range("C2").Value = DateSerial(2030, 1, 1)
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    resultText = resultText & ";afterManualEditIssues=" & issues.Count
    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    FixCrossRoundExpiry = resultText
End Function

Public Function FixReopenExpiry(ByVal fixturePath As String) As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String
    Dim writtenCellText As String
    Dim reopenedCellText As String

    On Error GoTo Failed

    If Len(Dir$(fixturePath)) > 0 Then Kill fixturePath

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    BuildProbeRecordSheet ws

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "LateReport", "R-LATE", Date)
    resultText = "lateIssues=" & issues.Count
    writtenCellText = Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    wb.SaveAs Filename:=fixturePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing

    Set wb = Workbooks.Open(fixturePath)
    Set ws = wb.Worksheets(1)
    reopenedCellText = Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    resultText = resultText & ";reopenedEarlyIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";reopenedEarlySeverity=" & issues(1)("Severity")
        resultText = resultText & ";reopenedExpiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";reopenedNamesLate=" & _
            ProbeSummaryContains(issues(1), "R-LATE")
    End If
    ' 2026-09-18 审查修复：结果字段改为相对断言形式。写回值恒为「今天 + 1 年」，
    ' 绝对日期会随运行日漂移，写进入库结果 JSON 必然每天脏树；断言本身只需要
    ' 「重开后单元格与写回值一致」。绝对日期放在 '|' 之后，由门禁脚本只打屏、
    ' 不登记进 JSON。
    resultText = resultText & ";writtenCell==reopenedCell=" & _
        CStr(writtenCellText = reopenedCellText)
    resultText = resultText & ";reopenedQueries=" & _
        modDeviceExpiryRefresh.GetControlledQueryCount()
    resultText = resultText & "|writtenCell=" & writtenCellText & _
        ";reopenedCell=" & reopenedCellText
    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    FixReopenExpiry = resultText
End Function

Private Sub BuildProbeRecordSheet(ByVal ws As Worksheet)
    ws.Name = "记录单"
    ws.Range("A1:C1").Value = Array("编号", "设备名称", "有效期")
    ws.Range("A2:B2").Value = Array("DEV-LATE-CAL", "fixture-device")
    ws.Range("C2").NumberFormat = "yyyy-mm-dd"
    ws.Range("C2").Value = DateSerial(2023, 1, 1)
End Sub

Private Function ProbeSummaryContains( _
    ByVal issue As Object, _
    ByVal needleText As String) As String

    ProbeSummaryContains = CStr( _
        InStr(1, CStr(issue("Summary")), needleText, vbTextCompare) > 0)
End Function
