Attribute VB_Name = "modRound2Probes"
Option Explicit

' 审查修复验证探针（2026-09-16 第二轮）：受控适配器与合成日期，不访问真实计量系统。
'   Round2RdeComponentSwap —— RDE 同一套设备换部件行后，阻断须跨"关闭再打开"保留
'   Round2MultiInterval    —— 同一单元格多次自动更新后，历次校准区间须跨重开保留

Public Function Round2RdeComponentSwap(ByVal fixturePath As String) As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String

    On Error GoTo Failed

    If Len(Dir$(fixturePath)) > 0 Then Kill fixturePath

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    BuildProbeSheet ws, "DEV-LATE-CAL-GS", DateSerial(2023, 1, 1)

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-RDE-LATE", Date, True, "RDE")
    resultText = "lateIssues=" & issues.Count

    ' 同一套设备换部件行：主机前缀不变
    ws.Range("A2").Value2 = "DEV-LATE-CAL-PN"

    wb.SaveAs Filename:=fixturePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing

    Set wb = Workbooks.Open(fixturePath)
    Set ws = wb.Worksheets(1)

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-RDE-EARLY", Date - 1, True, "RDE")
    resultText = resultText & ";reopenedIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";blocking=" & issues(1)("Severity")
        resultText = resultText & ";expiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";currentNumber=" & _
            ProbeSummaryContains(issues(1), "DEV-LATE-CAL-PN")
    End If
    resultText = resultText & ";reopenedQueries=" & _
        modDeviceExpiryRefresh.GetControlledQueryCount()
    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    Round2RdeComponentSwap = resultText
End Function

Public Function Round2MultiInterval(ByVal fixturePath As String) As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String

    On Error GoTo Failed

    If Len(Dir$(fixturePath)) > 0 Then Kill fixturePath

    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    BuildProbeSheet ws, "DEV-RECAL", DateSerial(2023, 1, 1)

    ' 第一段区间：2024-01-01 校准，有效期 2025-12-31
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-FIRST", DateSerial(2025, 3, 1))
    resultText = "firstIssues=" & issues.Count & _
        ";firstCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 第二段区间：2026-03-01 重新校准，有效期 2028-12-31
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-SECOND", DateSerial(2027, 6, 1))
    resultText = resultText & ";secondIssues=" & issues.Count & _
        ";secondCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    wb.SaveAs Filename:=fixturePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing

    Set wb = Workbooks.Open(fixturePath)
    Set ws = wb.Worksheets(1)

    ' 重开后复判：试验结束日落在第一段区间内，不得阻断
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-MIDDLE", DateSerial(2025, 6, 2))
    resultText = resultText & ";middleIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";middleBlocking=" & issues(1)("Severity")
        resultText = resultText & ";middleExpiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";middleNamesFirst=" & _
            ProbeSummaryContains(issues(1), "R-FIRST")
    End If

    ' 重开后复判：试验结束日落在两段区间的空档里，仍须阻断
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-GAP", DateSerial(2026, 1, 15))
    resultText = resultText & ";gapIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";gapBlocking=" & issues(1)("Severity")
        resultText = resultText & ";gapExpiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
    End If
    resultText = resultText & ";reopenedQueries=" & _
        modDeviceExpiryRefresh.GetControlledQueryCount()
    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    Round2MultiInterval = resultText
End Function

Private Sub BuildProbeSheet( _
    ByVal ws As Worksheet, _
    ByVal deviceNumberValue As String, _
    ByVal expiryDate As Date)

    ws.Name = "记录单"
    ws.Range("A1:C1").Value = Array("编号", "设备名称", "有效期")
    ws.Range("A2:B2").Value = Array(deviceNumberValue, "fixture-device")
    ws.Range("C2").NumberFormat = "yyyy-mm-dd"
    ws.Range("C2").Value = expiryDate
End Sub

Private Function ProbeSummaryContains( _
    ByVal issue As Object, _
    ByVal needleText As String) As String

    ProbeSummaryContains = CStr( _
        InStr(1, CStr(issue("Summary")), needleText, vbTextCompare) > 0)
End Function
