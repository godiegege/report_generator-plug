Attribute VB_Name = "modRound3Probes"
Option Explicit

' 审查修复验证探针（2026-09-16 第三轮）：受控适配器与合成日期，不访问真实计量系统。
'   Round3DeviceReplaceProbe —— 设备 A 替换为设备 B 后再次写回，B 不得沿用 A 的历史区间 (P1)
'   Round3IntervalAuditProbe —— 多次自动更新后，各历史区间保留各自的写回前日期、查询时间与元数据 (P2)
'   Round3ReopenProbe        —— 存盘、关闭再重新打开后，P1 与 P2 结论依然保持

Public Function Round3DeviceReplaceProbe(ByVal fixturePath As String) As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String

    On Error GoTo Failed

    If Len(Dir$(fixturePath)) > 0 Then Kill fixturePath

    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ' 设备 A：DEV-RECAL，首次查询 2024-01-01 校准，有效期 2025-12-31
    BuildProbeSheet ws, "DEV-RECAL", DateSerial(2023, 1, 1)

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-DEVICE-A", DateSerial(2025, 3, 1))
    resultText = "deviceAIssues=" & issues.Count & _
        ";deviceACell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 更换设备为设备 B：DEV-LATE-CAL（最新校准日为今天，不可追溯至 2025 年）
    ' 原有效期填写 2024-01-01
    ws.Range("A2").Value2 = "DEV-LATE-CAL"
    ws.Range("C2").Value2 = DateSerial(2024, 1, 1)

    ' 设备 B 发起写回
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-DEVICE-B-LATE", DateAdd("yyyy", 1, Date))
    resultText = resultText & ";deviceBIssues=" & issues.Count & _
        ";deviceBCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 针对较早报告（试验日期 2025-06-02）核对设备 B：
    ' 设备 B 首次校准日为今天，在 2025-06-02 未校准/已过期，必须阻断！
    ' 修复前：误复用设备 A 的 2024 校准区间，导致 earlyBBlocked=False（放行，0 错误）
    ' 修复后：清空设备 A 区间，返回 earlyBBlocked=True (Severity=2, EXPIRED_AT_TEST_DATE)
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-DEVICE-B-EARLY", DateSerial(2025, 6, 2))
    resultText = resultText & ";earlyBIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";earlyBBlocked=" & (issues(1)("Severity") = 2)
        resultText = resultText & ";earlyBExpiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";earlyBDevice=" & _
            ProbeSummaryContains(issues(1), "DEV-LATE-CAL")
    Else
        resultText = resultText & ";earlyBBlocked=False"
    End If

    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    Round3DeviceReplaceProbe = resultText
End Function

Public Function Round3DeviceChangeWithoutExpiryResetProbe(ByVal fixturePath As String) As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String

    On Error GoTo Failed

    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    BuildProbeSheet ws, "DEV-RECAL", DateSerial(2023, 1, 1)

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-DEVICE-A", DateSerial(2025, 3, 1))
    resultText = "step1_cellC2=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 用户仅将编号改为 DEV-LATE-CAL，未修改 C2（仍为 2025-12-31）
    ws.Range("A2").Value2 = "DEV-LATE-CAL"

    ' 核对 2025-06-02 报告
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-DEVICE-B-EARLY", DateSerial(2025, 6, 2))

    resultText = resultText & ";issues=" & issues.Count & _
        ";queries=" & modDeviceExpiryRefresh.GetControlledQueryCount() & _
        ";finalC2=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    If issues.Count > 0 Then
        resultText = resultText & ";blocked=" & (issues(1)("Severity") = 2)
        resultText = resultText & ";expiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";device=" & _
            ProbeSummaryContains(issues(1), "DEV-LATE-CAL")
    Else
        resultText = resultText & ";blocked=False"
    End If

    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    Round3DeviceChangeWithoutExpiryResetProbe = resultText
End Function

Public Function Round3IntervalAuditProbe(ByVal fixturePath As String) As String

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

    ' 第一次写回：2023-01-01 -> 2025-12-31 由报告 R-FIRST 写回
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-FIRST", DateSerial(2025, 3, 1))
    resultText = "firstCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 第二次写回：2025-12-31 -> 2028-12-31 由报告 R-SECOND 写回
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-SECOND", DateSerial(2027, 6, 1))
    resultText = resultText & ";secondCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 复判 1：试验结束日 2025-06-02 落在第一次区间内：
    ' 选中第一次区间，说明应包含 2023-01-01 → 2025-12-31，且注明单元格现值 2028-12-31 由 R-SECOND 写回
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-EARLY-AUDIT", DateSerial(2025, 6, 2))
    If issues.Count > 0 Then
        resultText = resultText & ";firstIntervalActual=" & CStr(issues(1)("Actual"))
        resultText = resultText & ";firstIntervalNoteCorrect=" & _
            CStr(ProbeSummaryContains(issues(1), "2023-01-01") = "True" And _
                 ProbeSummaryContains(issues(1), "2025-12-31") = "True")
        resultText = resultText & ";firstIntervalCurrentValNote=" & _
            ProbeSummaryContains(issues(1), "2028-12-31")
    End If

    ' 复判 2：试验结束日 2027-08-01 落在第二次区间内：
    ' 选中第二次区间，说明应包含 2025-12-31 → 2028-12-31（不可再显示 2023-01-01 → 2028-12-31！）
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-LATE-AUDIT", DateSerial(2027, 8, 1))
    If issues.Count > 0 Then
        resultText = resultText & ";secondIntervalActual=" & CStr(issues(1)("Actual"))
        resultText = resultText & ";secondIntervalNoOldYear=" & _
            CStr(Not CBool(ProbeSummaryContains(issues(1), "2023-01-01")))
        resultText = resultText & ";secondIntervalNoteCorrect=" & _
            CStr(ProbeSummaryContains(issues(1), "2025-12-31") = "True" And _
                 ProbeSummaryContains(issues(1), "2028-12-31") = "True")
    End If

    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    Round3IntervalAuditProbe = resultText
End Function

Public Function Round3ReopenProbe(ByVal fixturePath As String) As String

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

    ' 第一次写回：2023-01-01 -> 2025-12-31
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-FIRST", DateSerial(2025, 3, 1))

    ' 更换设备为 DEV-LATE-CAL 并写回
    ws.Range("A2").Value2 = "DEV-LATE-CAL"
    ws.Range("C2").Value2 = DateSerial(2024, 1, 1)

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-LATE", DateAdd("yyyy", 1, Date))

    ' 存盘、关闭
    wb.SaveAs Filename:=fixturePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing

    ' 重新打开
    Set wb = Workbooks.Open(fixturePath)
    Set ws = wb.Worksheets(1)

    ' 重开后复判：针对 2025-06-02，DEV-LATE-CAL 必须阻断，不得因存盘重开而找回旧设备 DEV-RECAL 的区间
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-REOPEN-CHECK", DateSerial(2025, 6, 2))
    resultText = "reopenedIssues=" & issues.Count
    If issues.Count > 0 Then
        resultText = resultText & ";reopenedBlocked=" & (issues(1)("Severity") = 2)
        resultText = resultText & ";reopenedExpiredMark=" & _
            ProbeSummaryContains(issues(1), "EXPIRED_AT_TEST_DATE")
        resultText = resultText & ";reopenedDevice=" & _
            ProbeSummaryContains(issues(1), "DEV-LATE-CAL")
    Else
        resultText = resultText & ";reopenedBlocked=False"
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
    Round3ReopenProbe = resultText
End Function

Public Function Round3SameDateReplaceProbe(ByVal fixturePath As String) As String

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim issues As Collection
    Dim resultText As String

    On Error GoTo Failed

    If Len(Dir$(fixturePath)) > 0 Then Kill fixturePath

    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    BuildProbeSheet ws, "DEV-DEVICE-A", DateSerial(2023, 1, 1)

    ' 1) 设备 A 写回未来有效期
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-FIRST", DateSerial(2025, 3, 1))
    resultText = "step1_cell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")

    ' 2) 仅换编号为 DEV-DEVICE-B，B 查询返回相同有效期
    ws.Range("A2").Value2 = "DEV-DEVICE-B"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-B-SAME", DateSerial(2025, 3, 1))
    resultText = resultText & ";step2_issues=" & issues.Count & _
        ";step2_queries=" & modDeviceExpiryRefresh.GetControlledQueryCount()

    ' 3) 下一轮未修改任何内容：预算 0ms 下核验，不得阻断且查询为 0
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    modQueryAdapter.StartRoundBudget 0
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-NEXT", DateSerial(2025, 3, 1))
    resultText = resultText & ";step3_issues=" & issues.Count & _
        ";step3_queries=" & modDeviceExpiryRefresh.GetControlledQueryCount() & _
        ";step3_blocked=" & IIf(issues.Count > 0, (issues(1)("Severity") = 2), False)

    ' 4) 存盘重开
    wb.SaveAs Filename:=fixturePath, FileFormat:=xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing

    Set wb = Workbooks.Open(fixturePath)
    Set ws = wb.Worksheets(1)

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 20, "Report", "R-REOPEN", DateSerial(2025, 3, 1))
    resultText = resultText & ";reopen_issues=" & issues.Count & _
        ";reopen_queries=" & modDeviceExpiryRefresh.GetControlledQueryCount() & _
        ";reopen_blocked=" & IIf(issues.Count > 0, (issues(1)("Severity") = 2), False)

    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    If Not wb Is Nothing Then wb.Close False
    Round3SameDateReplaceProbe = resultText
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
