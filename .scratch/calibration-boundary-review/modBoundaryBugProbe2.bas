Attribute VB_Name = "modBoundaryBugProbe2"
Option Explicit
Option Private Module

' 第二批审查探针（审查结束后删除）：验证"数据单元格文本含'有效期'被误判为下一表头"
' 顺序 Bug 的漏检后果。设备有效期取 2024-06-01（早于试验结束日 2026-01-01），
' 全部走受控查询路径（modQueryAdapter.EnableControlledAdapters），
' 断言"设备有效期自动更新"问题数：受控模式下每个被收集的过期设备恰好产生 1 条
' （受控拒绝在日期比较之前，见 ApplyDeviceRefreshResult）。
' 预测（工作区新代码 / HEAD 旧代码）：
'   FakeHeaderIsolatedDevice   0 / 1   伪表头行自身也漏检
'   FakeHeaderSplitsTable      6 / 9   伪表头之后的设备行静默丢失
'   LegitSecondHeaderControl   9 / 9   真第二表头不受影响（对照组）
'   AnnotatedExpiryText        6 / 9   现实批注文本同样触发

Public Function RunBoundaryBugProbes2() As String
    Dim failures As String
    failures = vbNullString

    failures = failures & ProbeFakeHeaderIsolatedDevice()
    failures = failures & ProbeFakeHeaderSplitsTable()
    failures = failures & ProbeLegitSecondHeaderControl()
    failures = failures & ProbeAnnotatedExpiryText()

    If failures = vbNullString Then
        RunBoundaryBugProbes2 = "PASS"
    Else
        RunBoundaryBugProbes2 = "FAIL: " & failures
    End If
End Function

' 孤立伪表头：R10 数据格文本"有效期至2024-01-01"（真实过期设备）。
' 新代码把它判成下一表头：R3 扫描在 R10 截断，伪表头自身行又被行守卫排除
' （candidateCell.Row <= expiryHeaderCell.Row），且其"下行设备名判定"锚定在
' 伪表头行（无设备名称表头文本）→ 全部拒绝 → 0 条问题（漏检）。
' HEAD：固定窗口扫过 R10，按文本日期收集 → 1 条。
Private Function ProbeFakeHeaderIsolatedDevice() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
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

' 伪表头切表：R4-R9 六台过期设备 + R10 伪表头 + R11-R13 三台过期设备。
' 新代码：R3 扫描在 R10 截断（lastEquipmentRow=9 → scanLastRow=9），
' R4-R9 仍收集（6 条），R11-R13 静默丢失；伪表头自己的扫描因设备名判定
' 锚定 R10（B10="电子天平" 不是设备名称表头）而收集不到任何行。
' HEAD：固定窗口扫到 R43，9 台全部收集。
Private Function ProbeFakeHeaderSplitsTable() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long, i As Long
    expected = 6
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

' 对照组：R10 是真第二表头（设备编号/设备名称/有效期）。新旧代码都应收集 9 台。
' 证明回归只针对"数据格文本撞上宽松表头谓词"，而非堆叠表特性本身。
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

' 现实批注文本：有效期列写"已校准，有效期至2025-06-30"（过期）。
' ExtractDatesFromText 取最后一个日期 2025-06-30，年份窗内 → HEAD 按过期设备收集；
' 新代码同一文本命中宽松表头谓词（含"有效期"）→ 切断后续扫描。
Private Function ProbeAnnotatedExpiryText() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long, i As Long
    expected = 6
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

' ---- 夹具工具 ----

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

' 受控模式统计"设备有效期自动更新"问题数：
' 先开受控适配器再初始化轮次（InitializeQueryAdapters 不重置已选模式）；
' 关闭扫描诊断登记，问题集合只含设备刷新结果。
Private Function CountRefreshIssues( _
    ByVal recordWs As Worksheet, ByVal sectionEndRow As Long) As Long

    Dim issues As Collection, issue As Variant, n As Long
    Dim refreshCode As String
    refreshCode = modEmissionReportCore.DecodeUnicodeText( _
        "8BBE,5907,6709,6548,671F,81EA,52A8,66F4,65B0")
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, 1, sectionEndRow, "Report", "TEST-PROBE2", DateSerial(2026, 1, 1), False)
    For Each issue In issues
        If CStr(issue("Code")) = refreshCode Then
            n = n + 1
        End If
    Next issue
    CountRefreshIssues = n
End Function
