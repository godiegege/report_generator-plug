Attribute VB_Name = "modBoundaryBugProbe"
Option Explicit
Option Private Module

' 临时审查探针（审查结束后删除）：针对 ResolveCalibrationScanWindow 的边界语义，
' 通过自动更新路径（ExecuteDeviceExpiryRefresh）统计 CALIBRATION_SCAN_WINDOW_TRUNCATED
' 警告数做断言。设备有效期一律取 2027-01-01（晚于试验结束日 2026-01-01），
' 设备不会进入查询流程，探针离线可跑。

Public Function RunBoundaryBugProbes() As String
    Dim failures As String
    failures = vbNullString

    failures = failures & ProbeInWindowEdge()
    failures = failures & ProbeOutOfWindowEdge()
    failures = failures & ProbeDeviceBesideNextHeader()
    failures = failures & ProbeMisalignedNextHeader()
    failures = failures & ProbeMergedHeaderAndCell()
    failures = failures & ProbeHeaderAtSectionEnd()
    failures = failures & ProbeHiddenRowDevice()
    failures = failures & ProbeStackedSameColumnTables()

    If failures = vbNullString Then
        RunBoundaryBugProbes = "PASS"
    Else
        RunBoundaryBugProbes = "FAIL: " & failures
    End If
End Function

' 窗口内最后一行（表头+40）的设备不得触发截断警告
Private Function ProbeInWindowEdge() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteDeviceRow recordWs, 43, "DEV-40", DateSerial(2027, 1, 1)
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeInWindowEdge = "InWindowEdge=" & CStr(actual) & "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeInWindowEdge = "InWindowEdge=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 表头+41 行的设备必须触发截断警告（恰好一行之差）
Private Function ProbeOutOfWindowEdge() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 1
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteDeviceRow recordWs, 44, "DEV-41", DateSerial(2027, 1, 1)
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeOutOfWindowEdge = "OutOfWindowEdge=" & CStr(actual) & "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeOutOfWindowEdge = "OutOfWindowEdge=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 紧贴下一表头前一行（R44，表头在 R45）的设备仍属前表，必须提示
Private Function ProbeDeviceBesideNextHeader() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 1
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteDeviceRow recordWs, 40, "DEV-A", DateSerial(2027, 1, 1)
    WriteDeviceRow recordWs, 41, "DEV-B", DateSerial(2027, 1, 1)
    WriteDeviceRow recordWs, 42, "DEV-C", DateSerial(2027, 1, 1)
    WriteDeviceRow recordWs, 43, "DEV-D", DateSerial(2027, 1, 1)
    WriteDeviceRow recordWs, 44, "DEV-E", DateSerial(2027, 1, 1)
    WriteBaseTable recordWs, 45
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeDeviceBesideNextHeader = "DeviceBesideNextHeader=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeDeviceBesideNextHeader = "DeviceBesideNextHeader=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 下一张表的有效期表头错位到 D 列（前表表头列带之外）：前表不得误报，
' 后表由自己的表头扫描覆盖，也不得误报
Private Function ProbeMisalignedNextHeader() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteDeviceRow recordWs, 4, "DEV-1", DateSerial(2027, 1, 1)
    ' 第二张表：编号 A45、名称 B45、有效期 D45（错位一列）
    recordWs.Range("A45").Value2 = "设备编号"
    recordWs.Range("B45").Value2 = "设备名称"
    recordWs.Range("D45").Value2 = "有效期"
    recordWs.Range("A46").Value2 = "DEV-2"
    recordWs.Range("B46").Value2 = "电子天平"
    recordWs.Range("D46").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("D46").Value = DateSerial(2027, 1, 1)
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeMisalignedNextHeader = "MisalignedNextHeader=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeMisalignedNextHeader = "MisalignedNextHeader=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 合并表头（C3:D3）+ 合并数据格（C30:D30）：按首格去重，不得误报也不得重复计数
Private Function ProbeMergedHeaderAndCell() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    recordWs.Range("A3").Value2 = "设备编号"
    recordWs.Range("B3").Value2 = "设备名称"
    recordWs.Range("C3:D3").Merge
    recordWs.Range("C3").Value2 = "有效期"
    recordWs.Range("A4").Value2 = "DEV-M1"
    recordWs.Range("B4").Value2 = "电子天平"
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2027, 1, 1)
    recordWs.Range("A30").Value2 = "DEV-M2"
    recordWs.Range("B30").Value2 = "电子天平"
    recordWs.Range("C30:D30").Merge
    recordWs.Range("C30").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C30").Value = DateSerial(2027, 1, 1)
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeMergedHeaderAndCell = "MergedHeaderAndCell=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeMergedHeaderAndCell = "MergedHeaderAndCell=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 表头就在区段末行（下方无数据行）：不得崩溃、不得误报
Private Function ProbeHeaderAtSectionEnd() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 90
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeHeaderAtSectionEnd = "HeaderAtSectionEnd=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeHeaderAtSectionEnd = "HeaderAtSectionEnd=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 隐藏行里的设备（窗口外位置）：不得造成窗口警告
Private Function ProbeHiddenRowDevice() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteDeviceRow recordWs, 50, "DEV-H", DateSerial(2027, 1, 1)
    recordWs.Rows(50).Hidden = True
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeHiddenRowDevice = "HiddenRowDevice=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeHiddenRowDevice = "HiddenRowDevice=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' 同列堆叠两张表：第二张表的设备（R50）归第二张表，前表不得把它算成遗漏
Private Function ProbeStackedSameColumnTables() As String
    Dim fixture As Workbook, recordWs As Worksheet
    Dim actual As Long, expected As Long
    expected = 0
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    WriteBaseTable recordWs, 3
    WriteDeviceRow recordWs, 10, "DEV-T1", DateSerial(2027, 1, 1)
    WriteBaseTable recordWs, 45
    WriteDeviceRow recordWs, 50, "DEV-T2", DateSerial(2027, 1, 1)
    actual = CountTruncationWarnings(recordWs, 90)
    fixture.Close SaveChanges:=False
    If actual <> expected Then
        ProbeStackedSameColumnTables = "StackedSameColumnTables=" & CStr(actual) & _
            "(expect " & CStr(expected) & "); "
    End If
    Exit Function
Failed:
    ProbeStackedSameColumnTables = "StackedSameColumnTables=ERROR " & CStr(Err.Number) & "; "
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
End Function

' ---- 夹具工具 ----

Private Sub WriteBaseTable(ByVal ws As Worksheet, ByVal headerRow As Long)
    ws.Cells(headerRow, 1).Value2 = "设备编号"
    ws.Cells(headerRow, 2).Value2 = "设备名称"
    ws.Cells(headerRow, 3).Value2 = "有效期"
End Sub

Private Sub WriteDeviceRow( _
    ByVal ws As Worksheet, ByVal deviceRow As Long, _
    ByVal deviceNumber As String, ByVal expiryDate As Date)
    ws.Cells(deviceRow, 1).Value2 = deviceNumber
    ws.Cells(deviceRow, 2).Value2 = "电子天平"
    ws.Cells(deviceRow, 3).NumberFormat = "yyyy-mm-dd"
    ws.Cells(deviceRow, 3).Value = expiryDate
End Sub

Private Function CountTruncationWarnings( _
    ByVal recordWs As Worksheet, ByVal sectionEndRow As Long) As Long

    Dim issues As Collection, issue As Variant, n As Long
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, 1, sectionEndRow, "Report", "TEST-PROBE", DateSerial(2026, 1, 1))
    For Each issue In issues
        If CStr(issue("Code")) = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then
            n = n + 1
        End If
    Next issue
    CountTruncationWarnings = n
End Function
