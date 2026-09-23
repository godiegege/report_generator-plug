Attribute VB_Name = "modRound4DiagProbe"
Option Explicit

' 第四轮审查探针：验证自动更新路径截断警告的诊断串带实际边界值（议题 02 L53）。
' 夹具：C3 表头，B 列设备名齐全，C4 与 C50 各一台过期设备（编号留空避免外部查询）。
' 设备末行 50 > 表头行 3 + DOWN_ROWS(40) = 43，触发截断；断言 Actual 含
' HEADER=C3 与 SCAN_LAST_ROW=43（实际窗口末行），不再是裸常量串。
Public Function RunRound4DiagnosticProbe() As String
    Dim fixture As Workbook
    Dim recordWs As Worksheet
    Dim issues As Collection
    Dim issue As Variant
    Dim actualText As String
    Dim warningCount As Long
    Dim failureText As String

    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Range("B4").Value2 = "电子天平"
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2024, 6, 1)
    recordWs.Range("B50").Value2 = "电子天平"
    recordWs.Range("C50").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C50").Value = DateSerial(2024, 6, 1)

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, 1, 90, "Report", "TEST-DIAG", DateSerial(2026, 1, 1))
    For Each issue In issues
        If CStr(issue("Code")) = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then
            warningCount = warningCount + 1
            actualText = CStr(issue("Actual"))
        End If
    Next issue

    If warningCount <> 1 Then Err.Raise vbObjectError + 513, , _
        "截断警告数错误：" & warningCount
    If InStr(1, actualText, "HEADER=C3", vbTextCompare) = 0 Then _
        Err.Raise vbObjectError + 514, , "诊断串缺表头地址：" & actualText
    If InStr(1, actualText, "SCAN_LAST_ROW=43", vbTextCompare) = 0 Then _
        Err.Raise vbObjectError + 515, , "诊断串缺实际窗口末行：" & actualText

    fixture.Close SaveChanges:=False
    RunRound4DiagnosticProbe = "PASS"
    Exit Function
Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunRound4DiagnosticProbe = "FAIL: " & failureText
End Function
