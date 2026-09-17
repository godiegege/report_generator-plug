Attribute VB_Name = "modE8D2Probe"
Option Explicit

' E8D2 失败诊断探针：复现补例三步，转储每步的单元格状态、
' 扫描解析结果、查询计数与校对结果行，定位第二次查询的真实触发路径。

Public Function RunE8D2Probe() As String
    Dim log As String
    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim resultWs As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim refreshBlocked As Boolean
    Dim expectedDate As Date
    Dim scanDate As Date
    Dim parsedOk As Boolean
    Dim parsedDate As Date

    log = "PROBE"

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range("A1").Value2 = "设备编号"
    recordWs.Range("B1").Value2 = "设备名称"
    recordWs.Range("C1").Value2 = "有效期"
    recordWs.Range("A2").Value2 = "DEV-DEVICE-A"
    recordWs.Range("B2").Value2 = "电子天平"
    recordWs.Range("C2").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C2").Value = DateSerial(2023, 1, 1)
    recordWs.Range("C2").Value = "'2023-01-01"
    wb.Worksheets.Add(After:=recordWs).Name = "Report"
    Set resultWs = ProbeResultSheet(wb)

    log = log & "|S0 " & ProbeCellState(recordWs.Range("C2"))
    parsedOk = modEmissionReportCore.TryParseCalibrationExpiryValue( _
        recordWs.Range("C2").Value2, parsedDate)
    log = log & "|S0parse ok=" & CStr(parsedOk) & " d=" & Format$(parsedDate, "yyyy-mm-dd")
    If modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        recordWs, recordWs.Range("C1"), recordWs.Range("C2"), scanDate) Then
        log = log & "|S0scan d=" & Format$(scanDate, "yyyy-mm-dd")
    Else
        log = log & "|S0scan FAIL"
    End If

    ProbePrepareRound outputRow, issueLog, issueCount
    refreshBlocked = ProbeRunRefresh(recordWs, resultWs, "R-MTEXT-A", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    log = log & "|R1 blocked=" & CStr(refreshBlocked) & _
        " q=" & CStr(modDeviceExpiryRefresh.GetControlledQueryCount()) & _
        " issues=" & CStr(issueCount)
    log = log & "|R1log " & ProbeTrim(issueLog)
    log = log & "|R1rows " & ProbeResultRows(resultWs, outputRow)
    log = log & "|R1cell " & ProbeCellState(recordWs.Range("C2"))
    expectedDate = recordWs.Range("C2").Value
    log = log & "|R1value " & Format$(expectedDate, "yyyy-mm-dd")

    recordWs.Range("A2").Value2 = "DEV-DEVICE-B"
    recordWs.Range("C2").Value = "'" & Format$(expectedDate, "yyyy-mm-dd")

    log = log & "|S2 " & ProbeCellState(recordWs.Range("C2"))
    parsedOk = modEmissionReportCore.TryParseCalibrationExpiryValue( _
        recordWs.Range("C2").Value2, parsedDate)
    log = log & "|S2parse ok=" & CStr(parsedOk) & " d=" & Format$(parsedDate, "yyyy-mm-dd")
    If modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        recordWs, recordWs.Range("C1"), recordWs.Range("C2"), scanDate) Then
        log = log & "|S2scan d=" & Format$(scanDate, "yyyy-mm-dd")
    Else
        log = log & "|S2scan FAIL"
    End If

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    refreshBlocked = ProbeRunRefresh(recordWs, resultWs, "R-MTEXT-B", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    log = log & "|R2 blocked=" & CStr(refreshBlocked) & _
        " q=" & CStr(modDeviceExpiryRefresh.GetControlledQueryCount()) & _
        " issues=" & CStr(issueCount)
    log = log & "|R2log " & ProbeTrim(issueLog)
    log = log & "|R2rows " & ProbeResultRows(resultWs, outputRow)
    log = log & "|R2cell " & ProbeCellState(recordWs.Range("C2"))

    wb.Close SaveChanges:=False
    RunE8D2Probe = log
End Function

Private Function ProbeRunRefresh( _
    ByVal recordWs As Worksheet, _
    ByVal resultWs As Worksheet, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long) As Boolean

    ProbeRunRefresh = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordWs, 1, 20, "Report", reportNumber, reportTestEnd, _
        resultWs, outputRow, issueLog, issueCount)
End Function

Private Sub ProbePrepareRound( _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    outputRow = 5
    issueLog = vbNullString
    issueCount = 0
End Sub

Private Function ProbeResultSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets("校对结果")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "校对结果"
    End If
    ws.Cells.Clear
    ws.Range("A1:J1").Value = Array( _
        "报告表", "报告编号", "项目", "位置", "设备编号", _
        "严重程度", "说明", "原日期", "新日期", "状态详情")
    Set ProbeResultSheet = ws
End Function

Private Function ProbeCellState(ByVal cell As Range) As String
    On Error GoTo Failed
    ProbeCellState = "V2=[" & CStr(cell.Value2) & "]" & _
        " VT=" & CStr(VarType(cell.Value2)) & _
        " NF=[" & CStr(cell.NumberFormat) & "]" & _
        " PC=[" & CStr(cell.PrefixCharacter) & "]" & _
        " TXT=[" & cell.Text & "]"
    Exit Function
Failed:
    ProbeCellState = "CELLERR"
End Function

Private Function ProbeResultRows( _
    ByVal resultWs As Worksheet, _
    ByVal outputRow As Long) As String

    Dim r As Long
    Dim c As Long
    Dim parts As String

    For r = 5 To outputRow - 1
        For c = 3 To 10
            parts = parts & "[" & CStr(resultWs.Cells(r, c).Value2) & "]"
        Next c
        parts = parts & " ; "
    Next r
    ProbeResultRows = parts
End Function

Private Function ProbeTrim(ByVal issueLog As String) As String
    Dim s As String
    s = Replace(Replace(issueLog, vbCr, "/"), vbLf, "/")
    If Len(s) > 220 Then s = Right$(s, 220)
    ProbeTrim = s
End Function
