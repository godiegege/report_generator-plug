Attribute VB_Name = "modNoteFixtureProbe"
Option Explicit

' 审查复核探针：只驱动有效期校验的区段级公开入口，测量附注夹具在校验路径上的
' 阻断数与阻断位置。自动更新路径已由 modReviewFindingProbe 覆盖。
Public Function RunNoteFixtureValidationProbe() As String
    Dim fixture As Workbook, ws As Worksheet, resultWs As Worksheet
    Dim r As Long, outputRow As Long, issueCount As Long, issueLog As String
    Dim blocked As Long, warnings As Long, locations As String
    Dim failureText As String

    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = "记录单"
    ws.PageSetup.PrintArea = "$A$1:$P$90"
    ws.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    For r = 4 To 13
        ws.Cells(r, 2).Value2 = "电子天平"
        If r <> 10 Then
            ws.Cells(r, 3).NumberFormat = "yyyy-mm-dd"
            ws.Cells(r, 3).Value = DateSerial(2024, 6, 1)
        End If
    Next r
    ws.Range("C10").NumberFormat = "@"
    ws.Range("C10").Value2 = "有效期见附页"

    Set resultWs = fixture.Worksheets.Add
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    outputRow = 5
    modEmissionReportCore.ScanCalibrationValidityInRecordSection ws, 1, 90, _
        "Report", "TEST-NOTE", True, DateSerial(2026, 1, 1), _
        resultWs, outputRow, issueLog, issueCount

    For r = 5 To outputRow - 1
        If CStr(resultWs.Cells(r, "D").Value2) = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then
            warnings = warnings + 1
        End If
        If CStr(resultWs.Cells(r, "G").Value2) = "错误" Then
            blocked = blocked + 1
            locations = locations & CStr(resultWs.Cells(r, "E").Value2) & ","
        End If
    Next r

    RunNoteFixtureValidationProbe = CStr(blocked) & " blocked; " & _
        CStr(warnings) & " window warnings; " & locations
    fixture.Close SaveChanges:=False
    Exit Function
Failed:
    failureText = CStr(Err.Number) & ": " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunNoteFixtureValidationProbe = "ERROR: " & failureText
End Function
