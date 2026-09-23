Attribute VB_Name = "modReviewFindingProbe"
Option Explicit

' 通过公开刷新入口比较附注前后设备；不访问外部计量系统。
Public Function RunReviewFindingProbe() As String
    Dim fixture As Workbook, ws As Worksheet, r As Long
    Dim baseline As String, withNote As String, sideTable As String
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
    baseline = RefreshLocations(ws)
    ws.Range("C10").Value2 = "有效期见附页"
    withNote = RefreshLocations(ws)
    ws.Range("C10").ClearContents
    ws.Range("L3:N3").Value = Array("设备编号", "设备名称", "有效期")
    ws.Range("M4").Value2 = "电子天平"
    ws.Range("N4").NumberFormat = "yyyy-mm-dd"
    ws.Range("N4").Value = DateSerial(2024, 6, 1)
    sideTable = RefreshLocations(ws)
    RunReviewFindingProbe = "baseline=" & baseline & vbLf & _
        "note=" & withNote & vbLf & "sideTable=" & sideTable
    fixture.Close SaveChanges:=False
    Exit Function
Failed:
    failureText = CStr(Err.Number) & ": " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunReviewFindingProbe = "ERROR: " & failureText
End Function

Private Function RefreshLocations(ByVal ws As Worksheet) As String
    Dim issues As Collection, issue As Variant, locations As String
    Dim errors As Long, warnings As Long
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ws, 1, 90, "Report", "TEST-ASSESS", DateSerial(2026, 1, 1))
    For Each issue In issues
        If CLng(issue("Severity")) = 2 Then
            errors = errors + 1
            locations = locations & CStr(issue("Location")) & ","
        End If
        If CStr(issue("Code")) = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then
            warnings = warnings + 1
        End If
    Next issue
    RefreshLocations = CStr(errors) & " errors; " & CStr(warnings) & _
        " window warnings; " & locations
End Function
