' 大打印区域的格式缓存探针，仅使用合成值。
Public Function ReviewLargeScopeCache() As String
    Dim fixture As Workbook, ws As Worksheet, tracker As clsReportProofreadChangeTracker
    Dim beforeText As String, afterText As String, resultText As String
    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = "CacheFixture"
    ws.Range("A1").Value2 = "fixture"
    ws.Range("C4").NumberFormat = "General"
    ws.Range("C4").Value2 = 44927
    ws.PageSetup.PrintArea = "$A$1:$CV$2500"
    Set tracker = New clsReportProofreadChangeTracker
    tracker.StartTracking fixture
    MarkReportContentChanged fixture, ws
    MarkReportProofreadingCompleted fixture, "ReportA"
    beforeText = BuildReportProofreadingFormulaSignature(fixture)
    ws.Range("C4").NumberFormat = "yyyy-mm-dd"
    afterText = BuildReportProofreadingFormulaSignature(fixture)
    resultText = "isDate=" & CStr(VarType(ws.Range("C4").Value) = vbDate)
    resultText = resultText & ";signatureUnchanged=" & CStr(beforeText = afterText)
    resultText = resultText & ";requiresProofreading=" & _
        CStr(IsReportProofreadingRequired(fixture, "ReportA"))
    GoTo Cleanup
Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description
Cleanup:
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close False
    ReviewLargeScopeCache = resultText
End Function
