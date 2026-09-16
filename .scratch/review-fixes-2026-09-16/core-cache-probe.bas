' 注入核心模块的缓存签名探针（2026-09-16 修复验证），仅使用合成值。
Public Function FixLargeScopeCache() As String
    Dim fixture As Workbook
    Dim ws As Worksheet
    Dim tracker As clsReportProofreadChangeTracker
    Dim cappedSignature As String
    Dim resultText As String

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
    ws.Range("C4").NumberFormat = "yyyy-mm-dd"
    cappedSignature = BuildReportProofreadingFormulaSignature(fixture)

    resultText = "isDate=" & CStr(VarType(ws.Range("C4").Value) = vbDate)
    resultText = resultText & ";cappedSignatureCacheable=" & _
        CStr(Len(cappedSignature) > 0)
    resultText = resultText & ";requiresProofreading=" & _
        CStr(IsReportProofreadingRequired(fixture, "ReportA"))

    ws.PageSetup.PrintArea = vbNullString
    MarkReportProofreadingCompleted fixture, "ReportA"
    resultText = resultText & ";normalScopeCacheable=" & _
        CStr(Len(BuildReportProofreadingFormulaSignature(fixture)) > 0)
    resultText = resultText & ";normalScopeReused=" & _
        CStr(Not IsReportProofreadingRequired(fixture, "ReportA"))
    GoTo Cleanup

Failed:
    resultText = "ERROR: " & Err.Number & " " & Err.Description

Cleanup:
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close False
    FixLargeScopeCache = resultText
End Function
