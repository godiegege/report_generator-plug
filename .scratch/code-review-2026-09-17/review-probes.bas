Attribute VB_Name = "modReviewProbes20260917"
Option Explicit

' 探针 1：2026-09-17 提交 7565b3d 中 IsDate 误将无年份文本（如 "1-2"、"1/2"）解析为当前年份有效期的缺陷
Public Function ProbeAmbiguousDateParsing() As String
    Dim d As Date
    Dim r1 As Boolean, r2 As Boolean, r3 As Boolean, r4 As Boolean, r5 As Boolean
    Dim d1 As String, d2 As String, d3 As String
    Dim sem1 As Boolean, sem2 As Boolean

    r1 = modEmissionReportCore.TryParseCalibrationExpiryValue("1-2", d)
    If r1 Then d1 = Format$(d, "yyyy-mm-dd")

    r2 = modEmissionReportCore.TryParseCalibrationExpiryValue("1/2", d)
    If r2 Then d2 = Format$(d, "yyyy-mm-dd")

    r3 = modEmissionReportCore.TryParseCalibrationExpiryValue("01-02", d)
    If r3 Then d3 = Format$(d, "yyyy-mm-dd")

    r4 = modEmissionReportCore.TryParseCalibrationExpiryValue("3", d)
    r5 = modEmissionReportCore.TryParseCalibrationExpiryValue("2023-01-01", d)

    sem1 = modEmissionReportCore.ReviewDateSemanticPrivate("1-2")
    sem2 = modEmissionReportCore.ReviewDateSemanticPrivate("1/2")

    ProbeAmbiguousDateParsing = "parsed1_2=" & CStr(r1) & ";date1_2=" & d1 & _
        ";semantic1_2=" & CStr(sem1) & _
        ";parsed1_div_2=" & CStr(r2) & ";date1_div_2=" & d2 & _
        ";semantic1_div_2=" & CStr(sem2) & _
        ";parsed01_02=" & CStr(r3) & ";date01_02=" & d3 & _
        ";parsed3=" & CStr(r4) & _
        ";parsed2023=" & CStr(r5)
End Function

' 探针 2：单元格 NumberFormat 为 Null（如合并区域混用格式）时 CStr 抛 Error 94 阻断写入
Public Function ProbeMergedCellNumberFormat() As String
    Dim ws As Worksheet
    Dim rng As Range
    Dim isNullFmt As Boolean
    Dim cstrFailed As Boolean

    Set ws = ThisWorkbook.Worksheets.Add
    ws.Range("C2").NumberFormat = "@"
    ws.Range("D2").NumberFormat = "General"
    Set rng = ws.Range("C2:D2")
    rng.Merge

    isNullFmt = IsNull(rng.NumberFormat)
    On Error Resume Next
    Dim dummy As String
    dummy = CStr(rng.NumberFormat)
    If Err.Number <> 0 Then
        cstrFailed = True
        Err.Clear
    End If
    On Error GoTo 0

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True

    ProbeMergedCellNumberFormat = "isNull=" & CStr(isNullFmt) & ";cstrThrowsError94=" & CStr(cstrFailed)
End Function
