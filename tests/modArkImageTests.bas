Attribute VB_Name = "modArkImageTests"
Option Explicit
Option Private Module

' 结果识别自测：请求编码、响应解析（含试验日期）、文件类别分派、Excel/Word/PDF 文字提取、
' 核对页（图片与文字来源）、旧"图片结果识别"面板升级。docx/doc/pdf 夹具由调用方准备，
' 路径为空时跳过对应提取。
Public Function RunArkImageUnitTests(ByVal pngPath As String, _
                                     Optional ByVal pdfPath As String = "", _
                                     Optional ByVal docxPath As String = "", _
                                     Optional ByVal docPath As String = "") As String
    Dim body As String
    Dim request As Object
    Dim content As Object
    Dim encoded As Variant
    Dim rowJson As String
    Dim response As String
    Dim rows As Collection
    Dim row As Object
    Dim q As String
    Dim fixture As Workbook
    Dim panel As Worksheet
    Dim review As Worksheet
    Dim errorText As String

    On Error GoTo Failed
    body = modArkImageResults.BuildImageRequest("ep-""test", "蒸发", _
                                               "data:image/png;base64,AA==")
    Set request = modArkJson.ParseObject(body)
    AssertEqual request("model"), "ep-""test", "model quoting"
    Set content = request("messages")(1)("content")
    AssertEqual content(2)("image_url")("url"), _
                "data:image/png;base64,AA==", "image URL"
    If InStr(content(1)("text"), "用户选择类别：蒸发") = 0 Then
        Fail "request category missing"
    End If
    If InStr(content(1)("text"), "GB 18352.6-2016") = 0 Then Fail "GB6 prompt missing"

    body = modArkImageResults.BuildTextRequest("m1", "RDE", "a.xlsx", "Excel", _
        "第1行: 试验日期" & vbTab & "2026/09/22" & vbLf & "C:\x ""q""" & Chr$(1))
    Set request = modArkJson.ParseObject(body)
    If InStr(request("messages")(1)("content"), _
             "<<<文件开始>>>" & vbLf & "第1行: 试验日期" & vbTab & "2026/09/22" & vbLf & _
             "C:\x ""q""" & Chr$(1) & vbLf & "<<<文件结束>>>") = 0 Then
        Fail "text request round trip"
    End If
    If InStr(request("messages")(1)("content"), "用户选择类别：RDE") = 0 Then
        Fail "text request category"
    End If
    AssertEqual modArkJson.Quote("a\b""c" & vbTab), """a\\b\""c\u0009""", "quote escaping"

    encoded = modArkImageResults.Utf8Bytes("蒸")
    If UBound(encoded) - LBound(encoded) <> 2 Then Fail "UTF-8 byte count"
    If encoded(LBound(encoded)) <> 232 Or encoded(LBound(encoded) + 1) <> 146 Or _
       encoded(LBound(encoded) + 2) <> 184 Then Fail "UTF-8 byte content"
    AssertEqual modArkImageResults.ImageDataUrl(pngPath), _
                "data:image/png;base64," & _
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8A" & _
                "AusB9YwC6i8AAAAASUVORK5CYII=", "PNG data URL"

    AssertEqual modArkFileText.ResultFileKind("x.PNG"), "图片", "kind png"
    AssertEqual modArkFileText.ResultFileKind("x.jpeg"), "图片", "kind jpeg"
    AssertEqual modArkFileText.ResultFileKind("x.xlsx"), "Excel", "kind xlsx"
    AssertEqual modArkFileText.ResultFileKind("x.csv"), "Excel", "kind csv"
    AssertEqual modArkFileText.ResultFileKind("x.docx"), "Word", "kind docx"
    AssertEqual modArkFileText.ResultFileKind("x.pdf"), "PDF", "kind pdf"
    If Not KindRejected("x.txt") Then Fail "unsupported kind accepted"
    AssertEqual modArkFileText.WordRangeText("a" & vbCr & Chr$(7) & "b" & vbCr & Chr$(7) & _
        vbCr & Chr$(7) & "c"), "a" & vbTab & "b" & vbLf & "c", "word table text"

    rowJson = "{'category':'蒸发','metric':'热浸损失','phase':'热浸','value':'1.20'," & _
              "'unit':'g','evidence':'原文','status':'readable','note':'','vehicle':''}"
    rowJson = Replace(rowJson, "'", Chr$(34))
    response = MakeResponse(rowJson, "stop")
    Set rows = modArkImageResults.ParseResultResponse(response, "蒸发")
    If rows.Count <> 1 Then Fail "result count"
    Set row = rows(1)
    AssertEqual row("value"), "1.20", "measurement text"
    AssertEqual row("status"), "readable", "measurement status"
    Set fixture = Application.Workbooks.Add
    Set panel = modArkImageResults.ImageResultPanel(fixture)
    AssertEqual panel.Name, "结果识别", "panel name"
    AssertEqual panel.Range("A7").Value2, "Base URL", "base URL label"
    AssertEqual panel.Range("B7").Value2, "https://ark.cn-beijing.volces.com/api/v3", _
                "default base URL"
    AssertEqual panel.Range("A10").Value2, "API Key", "API key label"
    If InStr(panel.Range("B10").Value2, "凭据管理器") = 0 Then Fail "API key status"
    If panel.Buttons("ER_ARK_API_KEY").OnAction = "" Then Fail "API key button"
    Set review = modArkImageResults.CreateReviewSheet( _
        fixture, rows, pngPath, "test-model", panel)
    AssertEqual review.Range("D8").Value2, "1.20", "review value"
    AssertEqual review.Range("D8").NumberFormat, "@", "review text format"
    AssertEqual review.Range("XFD1").Value2, "ER_ARK_IMAGE_REVIEW_V1", "review marker"
    AssertEqual review.Range("I8").Value2, "蒸发", "default mapping target sheet"
    If review.Shapes("ER_ARK_SOURCE_IMAGE").Type <> 13 Then Fail "source image"
    fixture.Close False
    Set fixture = Nothing
    If Not ParseRejected(response, "加油") Then Fail "category isolation"
    If Not ParseRejected(MakeResponse(rowJson, "length"), "蒸发") Then
        Fail "truncated response accepted"
    End If
    If Not ParseRejected("{""error"":{}}", "蒸发") Then Fail "error response accepted"
    If Not ParseRejected("{bad}", "蒸发") Then Fail "malformed JSON accepted"

    q = Chr$(34)
    rowJson = Replace(rowJson, q & "unit" & q & ":" & q & "g" & q, _
                      q & "unit" & q & ":" & q & q)
    Set rows = modArkImageResults.ParseResultResponse(MakeResponse(rowJson, "stop"), "蒸发")
    Set row = rows(1)
    AssertEqual row("status"), "uncertain", "missing unit status"
    rowJson = Replace(rowJson, """value"":""1.20""", """value"":null")
    rowJson = Replace(rowJson, """status"":""readable""", """status"":""missing""")
    Set rows = modArkImageResults.ParseResultResponse(MakeResponse(rowJson, "stop"), "蒸发")
    Set row = rows(1)
    If Not IsNull(row("value")) Then Fail "missing value"

    AssertEqual DateRowStatus("2026-09-22"), "readable", "valid test date"
    AssertEqual DateRowStatus(Format$(Date + 1, "yyyy-mm-dd")), "uncertain", "future date"
    AssertEqual DateRowStatus("2026/09/22"), "uncertain", "date shape"
    AssertEqual DateRowStatus("2026-02-30"), "uncertain", "invalid date"
    If Not modArkImageResults.IsTestDateMetric("试验结束日期") Then Fail "date metric"
    If modArkImageResults.IsTestDateMetric("NOx") Then Fail "non-date metric"

    AssertEqual modArkImageResults.ChatCompletionsUrl(""), _
                "https://ark.cn-beijing.volces.com/api/v3/chat/completions", "default endpoint"
    AssertEqual modArkImageResults.ChatCompletionsUrl(" https://api.example.com/v1// "), _
                "https://api.example.com/v1/chat/completions", "base URL join"
    AssertEqual modArkImageResults.ChatCompletionsUrl( _
                "https://api.example.com/v1/chat/completions"), _
                "https://api.example.com/v1/chat/completions", "full endpoint kept"
    AssertEqual modArkImageResults.ChatCompletionsUrl("http://localhost:11434/v1"), _
                "http://localhost:11434/v1/chat/completions", "local http endpoint"
    If Not EndpointRejected("http://api.example.com/v1") Then Fail "remote http accepted"
    If Not EndpointRejected("https://u:p@api.example.com/v1") Then Fail "userinfo accepted"
    If Not EndpointRejected("https://api.example.com/v1?x=1") Then Fail "query accepted"
    If Not EndpointRejected("https://api.example.com/v 1") Then Fail "space accepted"
    modArkImageResults.ValidateApiKey "sk-abc_123.XYZ"
    If Not ApiKeyRejected("sk-abc 123") Then Fail "API key with space accepted"
    If Not ApiKeyRejected("sk-abc" & vbLf & "x") Then Fail "API key with newline accepted"
    If Not ApiKeyRejected("密钥") Then Fail "non-ASCII API key accepted"

    TestWorkbookExtraction
    If Len(docxPath) > 0 Then TestWordExtraction docxPath, "Word"
    If Len(docPath) > 0 Then TestWordExtraction docPath, "Word"
    If Len(pdfPath) > 0 Then TestPdfExtraction pdfPath
    TestTextReviewSheet
    TestLegacyPanelUpgrade

    RunArkImageUnitTests = "PASS"
    Exit Function
Failed:
    errorText = Err.Description
    If Not fixture Is Nothing Then fixture.Close False
    RunArkImageUnitTests = "FAIL: " & errorText
End Function

' 样例文件探针：返回提取字数、提取说明与开头文字，失败时返回错误描述。
Public Function ProbeFileText(ByVal path As String) As String
    Dim notes As String
    Dim extracted As String
    On Error GoTo Failed
    extracted = modArkFileText.ExtractFileText(path, modArkFileText.ResultFileKind(path), notes)
    ProbeFileText = "OK chars=" & Len(extracted) & " notes=" & notes & " head=" & _
                    Replace(Left$(extracted, 160), vbLf, " / ")
    Exit Function
Failed:
    ProbeFileText = "ERR " & Err.Description
End Function

Private Function DateRowStatus(ByVal value As String) As String
    Dim rowJson As String
    Dim rows As Collection
    rowJson = "{'category':'RDE','metric':'试验日期','phase':'试验','value':'" & value & _
              "','unit':'','evidence':'试验日期 2026/09/22','status':'readable','note':''," & _
              "'vehicle':''}"
    rowJson = Replace(rowJson, "'", Chr$(34))
    Set rows = modArkImageResults.ParseResultResponse(MakeResponse(rowJson, "stop"), "RDE")
    DateRowStatus = rows(1)("status")
End Function

Private Sub TestWorkbookExtraction()
    Dim source As Workbook
    Dim path As String
    Dim notes As String
    Dim extracted As String
    path = Environ$("TEMP") & "\ark-extract-" & Format$(Now, "hhnnss") & ".xlsx"
    Set source = Application.Workbooks.Add
    source.Worksheets(1).Name = "结果"
    source.Worksheets(1).Range("A1").Value2 = "试验日期"
    source.Worksheets(1).Range("B1").Value = DateSerial(2026, 9, 22)
    source.Worksheets(1).Range("B1").NumberFormat = "yyyy-mm-dd"
    source.Worksheets(1).Range("A3").Value2 = "NOx"
    source.Worksheets(1).Range("C3").Value2 = 8.3333
    source.Worksheets(1).Range("C3").NumberFormat = "0.000"
    source.Worksheets(1).Range("D3").Value2 = "mg/km"
    source.Worksheets.Add(After:=source.Worksheets(1)).Name = "隐藏"
    source.Worksheets("隐藏").Range("A1").Value2 = "不应读取"
    source.Worksheets("隐藏").Visible = xlSheetHidden
    source.Worksheets.Add(After:=source.Worksheets(source.Worksheets.Count)).Name = "dataLog"
    source.Worksheets("dataLog").Range("A1:B450").Value2 = "1"
    Application.DisplayAlerts = False
    source.SaveAs path, 51
    Application.DisplayAlerts = True
    source.Close False
    extracted = modArkFileText.ExtractFileText(path, "Excel", notes)
    Kill path
    If InStr(extracted, "【工作表：结果】") = 0 Then Fail "xlsx sheet heading: " & extracted
    If InStr(extracted, "第1行: 试验日期" & vbTab & "2026-09-22") = 0 Then Fail "xlsx date text"
    If InStr(extracted, "第3行: NOx" & vbTab & vbTab & "8.333" & vbTab & "mg/km") = 0 Then
        Fail "xlsx number display text: " & extracted
    End If
    If InStr(extracted, "不应读取") > 0 Then Fail "hidden sheet read"
    If InStr(notes, "dataLog") = 0 Or InStr(notes, "400") = 0 Then Fail "sheet line cap note: " & notes
    If InStr(extracted, "第400行: 1") = 0 Or InStr(extracted, "第401行") > 0 Then
        Fail "sheet line cap"
    End If
End Sub

' 夹具内容：页眉"试验日期：2026年9月20日"，表格一行"单位加油量排放 | 0.021 | g/L"。
Private Sub TestWordExtraction(ByVal path As String, ByVal kind As String)
    Dim notes As String
    Dim extracted As String
    extracted = modArkFileText.ExtractFileText(path, kind, notes)
    If InStr(extracted, "单位加油量排放" & vbTab & "0.021" & vbTab & "g/L") = 0 Then
        Fail "word table text: " & extracted
    End If
    If InStr(extracted, "试验日期：2026年9月20日") = 0 Then Fail "word header text"
End Sub

Private Sub TestPdfExtraction(ByVal pdfPath As String)
    Dim notes As String
    Dim extracted As String
    extracted = modArkFileText.ExtractFileText(pdfPath, "PDF", notes)
    If Len(extracted) < 200 Or InStr(extracted, "[Page 1]") = 0 Then Fail "pdf text"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(pdfPath) Then Fail "pdf gone"
End Sub

Private Sub TestTextReviewSheet()
    Dim fixture As Workbook
    Dim panel As Worksheet
    Dim review As Worksheet
    Dim rows As Collection
    Dim rowJson As String
    On Error GoTo Failed
    rowJson = "{'category':'RDE','metric':'试验日期','phase':'试验','value':'2026-09-22'," & _
              "'unit':'','evidence':'第1行 试验日期','status':'readable','note':''," & _
              "'vehicle':'LGWDCH192TM000011'}"
    rowJson = Replace(rowJson, "'", Chr$(34))
    Set rows = modArkImageResults.ParseResultResponse(MakeResponse(rowJson, "stop"), "全部")
    Set fixture = Application.Workbooks.Add
    Set panel = modArkImageResults.ImageResultPanel(fixture)
    Set review = modArkImageResults.CreateReviewSheet(fixture, rows, "C:\x\a.xlsx", "m", _
        panel, "Excel", "第1行: 试验日期" & vbTab & "2026-09-22" & vbLf & "=1+1", "注意")
    AssertEqual review.Range("I8").Value2, "RDE", "date mapping target"
    AssertEqual review.Range("C8").Value2, "试验", "date phase"
    AssertEqual review.Range("B6").Value2, "Excel（本机读出文字后上传识别）；注意", "kind note"
    AssertEqual review.Range("A12").Value2, "第1行: 试验日期 | 2026-09-22", "source line"
    AssertEqual review.Range("A13").Value2, "=1+1", "formula-like source text"
    If review.Range("A13").HasFormula Then Fail "source text became formula"
    If review.Shapes.Count <> 1 Then Fail "text review shapes"
    fixture.Close False
    Exit Sub
Failed:
    Dim errorText As String
    errorText = Err.Description
    If Not fixture Is Nothing Then fixture.Close False
    Fail "text review: " & errorText
End Sub

Private Sub TestLegacyPanelUpgrade()
    Dim fixture As Workbook
    Dim legacy As Worksheet
    Dim panel As Worksheet
    Dim r As Long
    Dim dateRows As Long
    On Error GoTo Failed
    Set fixture = Application.Workbooks.Add
    Set legacy = fixture.Worksheets(1)
    legacy.Name = "图片结果识别"
    legacy.Range("XFD1").Value2 = "ER_ARK_IMAGE_PANEL_V1"
    legacy.Range("B3").Value2 = "ep-user-model"
    legacy.Range("A7:F7").Merge
    legacy.Range("A7").Value2 = "密钥：本机 ARK_API_KEY 环境变量；不要把密钥填进工作簿。"
    legacy.Range("A15:F15").Value2 = Array("蒸发", "热浸损失", "热浸", "蒸发", "D20", "g")
    Set panel = modArkImageResults.ImageResultPanel(fixture)
    If Not panel Is legacy Then Fail "legacy panel not reused"
    AssertEqual panel.Name, "结果识别", "legacy rename"
    AssertEqual panel.Range("B3").Value2, "ep-user-model", "model preserved"
    AssertEqual panel.Range("E15").Value2, "D20", "user mapping preserved"
    AssertEqual panel.Range("XFD2").Value2, "3", "layout version"
    AssertEqual panel.Range("A7").Value2, "Base URL", "legacy key note replaced"
    AssertEqual panel.Range("B7").MergeArea.Address, "$B$7:$F$7", "base URL merge"
    AssertEqual panel.Range("B7").Value2, "https://ark.cn-beijing.volces.com/api/v3", _
                "legacy default base URL"
    For r = 15 To 214
        If panel.Cells(r, 1).Value2 = "蒸发" And panel.Cells(r, 2).Value2 = "热浸损失" And _
           r <> 15 Then Fail "duplicate default mapping"
        If panel.Cells(r, 3).Value2 = "试验" Then dateRows = dateRows + 1
    Next r
    If dateRows <> 4 Then Fail "date default mappings: " & dateRows
    panel.Range("A30:F30").ClearContents
    Set panel = modArkImageResults.ImageResultPanel(fixture)
    If Len(CStr(panel.Range("A30").Value2)) > 0 Then Fail "upgrade reran"
    fixture.Close False
    Exit Sub
Failed:
    Dim errorText As String
    errorText = Err.Description
    If Not fixture Is Nothing Then fixture.Close False
    Fail "legacy upgrade: " & errorText
End Sub

Private Function MakeResponse(ByVal rowJson As String, _
                              ByVal finishReason As String) As String
    Dim payload As String
    payload = "{""results"":[" & rowJson & "]}"
    MakeResponse = "{""choices"":[{""finish_reason"":" & _
                   modArkJson.Quote(finishReason) & ",""message"":{""content"":" & _
                   modArkJson.Quote(payload) & "}}]}"
End Function

Private Function ParseRejected(ByVal response As String, ByVal category As String) As Boolean
    Dim rows As Collection
    On Error GoTo Rejected
    Set rows = modArkImageResults.ParseResultResponse(response, category)
    Exit Function
Rejected:
    ParseRejected = True
End Function

Private Function EndpointRejected(ByVal baseUrl As String) As Boolean
    Dim url As String
    On Error GoTo Rejected
    url = modArkImageResults.ChatCompletionsUrl(baseUrl)
    Exit Function
Rejected:
    EndpointRejected = True
End Function

Private Function ApiKeyRejected(ByVal key As String) As Boolean
    On Error GoTo Rejected
    modArkImageResults.ValidateApiKey key
    Exit Function
Rejected:
    ApiKeyRejected = True
End Function

Private Function KindRejected(ByVal path As String) As Boolean
    Dim kind As String
    On Error GoTo Rejected
    kind = modArkFileText.ResultFileKind(path)
    Exit Function
Rejected:
    KindRejected = True
End Function

Private Sub AssertEqual(ByVal actual As String, ByVal expected As String, _
                        ByVal subject As String)
    If actual <> expected Then Fail subject & " mismatch: [" & actual & "]"
End Sub

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 2899, "modArkImageTests", message
End Sub
