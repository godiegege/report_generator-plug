Attribute VB_Name = "modArkFileText"
Option Explicit
Option Private Module

' 结果识别的源文件读取：按扩展名判定文件类别，在本机抽出文字，图片原样交给
' modArkImageResults 走视觉识别。
'   Excel（xlsx/xlsm/xls/csv）：本 Excel 只读打开，禁用宏与事件，不保存、不进最近使用列表。
'   PDF、DOCX：释放内嵌脚本 modArkResultTextScript 交 PowerShell 隐藏执行，只用 .NET 自带
'     组件解析，不经 Word——Word 自动化打开 PDF 会弹出转换提示而挂起，非只读打开还会在
'     结果目录留下 ~$ 锁文件（2026-09-23 实测）。
'   旧版 .doc：交独立的 wscript 子进程调用 Word 只读读取，超时即终止。
' 抽出的文字只作为识别输入，不是权威原始试验文件。

Public Const ARK_FILE_IMAGE As String = "图片"
Public Const ARK_FILE_EXCEL As String = "Excel"
Public Const ARK_FILE_WORD As String = "Word"
Public Const ARK_FILE_PDF As String = "PDF"

' 送模型的文字上限：超过即拒绝，不截断——截掉的部分可能正是试验结果。
Public Const ARK_MAX_SOURCE_CHARS As Long = 150000

' 单张工作表的读取窗口：UsedRange 常被格式撑大，超出部分不读并在提取说明中写明。
Private Const MAX_SHEET_ROWS As Long = 5000
Private Const MAX_SHEET_COLUMNS As Long = 200
' 单张工作表送识别的非空行上限：试验结果在报告区，逐分钟的原始数据表只取开头部分，
' 否则 48 h 昼间换气这类记录会远超送识别的文字上限。
Private Const MAX_SHEET_TEXT_LINES As Long = 400

' 旧版 .doc 由 Word 子进程读取的时间上限，超时后终止子进程及其启动的 Word。
Private Const WORD_TIMEOUT_SECONDS As Long = 120

#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As LongPtr)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
#End If

Public Function SupportedFileFilter() As String
    SupportedFileFilter = "*.png;*.jpg;*.jpeg;*.xlsx;*.xlsm;*.xls;*.csv;*.docx;*.doc;*.pdf"
End Function

' 按扩展名判定源文件类别；不支持的格式直接报错。
Public Function ResultFileKind(ByVal path As String) As String
    Dim extension As String
    extension = LCase$(CreateObject("Scripting.FileSystemObject").GetExtensionName(path))
    Select Case extension
        Case "png", "jpg", "jpeg": ResultFileKind = ARK_FILE_IMAGE
        Case "xlsx", "xlsm", "xls", "csv": ResultFileKind = ARK_FILE_EXCEL
        Case "docx", "doc": ResultFileKind = ARK_FILE_WORD
        Case "pdf": ResultFileKind = ARK_FILE_PDF
        Case Else
            Fail "不支持的文件格式：." & extension & _
                 "。请选择 Excel、Word、PDF 或 PNG/JPEG 图片。"
    End Select
End Function

' 抽出 Excel/Word/PDF 的文字；notes 带回读取窗口截断等提取说明（没有则为空）。
Public Function ExtractFileText(ByVal path As String, ByVal kind As String, _
                                ByRef notes As String) As String
    Dim content As String
    notes = vbNullString
    If Not CreateObject("Scripting.FileSystemObject").FileExists(path) Then
        Fail "请选择存在的文件。"
    End If
    Select Case kind
        Case ARK_FILE_EXCEL: content = WorkbookText(path, notes)
        Case ARK_FILE_WORD, ARK_FILE_PDF
            If LCase$(CreateObject("Scripting.FileSystemObject").GetExtensionName(path)) = "doc" Then
                content = LegacyWordText(path)
            Else
                content = ScriptText(path)
            End If
        Case Else: Fail "该文件类别不经文字提取：" & kind
    End Select
    content = NormalizeText(content)
    If Len(Replace(Replace(content, vbLf, ""), " ", "")) < 20 Then
        If kind = ARK_FILE_PDF Then
            Fail "PDF 中没有可提取的文字（可能是扫描件），请截图后按图片识别。"
        End If
        Fail "文件中没有可提取的文字。"
    End If
    If Len(content) > ARK_MAX_SOURCE_CHARS Then
        Fail "文件文字超过 " & ARK_MAX_SOURCE_CHARS & " 字，请只保留试验结果所在的页或工作表后重试。"
    End If
    ExtractFileText = content
End Function

Private Function WorkbookText(ByVal path As String, ByRef notes As String) As String
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim lines As Collection
    Dim errorNumber As Long
    Dim errorText As String
    Dim oldScreenUpdating As Boolean

    oldScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo Failed
    Set wb = modOfficeSafety.OpenWorkbookSafely(path)
    Set lines = New Collection
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then AppendSheetLines ws, lines, notes
    Next ws
    wb.Close SaveChanges:=False
    Set wb = Nothing
    Application.ScreenUpdating = oldScreenUpdating
    WorkbookText = JoinLines(lines)
    Exit Function
Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0
    Err.Raise errorNumber, "modArkFileText", "读取 Excel 文件失败：" & errorText
End Function

' 每个非空行记为"第N行: 值<Tab>值…"，取单元格显示文本以保留原有小数位和日期写法。
Private Sub AppendSheetLines(ByVal ws As Worksheet, ByVal lines As Collection, _
                             ByRef notes As String)
    Dim used As Range
    Dim area As Range
    Dim values As Variant
    Dim rowCount As Long
    Dim columnCount As Long
    Dim r As Long
    Dim c As Long
    Dim lastFilled As Long
    Dim texts() As String
    Dim lineCount As Long

    Set used = ws.UsedRange
    If Application.WorksheetFunction.CountA(used) = 0 Then Exit Sub
    rowCount = used.Rows.Count
    columnCount = used.Columns.Count
    If rowCount > MAX_SHEET_ROWS Or columnCount > MAX_SHEET_COLUMNS Then
        If rowCount > MAX_SHEET_ROWS Then rowCount = MAX_SHEET_ROWS
        If columnCount > MAX_SHEET_COLUMNS Then columnCount = MAX_SHEET_COLUMNS
        AppendNote notes, "工作表「" & ws.Name & "」超出读取范围，只读取了前 " & _
                          rowCount & " 行、" & columnCount & " 列。"
    End If
    Set area = used.Resize(rowCount, columnCount)
    If rowCount = 1 And columnCount = 1 Then
        ReDim values(1 To 1, 1 To 1)
        values(1, 1) = area.Value
    Else
        values = area.Value
    End If

    lines.Add "【工作表：" & ws.Name & "】"
    ReDim texts(1 To columnCount)
    For r = 1 To rowCount
        lastFilled = 0
        For c = 1 To columnCount
            texts(c) = vbNullString
            If Not IsEmpty(values(r, c)) Then
                texts(c) = CellText(area.Cells(r, c), values(r, c))
                If Len(texts(c)) > 0 Then lastFilled = c
            End If
        Next c
        If lastFilled > 0 Then
            If lineCount >= MAX_SHEET_TEXT_LINES Then
                AppendNote notes, "工作表「" & ws.Name & "」内容较多，只送识别前 " & _
                                  MAX_SHEET_TEXT_LINES & " 个非空行（至第 " & _
                                  (area.Row + r - 2) & " 行）。"
                Exit For
            End If
            lineCount = lineCount + 1
            lines.Add "第" & (area.Row + r - 1) & "行: " & JoinCells(texts, lastFilled)
        End If
    Next r
    If lineCount = 0 Then lines.Remove lines.Count
End Sub

Private Function CellText(ByVal cell As Range, ByVal value As Variant) As String
    Dim shown As String
    If IsError(value) Then
        CellText = CStr(cell.Text)
        Exit Function
    End If
    shown = CStr(cell.Text)
    ' 列宽不足时显示为 ####，改用原值（日期统一 yyyy-mm-dd）。
    If Len(shown) = 0 Or Len(Replace(shown, "#", "")) = 0 Then
        If VarType(value) = vbDate Then
            shown = Format$(value, "yyyy-mm-dd hh:nn:ss")
        Else
            shown = CStr(value)
        End If
    End If
    CellText = Replace(Replace(Replace(shown, vbCr, " "), vbLf, " "), vbTab, " ")
End Function

Private Function JoinCells(ByRef texts() As String, ByVal lastFilled As Long) As String
    Dim parts() As String
    Dim c As Long
    ReDim parts(0 To lastFilled - 1)
    For c = 1 To lastFilled
        parts(c - 1) = texts(c)
    Next c
    JoinCells = Join(parts, vbTab)
End Function

' PDF、DOCX：释放内嵌脚本到临时目录，以隐藏窗口交 PowerShell 执行并等待结束；脚本自带
' 120 秒上限。输出为 UTF-16 文本，"OK:" 后为文字，"ERR:" 后为错误代码。
Private Function ScriptText(ByVal path As String) As String
    Dim fso As Object
    Dim scriptPath As String
    Dim outputPath As String
    Dim content As String
    Dim errorNumber As Long
    Dim errorText As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    scriptPath = fso.BuildPath(fso.GetSpecialFolder(2), fso.GetTempName & ".ps1")
    outputPath = fso.BuildPath(fso.GetSpecialFolder(2), fso.GetTempName & ".txt")
    On Error GoTo Failed
    WriteBase64File scriptPath, modArkResultTextScript.ResultTextScriptBase64()
    If fso.GetFile(scriptPath).Size <> modArkResultTextScript.RESULT_TEXT_SCRIPT_BYTES Then
        Fail "释放文字提取脚本不完整，请检查临时目录的写入权限。"
    End If
    CreateObject("WScript.Shell").Run Quoted(Environ$("SystemRoot") & _
        "\System32\WindowsPowerShell\v1.0\powershell.exe") & _
        " -NoProfile -NonInteractive -ExecutionPolicy Bypass -File " & Quoted(scriptPath) & _
        " -Source " & Quoted(path) & " -Output " & Quoted(outputPath), 0, True
    If fso.FileExists(outputPath) Then content = ReadUnicodeFile(fso, outputPath)
    If Left$(content, 3) = "OK:" Then
        ScriptText = Mid$(content, 4)
    ElseIf Left$(content, 4) = "ERR:" Then
        Fail ScriptErrorText(Mid$(content, 5))
    Else
        Fail "无法运行本机 PowerShell 读取 PDF/Word 文件（可能被系统策略禁止），" & _
             "请截图后按图片识别。"
    End If
    DeleteQuietly fso, scriptPath
    DeleteQuietly fso, outputPath
    Exit Function
Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    DeleteQuietly fso, scriptPath
    DeleteQuietly fso, outputPath
    Err.Raise errorNumber, "modArkFileText", errorText
End Function

Private Function ScriptErrorText(ByVal code As String) As String
    Select Case code
        Case "NOT_PDF": ScriptErrorText = "文件不是有效的 PDF。"
        Case "ENCRYPTED": ScriptErrorText = "PDF 已加密，请先解除保护或截图后按图片识别。"
        Case "NOT_DOCX": ScriptErrorText = "文件不是有效的 Word（.docx）文档。"
        Case "TIMEOUT": ScriptErrorText = "读取文件超时（超过 120 秒），请只保留试验结果所在的页后重试。"
        Case Else: ScriptErrorText = "读取文件失败：" & code
    End Select
End Function

Private Sub WriteBase64File(ByVal path As String, ByVal base64 As String)
    Dim node As Object
    Dim stream As Object
    Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("b64")
    node.DataType = "bin.base64"
    node.Text = base64
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.Write node.nodeTypedValue
    stream.SaveToFile path, 2
    stream.Close
End Sub

' 旧版 .doc 只能由 Word 读取。Word 调用放在独立的 wscript 子进程里：Excel 进程内直接调用
' 耗时稍长就会触发"正在等待其他应用程序完成 OLE 操作"或被消息过滤器取消。子进程超时即
' 终止，连同它启动的 Word 自动化实例；文档只读打开、不保存关闭。
Private Function LegacyWordText(ByVal path As String) As String
    Dim fso As Object
    Dim process As Object
    Dim scriptPath As String
    Dim outputPath As String
    Dim wordBefore As Object
    Dim started As Single
    Dim content As String
    Dim timedOut As Boolean
    Dim errorNumber As Long
    Dim errorText As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    scriptPath = fso.BuildPath(fso.GetSpecialFolder(2), fso.GetTempName & ".vbs")
    outputPath = fso.BuildPath(fso.GetSpecialFolder(2), fso.GetTempName & ".txt")
    On Error GoTo Failed
    WriteAsciiFile fso, scriptPath, WordReaderScript()
    Set wordBefore = WordProcessIds()
    Set process = CreateObject("WScript.Shell").Exec( _
        Quoted(Environ$("SystemRoot") & "\System32\wscript.exe") & _
        " //NoLogo //E:VBScript //T:" & WORD_TIMEOUT_SECONDS & " " & _
        Quoted(scriptPath) & " " & Quoted(path) & " " & Quoted(outputPath))
    started = Timer
    Do While process.Status = 0
        If ElapsedSeconds(started) > WORD_TIMEOUT_SECONDS + 5 Then
            timedOut = True
            Exit Do
        End If
        DoEvents
        Sleep 50
    Loop
    If fso.FileExists(outputPath) Then content = ReadUnicodeFile(fso, outputPath)
    If timedOut Or Len(content) = 0 Then
        If process.Status = 0 Then process.Terminate
        TerminateNewWordProcesses wordBefore
        Fail "Word 读取 .doc 文件超时或失败，请另存为 .docx 或 PDF 后重试。"
    End If
    If Left$(content, 4) = "ERR:" Then
        If Mid$(content, 5) = "NO_WORD" Then
            Fail "本机未安装或无法启动 Word，不能读取 .doc 文件；请另存为 .docx 或 PDF。"
        End If
        Fail "读取 .doc 文件失败：" & Mid$(content, 5)
    End If
    LegacyWordText = WordRangeText(content)
    DeleteQuietly fso, scriptPath
    DeleteQuietly fso, outputPath
    Exit Function
Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    DeleteQuietly fso, scriptPath
    DeleteQuietly fso, outputPath
    Err.Raise errorNumber, "modArkFileText", errorText
End Function

' 子进程脚本：只含 ASCII，避免代码页影响。参数：源文件、输出文件。
' 输出文件为 UTF-16：成功时是全部文字故事（正文、页眉页脚、文本框），失败时以 "ERR:" 开头。
Private Function WordReaderScript() As String
    Dim script As String
    script = script & "Option Explicit" & vbCrLf
    script = script & "Dim src, dst, fso, w, d, s, t" & vbCrLf
    script = script & "src = WScript.Arguments(0): dst = WScript.Arguments(1)" & vbCrLf
    script = script & "Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf
    script = script & "On Error Resume Next" & vbCrLf
    script = script & "Set w = CreateObject(""Word.Application"")" & vbCrLf
    script = script & "If Err.Number <> 0 Then WriteOut ""ERR:NO_WORD"": WScript.Quit 3" & vbCrLf
    script = script & "w.Visible = False: w.DisplayAlerts = 0: w.AutomationSecurity = 3" & vbCrLf
    script = script & "Err.Clear" & vbCrLf
    script = script & "Set d = w.Documents.Open(src, False, True, False)" & vbCrLf
    script = script & "If Err.Number <> 0 Then Finish ""ERR:"" & Err.Description, 4" & vbCrLf
    script = script & "t = """"" & vbCrLf
    script = script & "For Each s In d.StoryRanges" & vbCrLf
    script = script & "    Do While Not s Is Nothing" & vbCrLf
    script = script & "        t = t & s.Text & vbCr" & vbCrLf
    script = script & "        If Err.Number <> 0 Then Exit Do" & vbCrLf
    script = script & "        Set s = s.NextStoryRange" & vbCrLf
    script = script & "    Loop" & vbCrLf
    script = script & "    If Err.Number <> 0 Then Exit For" & vbCrLf
    script = script & "Next" & vbCrLf
    script = script & "If Err.Number <> 0 Then Finish ""ERR:"" & Err.Description, 4" & vbCrLf
    script = script & "Finish t, 0" & vbCrLf
    script = script & "Sub Finish(text, code)" & vbCrLf
    script = script & "    On Error Resume Next" & vbCrLf
    script = script & "    If IsObject(d) Then d.Close 0" & vbCrLf
    script = script & "    w.Quit 0" & vbCrLf
    script = script & "    WriteOut text" & vbCrLf
    script = script & "    WScript.Quit code" & vbCrLf
    script = script & "End Sub" & vbCrLf
    script = script & "Sub WriteOut(text)" & vbCrLf
    script = script & "    Dim f" & vbCrLf
    script = script & "    On Error Resume Next" & vbCrLf
    script = script & "    Set f = fso.CreateTextFile(dst, True, True)" & vbCrLf
    script = script & "    f.Write text" & vbCrLf
    script = script & "    f.Close" & vbCrLf
    script = script & "End Sub" & vbCrLf
    WordReaderScript = script
End Function

Private Function WordProcessIds() As Object
    Dim ids As Object
    Dim item As Object
    Set ids = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each item In GetObject("winmgmts:\\.\root\cimv2").ExecQuery( _
        "SELECT ProcessId FROM Win32_Process WHERE Name = 'WINWORD.EXE'")
        ids(CStr(item.ProcessId)) = True
    Next item
    On Error GoTo 0
    Set WordProcessIds = ids
End Function

' 只终止本次启动后新出现、且为自动化方式启动（-Embedding）的 Word，不碰用户自己的 Word。
Private Sub TerminateNewWordProcesses(ByVal before As Object)
    Dim item As Object
    On Error Resume Next
    For Each item In GetObject("winmgmts:\\.\root\cimv2").ExecQuery( _
        "SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'WINWORD.EXE'")
        If Not before.Exists(CStr(item.ProcessId)) And _
           InStr(1, CStr(item.CommandLine), "Embedding", vbTextCompare) > 0 Then
            item.Terminate
        End If
    Next item
    On Error GoTo 0
End Sub

Private Function ElapsedSeconds(ByVal started As Single) As Single
    ElapsedSeconds = Timer - started
    If ElapsedSeconds < 0 Then ElapsedSeconds = ElapsedSeconds + 86400
End Function

Private Function Quoted(ByVal value As String) As String
    Quoted = Chr$(34) & value & Chr$(34)
End Function

Private Sub WriteAsciiFile(ByVal fso As Object, ByVal path As String, ByVal content As String)
    Dim stream As Object
    Set stream = fso.CreateTextFile(path, True, False)
    stream.Write content
    stream.Close
End Sub

Private Function ReadUnicodeFile(ByVal fso As Object, ByVal path As String) As String
    Dim stream As Object
    If fso.GetFile(path).Size = 0 Then Exit Function
    Set stream = fso.OpenTextFile(path, 1, False, -1)
    ReadUnicodeFile = stream.ReadAll
    stream.Close
End Function

Private Sub DeleteQuietly(ByVal fso As Object, ByVal path As String)
    On Error Resume Next
    If fso.FileExists(path) Then fso.DeleteFile path, True
    On Error GoTo 0
End Sub

Public Function WordRangeText(ByVal source As String) As String
    Dim cellEnd As String
    cellEnd = vbCr & Chr$(7)
    source = Replace(source, cellEnd & cellEnd, vbLf)   ' 行末单元格 + 行结束标记
    source = Replace(source, cellEnd, vbTab)
    source = Replace(source, Chr$(11), vbLf)            ' 手动换行
    source = Replace(source, Chr$(12), vbLf)            ' 分页/分节
    source = Replace(source, vbCr, vbLf)
    WordRangeText = source
End Function

' 统一换行、去掉不可见控制字符与多余空行，避免把无意义字节送上网络。
Public Function NormalizeText(ByVal source As String) As String
    Dim code As Long
    source = Replace(Replace(source, vbCrLf, vbLf), vbCr, vbLf)
    For code = 0 To 31
        If code <> 9 And code <> 10 Then source = Replace(source, Chr$(code), " ")
    Next code
    source = Replace(source, ChrW$(160), " ")
    Do While InStr(source, vbLf & vbLf & vbLf) > 0
        source = Replace(source, vbLf & vbLf & vbLf, vbLf & vbLf)
    Loop
    NormalizeText = Trim$(source)
End Function

Private Function JoinLines(ByVal lines As Collection) As String
    Dim parts() As String
    Dim i As Long
    If lines.Count = 0 Then Exit Function
    ReDim parts(0 To lines.Count - 1)
    For i = 1 To lines.Count
        parts(i - 1) = lines(i)
    Next i
    JoinLines = Join(parts, vbLf)
End Function

Private Sub AppendNote(ByRef notes As String, ByVal note As String)
    If Len(notes) > 0 Then notes = notes & "；"
    notes = notes & note
End Sub

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 2813, "modArkFileText", message
End Sub
