# 桥接子进程偶发 BRIDGE_FAILED 的定位脚本。
# 两组实验各跑 N 次，区分"生产读取路径"与"自测替身脚本"两种可能：
#   A 组：最小替身脚本，只写 stdout —— 只考验 RunBridgeProcess 自身
#   B 组：自测同款替身，额外往 .calls 日志追加一行 —— 复现自测现场
param([int]$Iterations = 40)
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $repoRoot -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
        $componentType = 1
        if ($file.Extension -eq '.cls') {
            $componentType = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($componentType)
        $component.Name = $file.BaseName
        $component.CodeModule.AddFromString($source)
    }
    Write-Output "Imported $($files.Count) modules"

    # 探针注入 modCalibrationBridge，才能调到私有的 ScriptHostPath / BuildRequestXml 等
    $bridge = $book.VBProject.VBComponents.Item('modCalibrationBridge').CodeModule
    $bridge.AddFromString(@'
Public Function DiagnoseBridgeProcessRuns( _
    ByVal iterations As Long, ByVal scriptPath As String) As String

    Dim i As Long
    Dim failures As Long
    Dim lineText As String
    Dim report As String

    ConfigureCalibrationBridge scriptPath, "localhost", 8081
    For i = 1 To iterations
        modQueryAdapter.StartRoundBudget 30000
        lineText = DiagnoseOneBridgeRun()
        If Len(lineText) > 0 Then
            failures = failures + 1
            report = report & "#" & CStr(i) & " " & lineText & " || "
        End If
    Next i

    DiagnoseBridgeProcessRuns = "runs=" & CStr(iterations) & _
        " failures=" & CStr(failures) & " " & report
End Function

Private Function DiagnoseOneBridgeRun() As String

    Dim fileSystem As Object
    Dim hostPath As String
    Dim scriptPath As String
    Dim stdOutPath As String
    Dim stdErrPath As String
    Dim commandLine As String
    Dim process As Object
    Dim processId As Long
    Dim stdInText As String
    Dim inputFile As Object
    Dim firstErrNumber As Long
    Dim firstErrText As String
    Dim firstText As String
    Dim retryCount As Long
    Dim retryText As String
    Dim reportedSize As Double
    Dim exitCodeValue As Long
    Dim note As String

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    hostPath = ScriptHostPath()
    scriptPath = ResolveBridgeScriptPath()
    stdInText = BuildRequestXml("query", "BZ20110090", _
        "boot-user", "boot-pw", "biz-user", "biz-pw", 30000)

    stdOutPath = fileSystem.BuildPath( _
        fileSystem.GetSpecialFolder(2), fileSystem.GetTempName & ".out")
    stdErrPath = fileSystem.BuildPath( _
        fileSystem.GetSpecialFolder(2), fileSystem.GetTempName & ".err")
    CreateEmptyBridgeTempFile fileSystem, stdOutPath
    CreateEmptyBridgeTempFile fileSystem, stdErrPath

    commandLine = Chr$(34) & Environ$("ComSpec") & Chr$(34) & " /d /s /c " & _
        Chr$(34) & Chr$(34) & hostPath & Chr$(34) & _
        " //NoLogo //E:VBScript //T:35 " & _
        Chr$(34) & scriptPath & Chr$(34) & " >" & Chr$(34) & stdOutPath & Chr$(34) & _
        " 2>" & Chr$(34) & stdErrPath & Chr$(34) & Chr$(34)

    On Error Resume Next
    Set process = CreateObject("WScript.Shell").Exec(commandLine)
    If Err.Number <> 0 Then
        DiagnoseOneBridgeRun = "execErr=" & CStr(Err.Number) & "/" & Err.Description
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    processId = process.ProcessID
    process.StdIn.Write stdInText
    If Err.Number <> 0 Then
        note = note & " stdinWriteErr=" & CStr(Err.Number)
        Err.Clear
    End If
    process.StdIn.Close
    If Err.Number <> 0 Then
        note = note & " stdinCloseErr=" & CStr(Err.Number)
        Err.Clear
    End If
    On Error GoTo 0

    Do While process.Status = 0
        DoEvents
        Sleep 15
    Loop
    exitCodeValue = process.exitCode

    ' 第一次读取完全照抄 ReadBridgeTempText 的方式，但把失败原因记下来
    On Error Resume Next
    Set inputFile = fileSystem.OpenTextFile(stdOutPath, 1, False, -2)
    firstErrNumber = Err.Number
    firstErrText = Err.Description
    Err.Clear
    If firstErrNumber = 0 Then
        firstText = inputFile.ReadAll
        If Err.Number <> 0 Then
            firstErrNumber = Err.Number
            firstErrText = "ReadAll:" & Err.Description
            Err.Clear
        End If
        inputFile.Close
        Err.Clear
    End If
    On Error GoTo 0

    If firstErrNumber = 0 And InStr(firstText, "<result>") > 0 And exitCodeValue = 0 Then
        SafeDeleteBridgeTempFile fileSystem, stdOutPath
        SafeDeleteBridgeTempFile fileSystem, stdErrPath
        Exit Function
    End If

    ' 失败了：重试读取，看是不是"稍后就能读到"，并记录文件系统报告的大小
    On Error Resume Next
    For retryCount = 1 To 40
        Sleep 25
        retryText = vbNullString
        Set inputFile = fileSystem.OpenTextFile(stdOutPath, 1, False, -2)
        If Err.Number = 0 Then
            retryText = inputFile.ReadAll
            inputFile.Close
        End If
        Err.Clear
        If InStr(retryText, "<result>") > 0 Then Exit For
    Next retryCount
    reportedSize = -1
    reportedSize = fileSystem.GetFile(stdOutPath).Size
    Err.Clear
    On Error GoTo 0

    DiagnoseOneBridgeRun = "exit=" & CStr(exitCodeValue) & _
        " firstErr=" & CStr(firstErrNumber) & "/" & Left$(firstErrText, 60) & _
        " firstLen=" & CStr(Len(firstText)) & _
        " retries=" & CStr(retryCount) & _
        " retryLen=" & CStr(Len(retryText)) & _
        " size=" & CStr(reportedSize) & _
        " stderr=[" & Left$(Replace(Replace( _
            ReadBridgeTempText(fileSystem, stdErrPath), vbCr, " "), vbLf, " "), 100) & "]" & _
        note

    SafeDeleteBridgeTempFile fileSystem, stdOutPath
    SafeDeleteBridgeTempFile fileSystem, stdErrPath
End Function
'@)

    $tempDir = [IO.Path]::GetTempPath()
    $minimalScript = Join-Path $tempDir ('bridge-flake-min-' + [guid]::NewGuid() + '.vbs')
    $callLogScript = Join-Path $tempDir ('bridge-flake-log-' + [guid]::NewGuid() + '.vbs')
    $callLogPath = $callLogScript + '.calls'

    # A 组：最小替身，只读 stdin、写 stdout，和自测同样带 8KB 填充
    @"
Option Explicit
Dim doc, d
Set doc = CreateObject("MSXML2.DOMDocument.6.0")
doc.async = False
doc.loadXML WScript.StdIn.ReadAll
d = doc.documentElement.selectSingleNode("device").text
WScript.StdOut.Write "<result><device>" & d & "</device><status>QUERY_SUCCESS</status>" & _
    "<date>2027-05-29</date><message></message><padding>" & String(8192, "x") & "</padding></result>"
"@ | Set-Content -LiteralPath $minimalScript -Encoding utf8

    # B 组：与 modCalibrationBridgeSelfTest 同款，额外往 .calls 追加一行
    @"
Option Explicit
Dim doc, d, fso
Set fso = CreateObject("Scripting.FileSystemObject")
fso.OpenTextFile("$callLogPath", 8, True).WriteLine "call"
Set doc = CreateObject("MSXML2.DOMDocument.6.0")
doc.async = False
doc.loadXML WScript.StdIn.ReadAll
d = doc.documentElement.selectSingleNode("device").text
WScript.StdOut.Write "<result><device>" & d & "</device><status>QUERY_SUCCESS</status>" & _
    "<date>2027-05-29</date><message></message><padding>" & String(8192, "x") & "</padding></result>"
"@ | Set-Content -LiteralPath $callLogScript -Encoding utf8

    foreach ($case in @(
        @{ name = 'A-minimal'; path = $minimalScript },
        @{ name = 'B-selftest-style'; path = $callLogScript })) {
        $value = $excel.Run("'$($book.Name)'!DiagnoseBridgeProcessRuns", $Iterations, $case.path)
        $results.Add([pscustomobject]@{ case = $case.name; result = "$value" })
        Write-Output "$($case.name) : $value"
    }
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Remove-Item $minimalScript, $callLogScript, $callLogPath -ErrorAction SilentlyContinue
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'diagnose-results.json')
}
