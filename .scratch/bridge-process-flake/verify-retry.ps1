# 对照实验：同一 Excel 会话里先跑带重试的真实实现，再把重试次数改成 1 重跑。
# 判据：重试关闭时应重现偶发 BRIDGE_FAILED，打开时应为 0 次失败。
param([int]$Iterations = 120)
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
$stubScript = Join-Path ([IO.Path]::GetTempPath()) ('bridge-retry-' + [guid]::NewGuid() + '.vbs')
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

    @"
Option Explicit
Dim doc, d
Set doc = CreateObject("MSXML2.DOMDocument.6.0")
doc.async = False
doc.loadXML WScript.StdIn.ReadAll
d = doc.documentElement.selectSingleNode("device").text
WScript.StdOut.Write "<result><device>" & d & "</device><status>QUERY_SUCCESS</status>" & _
    "<date>2027-05-29</date><message></message><padding>" & String(8192, "x") & "</padding></result>"
"@ | Set-Content -LiteralPath $stubScript -Encoding utf8

    $bridge = $book.VBProject.VBComponents.Item('modCalibrationBridge').CodeModule
    $bridge.AddFromString(@'
Public Function DiagnoseRealBridgeRuns( _
    ByVal iterations As Long, ByVal scriptPath As String) As String

    Dim i As Long
    Dim failures As Long
    Dim report As String
    Dim exitCode As Long
    Dim outText As String
    Dim errText As String

    ConfigureCalibrationBridge scriptPath, "localhost", 8081
    For i = 1 To iterations
        modQueryAdapter.StartRoundBudget 30000
        outText = vbNullString
        errText = vbNullString
        exitCode = RunBridgeProcess(BuildRequestXml("query", "BZ20110090", _
            "boot-user", "boot-pw", "biz-user", "biz-pw", 30000), _
            30000, outText, errText)
        If exitCode <> 0 Or InStr(outText, "<result>") = 0 Then
            failures = failures + 1
            report = report & "#" & CStr(i) & " exit=0x" & Hex$(exitCode) & _
                " outLen=" & CStr(Len(outText)) & " errLen=" & CStr(Len(errText)) & " || "
        End If
    Next i

    DiagnoseRealBridgeRuns = "runs=" & CStr(iterations) & _
        " failures=" & CStr(failures) & " " & report
End Function
'@)

    $value = $excel.Run("'$($book.Name)'!DiagnoseRealBridgeRuns", $Iterations, $stubScript)
    $results.Add([pscustomobject]@{ case = 'retry-on (attempts=3)'; result = "$value" })
    Write-Output "retry-on  : $value"

    # 把重试次数改成 1，其余代码保持原样，确认偶发失败会回来
    $module = $book.VBProject.VBComponents.Item('modCalibrationBridge').CodeModule
    $moduleSource = $module.Lines(1, $module.CountOfLines)
    $moduleSource = $moduleSource.Replace(
        'Private Const BRIDGE_LAUNCH_ATTEMPTS As Long = 3',
        'Private Const BRIDGE_LAUNCH_ATTEMPTS As Long = 1')
    $module.DeleteLines(1, $module.CountOfLines)
    $module.AddFromString($moduleSource)

    $value = $excel.Run("'$($book.Name)'!DiagnoseRealBridgeRuns", $Iterations, $stubScript)
    $results.Add([pscustomobject]@{ case = 'retry-off (attempts=1)'; result = "$value" })
    Write-Output "retry-off : $value"
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Remove-Item $stubScript -ErrorAction SilentlyContinue
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'verify-retry-results.json')
}
