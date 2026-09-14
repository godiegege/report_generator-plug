# 验证本轮 P1/P2 修复：沿用 run-review.ps1 的两个探针，只改断言方向。
# 只在新建 Excel 实例和虚构凭据夹具内运行，不修改业务工作簿。
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
$fixturePath = Join-Path $PSScriptRoot ('fixture-' + [guid]::NewGuid() + '.xlsm')
$archivePath = Join-Path $PSScriptRoot ('archive-' + [guid]::NewGuid() + '.xlsx')
$tempCopyPath = Join-Path $PSScriptRoot ('tempcopy-' + [guid]::NewGuid() + '.xlsm')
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

    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString(@'
Public Function VerifyArchiveProbe(ByVal archivePath As String) As String
    Dim ws As Worksheet
    Dim archived As Workbook
    Dim archivedWs As Worksheet
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws
    ws.Range("B9").Value2 = "review-business"
    ws.Range("D9").Value2 = "Review12"
    ws.Range("B10").Value2 = "review-bootstrap"
    ws.Range("D10").Value2 = "Review34"
    CreateArchiveWithoutLinks ThisWorkbook, archivePath
    Set archived = modOfficeSafety.OpenWorkbookSafely(archivePath)
    Set archivedWs = archived.Worksheets(SETTINGS_SHEET)
    VerifyArchiveProbe = "businessPasswordRetained=" & _
        CStr(archivedWs.Range("D9").Value2 = "Review12") & _
        "; bootstrapPasswordRetained=" & _
        CStr(archivedWs.Range("D10").Value2 = "Review34") & _
        "; businessUserRetained=" & _
        CStr(archivedWs.Range("B9").Value2 = "review-business") & _
        "; bootstrapUserRetained=" & _
        CStr(archivedWs.Range("B10").Value2 = "review-bootstrap") & _
        "; sourceWorkbookKept=" & _
        CStr(ws.Range("D9").Value2 = "Review12" And ws.Range("D10").Value2 = "Review34")
    archived.Close False
    Exit Function
ProbeFailed:
    VerifyArchiveProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function

Public Function VerifyTempCopyProbe(ByVal copyPath As String) As String
    Dim ws As Worksheet
    Dim copied As Workbook
    Dim copiedWs As Worksheet
    Dim captured As Variant
    Dim leaked As Boolean
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    ws.Range("B9").Value2 = "copy-business"
    ws.Range("D9").Value2 = "Copy12"
    ws.Range("B10").Value2 = "copy-bootstrap"
    ws.Range("D10").Value2 = "Copy34"

    captured = CaptureQueryCredentialCells(ThisWorkbook)
    ScrubQueryCredentialCells ThisWorkbook
    SaveWorkbookCopyOrRaise ThisWorkbook, copyPath
    RestoreQueryCredentialCells ThisWorkbook, captured

    Set copied = modOfficeSafety.OpenWorkbookSafely(copyPath)
    Set copiedWs = copied.Worksheets(SETTINGS_SHEET)
    leaked = (Len(CStr(copiedWs.Range("B9").Value2)) > 0) Or _
             (Len(CStr(copiedWs.Range("D9").Value2)) > 0) Or _
             (Len(CStr(copiedWs.Range("B10").Value2)) > 0) Or _
             (Len(CStr(copiedWs.Range("D10").Value2)) > 0)
    VerifyTempCopyProbe = "tempCopyHasCredentials=" & CStr(leaked) & _
        "; sourceRestored=" & CStr( _
            ws.Range("B9").Value2 = "copy-business" And _
            ws.Range("D9").Value2 = "Copy12" And _
            ws.Range("B10").Value2 = "copy-bootstrap" And _
            ws.Range("D10").Value2 = "Copy34")
    copied.Close False
    Exit Function
ProbeFailed:
    VerifyTempCopyProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function

Public Function VerifyCancelProbe() As String
    Dim ws As Worksheet
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    ws.Range("B9").Value2 = "review-business"
    ws.Range("D9").Value2 = "Review12"
    SaveQueryCredentialFromSettings
    VerifyCancelProbe = "passwordRetainedAfterCancel=" & _
        CStr(ws.Range("D9").Value2 = "Review12")
    Exit Function
ProbeFailed:
    VerifyCancelProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function
'@)

    $book.SaveAs($fixturePath, 52)
    $value = $excel.Run("'$($book.Name)'!VerifyArchiveProbe", $archivePath)
    $results.Add([pscustomobject]@{
        test = 'VerifyArchiveProbe'
        result = "$value"
        expected = 'businessPasswordRetained=False; bootstrapPasswordRetained=False; businessUserRetained=False; bootstrapUserRetained=False; sourceWorkbookKept=True'
    })
    Write-Output "VerifyArchiveProbe : $value"

    $value = $excel.Run("'$($book.Name)'!VerifyTempCopyProbe", $tempCopyPath)
    $results.Add([pscustomobject]@{
        test = 'VerifyTempCopyProbe'
        result = "$value"
        expected = 'tempCopyHasCredentials=False; sourceRestored=True'
    })
    Write-Output "VerifyTempCopyProbe : $value"

    # 仅在内存夹具中把系统对话框替换成取消返回值，其余保存逻辑保持原样。
    $adapter = $book.VBProject.VBComponents.Item('modQueryAdapter').CodeModule
    $adapterSource = $adapter.Lines(1, $adapter.CountOfLines)
    $adapterSource = $adapterSource.Replace(
        'Optional ByVal forBootstrap As Boolean = False) As Boolean',
        "Optional ByVal forBootstrap As Boolean = False) As Boolean`r`n    Exit Function")
    $adapter.DeleteLines(1, $adapter.CountOfLines)
    $adapter.AddFromString($adapterSource)
    $value = $excel.Run("'$($book.Name)'!VerifyCancelProbe")
    $results.Add([pscustomobject]@{
        test = 'VerifyCancelProbe'
        result = "$value"
        expected = 'passwordRetainedAfterCancel=True'
    })
    Write-Output "VerifyCancelProbe : $value"
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Remove-Item $fixturePath, $archivePath, $tempCopyPath -ErrorAction SilentlyContinue
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'verify-fixes-results.json')
}

$failed = $results | Where-Object { $_.result -ne $_.expected }
if ($failed) {
    foreach ($item in $failed) {
        Write-Output "MISMATCH $($item.test): got [$($item.result)] expected [$($item.expected)]"
    }
    exit 1
}
Write-Output "`nALL EXPECTED"
