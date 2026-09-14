# 只在新建 Excel 实例和虚构凭据夹具内验证，不修改业务工作簿。
param([switch]$ProbesOnly)
$ErrorActionPreference = 'Stop'
$reviewRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $reviewRoot -File | Where-Object {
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
    $tests = @(
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunCredentialTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunEmbeddedBridgeScriptSelfTests',
        'RunCalibrationBridgeProcessSelfTests',
        'RunReportPackageSeamSelfTests'
    )
    if ($ProbesOnly) { $tests = @() }
    foreach ($test in $tests) {
        $value = $excel.Run("'$($book.Name)'!$test")
        $results.Add([pscustomobject]@{test = $test; result = "$value"})
        Write-Output "$test : $value"
    }
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString(@'
Public Function ReviewArchiveProbe(ByVal archivePath As String) As String
    Dim ws As Worksheet
    Dim archived As Workbook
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
    ReviewArchiveProbe = "businessPasswordRetained=" & _
        CStr(archived.Worksheets(SETTINGS_SHEET).Range("D9").Value2 = "Review12") & _
        "; bootstrapPasswordRetained=" & _
        CStr(archived.Worksheets(SETTINGS_SHEET).Range("D10").Value2 = "Review34")
    archived.Close False
    Exit Function
ProbeFailed:
    ReviewArchiveProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function

Public Function ReviewCancelProbe() As String
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    ws.Range("B9").Value2 = "review-business"
    ws.Range("D9").Value2 = "Review12"
    SaveQueryCredentialFromSettings
    ReviewCancelProbe = "passwordRetainedAfterCancel=" & _
        CStr(ws.Range("D9").Value2 = "Review12")
End Function
'@)
    $archivePath = Join-Path $PSScriptRoot ('archive-' + [guid]::NewGuid() + '.xlsx')
    $excel.DisplayAlerts = $false
    $book.SaveAs((Join-Path $PSScriptRoot ('fixture-' + [guid]::NewGuid() + '.xlsm')), 52)
    $value = $excel.Run("'$($book.Name)'!ReviewArchiveProbe", $archivePath)
    $results.Add([pscustomobject]@{test = 'ReviewArchiveProbe'; result = "$value"})
    Write-Output "ReviewArchiveProbe : $value"

    # 仅在内存夹具中将系统对话框替换成取消返回值，其余保存逻辑保持原样。
    $adapter = $book.VBProject.VBComponents.Item('modQueryAdapter').CodeModule
    $adapterSource = $adapter.Lines(1, $adapter.CountOfLines)
    $adapterSource = $adapterSource.Replace(
        'Optional ByVal forBootstrap As Boolean = False) As Boolean',
        "Optional ByVal forBootstrap As Boolean = False) As Boolean`r`n    Exit Function")
    $adapter.DeleteLines(1, $adapter.CountOfLines)
    $adapter.AddFromString($adapterSource)
    $value = $excel.Run("'$($book.Name)'!ReviewCancelProbe")
    $results.Add([pscustomobject]@{test = 'ReviewCancelProbe'; result = "$value"})
    Write-Output "ReviewCancelProbe : $value"
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'review-results.json')
}
