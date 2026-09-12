# 在独立隐藏实例中验证，不导入真实凭据模块，不保存测试工作簿。
$ErrorActionPreference = 'Stop'
$reviewRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$reviewResults = [Collections.Generic.List[object]]::new()
$reviewExcel = New-Object -ComObject Excel.Application
try {
    $reviewExcel.Visible = $false
    $reviewExcel.DisplayAlerts = $false
    $reviewBook = $reviewExcel.Workbooks.Add()
    $reviewFiles = Get-ChildItem -LiteralPath $reviewRoot -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($reviewFile in $reviewFiles) {
        $reviewSource = [IO.File]::ReadAllText($reviewFile.FullName)
        $reviewType = 1
        if ($reviewFile.Extension -eq '.cls') {
            $reviewType = 2
            $reviewSource = $reviewSource.Substring($reviewSource.IndexOf('Option Explicit'))
        }
        $reviewSource = [regex]::Replace($reviewSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $reviewComponent = $reviewBook.VBProject.VBComponents.Add($reviewType)
        $reviewComponent.Name = $reviewFile.BaseName
        $reviewComponent.CodeModule.AddFromString($reviewSource)
    }
    $reviewProbe = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'review-probes.bas'))
    $reviewBook.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(
        $reviewProbe
    )
    $reviewTests = @(
        'RunReportProofreadingCacheSelfTests', 'RunDeviceRefreshWorkflowSelfTests',
        'RunDeviceExpiryRefreshSelfTests', 'RunAdapterControlledTests',
        'RunBudgetControlledTests', 'RunReportPackageSeamSelfTests',
        'RunCalibrationBridgeProcessSelfTests', 'ReviewIncompleteParallelTable',
        'ReviewUnhideRowCache'
    )
    foreach ($reviewTest in $reviewTests) {
        $reviewWatch = [Diagnostics.Stopwatch]::StartNew()
        $reviewResult = $reviewExcel.Run("'$($reviewBook.Name)'!$reviewTest")
        $reviewResults.Add([pscustomobject]@{
            test = $reviewTest
            result = $reviewResult
            elapsedMs = $reviewWatch.ElapsedMilliseconds
        })
    }
} finally {
    if ($null -ne $reviewBook) { $reviewBook.Close($false) }
    $reviewExcel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($reviewExcel)
    $reviewResults | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'results.json'
    )
}
$reviewResults | Format-Table -AutoSize -Wrap
