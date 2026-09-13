# 使用独立隐藏实例和隔离缓存，不访问真实凭据，不改写业务模块。
$ErrorActionPreference = 'Stop'
$reviewRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$reviewCacheRoot = Join-Path $PSScriptRoot 'isolated-cache'
$reviewResults = [Collections.Generic.List[object]]::new()
$reviewExcel = New-Object -ComObject Excel.Application
$reviewBook = $null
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
        if ($reviewFile.Name -eq 'modCalibrationBridge.bas') {
            $reviewReplacement = 'localAppData = "' + $reviewCacheRoot + '"'
            $reviewSource = $reviewSource.Replace(
                'localAppData = Environ$("LOCALAPPDATA")', $reviewReplacement
            )
            $reviewSource += "`r`n" + [IO.File]::ReadAllText(
                (Join-Path $PSScriptRoot 'cache-probes.bas')
            )
        }
        $reviewComponent = $reviewBook.VBProject.VBComponents.Add($reviewType)
        $reviewComponent.Name = $reviewFile.BaseName
        $reviewComponent.CodeModule.AddFromString($reviewSource)
    }
    $reviewProbes = @(
        'ReviewMissingEmbeddedCache',
        'ReviewTruncatedEmbeddedCache',
        'ReviewChangedEmbeddedCache'
    )
    foreach ($reviewTest in $reviewProbes) {
        $reviewResult = $reviewExcel.Run("'$($reviewBook.Name)'!$reviewTest")
        $reviewResults.Add([pscustomobject]@{test = $reviewTest; result = $reviewResult})
    }
} finally {
    if ($null -ne $reviewBook) { $reviewBook.Close($false) }
    $reviewExcel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($reviewExcel)
    $reviewResults | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'cache-results.json'
    )
}
$reviewResults | Format-Table -AutoSize -Wrap
