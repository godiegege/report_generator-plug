# 在独立隐藏实例中验证，不导入真实凭据模块，不保存测试工作簿。
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'assert-results.ps1')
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
        if ($reviewFile.Name -in 'modCalibrationBridge.bas', 'modQueryAdapter.bas',
            'modCalibrationBridgeSelfTest.bas', 'modEmissionReportCore.bas') {
            $reviewSource = (git show "HEAD:$($reviewFile.Name)") -join "`r`n"
        }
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
    $reviewTests = @('RunCalibrationBridgeProcessSelfTests')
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
        Join-Path $PSScriptRoot 'baseline-results.json'
    )
}
$reviewResults | Format-Table -AutoSize -Wrap

# 断言放在清理和结果写入之后：结果文件照常落盘，失败再反映到退出码
Assert-ReviewResults -Results $reviewResults -ExpectedTests $reviewTests
