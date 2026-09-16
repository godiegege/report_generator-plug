# 打开纯合成夹具验证持久化内容，再在内存注入格式缓存探针。
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    # 该文件由本轮探针生成，只含仓库代码与合成凭据；事件保持关闭。
    $excel.AutomationSecurity = 1
    $fixturePath = Join-Path $PSScriptRoot 'synthetic-credential-copy.xlsm'
    $book = $excel.Workbooks.Open($fixturePath, 0, $true)
    $module = $book.VBProject.VBComponents.Item('modQueryCredentialLocal').CodeModule
    $retained = $module.Lines(1, $module.CountOfLines).Contains('synthetic-secret-marker')
    Write-Output "reopenedLocalCredentialRetained=$retained"
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(
        [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'cache-probe.bas')))
    $excel.AutomationSecurity = 1
    $value = $excel.Run("'$($book.Name)'!ReviewLargeScopeCache")
    Write-Output "ReviewLargeScopeCache : $value"
    [pscustomobject]@{
        reopenedLocalCredentialRetained = $retained
        cacheProbe = $value
    } | ConvertTo-Json | Set-Content -LiteralPath (
        Join-Path $PSScriptRoot 'cache-results.json') -Encoding utf8
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
