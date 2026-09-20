# 隔离 Excel 自测：设备编号窄列补零兜底（含定点变异），
# 不导入本地凭据，不打开业务工作簿。
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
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

    $test = 'RunDeviceExpiryRefreshSelfTests'
    $macro = "'$($book.Name)'!$test"

    # 1) 基线：未变异的源码必须全绿
    try { $baseline = "$($excel.Run($macro))" } catch { $baseline = 'ERROR: ' + $_.Exception.Message }
    $results.Add([pscustomobject]@{ run = 'baseline'; result = $baseline })
    Write-Output "baseline : $baseline"

    # 2) 定点变异：关掉 ZeroPaddedNumberText（窄列补零兜底），新断言必须转红
    $module = $book.VBProject.VBComponents.Item('modDeviceExpiryRefresh').CodeModule
    $target = 'Private Function ZeroPaddedNumberText(ByVal cell As Range) As String'
    $line = 0
    for ($i = 1; $i -le $module.CountOfLines; $i++) {
        if ($module.Lines($i, 1).Trim() -eq $target) { $line = $i; break }
    }
    if ($line -eq 0) { throw "mutation target not found: $target" }
    $module.InsertLines($line + 1, '    Exit Function')
    Write-Output "mutated  : inserted 'Exit Function' at line $($line + 1)"

    try { $mutated = "$($excel.Run($macro))" } catch { $mutated = 'ERROR: ' + $_.Exception.Message }
    $results.Add([pscustomobject]@{ run = 'mutant-no-zeropad-fallback'; result = $mutated })
    Write-Output "mutant   : $mutated"
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'results.json')
}
