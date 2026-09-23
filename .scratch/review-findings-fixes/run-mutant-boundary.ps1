# 变异验证：把 ResolveCalibrationScanWindow 的边界守卫改回无条件截断，
# 确认新增的附注回归用例确实会失败（否则它不是有效的回归测试）。
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [Parameter(Mandatory = $true)][string]$OutFile,
    [switch]$NoMutate
)
$ErrorActionPreference = 'Stop'

$guard = @'
                        If modEmissionReportCore.CalibrationHeaderHasNameColumn( _
                            ws, valueCell) Then GoTo BoundaryFound
'@
$plain = @'
                        GoTo BoundaryFound
'@

$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $Root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    $files = @($files) + @(Get-Item -LiteralPath (Join-Path $PSScriptRoot 'modNoteFixtureProbe.bas'))
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
        if ((-not $NoMutate) -and $file.Name -eq 'modDeviceExpiryRefresh.bas') {
            $before = $source
            $g = (($guard -replace "`r`n", "`n") -replace "`n", "`r`n")
            $p = (($plain -replace "`r`n", "`n") -replace "`n", "`r`n")
            $source = $source.Replace($g, $p)
            if ($source -eq $before) { throw '未找到待变异的边界守卫，变异验证无效。' }
            Write-Host 'mutated modDeviceExpiryRefresh.bas (guard removed)'
        }
        $type = 1
        if ($file.Extension -eq '.cls') {
            $type = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($type)
        $component.Name = $file.BaseName
        $component.CodeModule.AddFromString($source)
    }
    Write-Host "imported $($files.Count) modules"

    foreach ($test in @('RunNoteFixtureValidationProbe', 'RunCalibrationScanBoundarySelfTests')) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try   { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = 'HARNESS_ERROR: ' + ($_.Exception.Message -replace '\s+', ' ') }
        $results.Add([pscustomobject]@{
                test = $test; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds
            })
        Write-Host ("{0,-38} {1}" -f $test, $value)
    }
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ test = 'FATAL'; result = "$($_.Exception.Message)"; elapsedMs = 0 })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 $OutFile
}
