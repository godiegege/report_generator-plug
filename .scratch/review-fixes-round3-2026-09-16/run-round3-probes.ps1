# 在全新的 Excel 实例里导入全部仓库模块，跑第三轮审查修复的探针。
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path

$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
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

    $probeSource = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'round3-probes.bas'))
    $probeSource = [regex]::Replace($probeSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
    $probeModule = $book.VBProject.VBComponents.Add(1)
    $probeModule.Name = 'modRound3Probes'
    $probeModule.CodeModule.AddFromString($probeSource)

    $probes = @(
        @{ name = 'Round3DeviceReplaceProbe'; fixture = 'device-replace-fixture.xlsx' },
        @{ name = 'Round3DeviceChangeWithoutExpiryResetProbe'; fixture = 'device-change-no-reset.xlsx' },
        @{ name = 'Round3IntervalAuditProbe'; fixture = 'interval-audit-fixture.xlsx' },
        @{ name = 'Round3ReopenProbe';        fixture = 'round3-reopen-fixture.xlsx' },
        @{ name = 'Round3SameDateReplaceProbe'; fixture = 'round3-same-date-fixture.xlsx' }
    )
    foreach ($probe in $probes) {
        $path = Join-Path $PSScriptRoot $probe.fixture
        try   { $value = $excel.Run("'$($book.Name)'!$($probe.name)", $path) }
        catch { $value = 'HARNESS_ERROR: ' + ($_.Exception.Message -replace '\s+', ' ') }
        $results.Add([pscustomobject]@{ test = $probe.name; result = "$value" })
        Write-Host ("{0,-26} {1}" -f $probe.name, $value)
    }
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ test = 'FATAL'; result = "$($_.Exception.Message)" })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'round3-probe-results.json')
}
