# Run isolated Excel tests without importing local credentials.
# 议题 05 运行器：在 04 的基线、一致性与扫描边界自测之外，加入自动更新表头口径对齐
# 自测；表头变异体改为“自动更新重新套用旧表头口径”的口径分叉变异体。
# 逐项运行、不因单项失败中止，便于在改造前一次看清全部红灯。
param([ValidateSet('Focused', 'Full', 'Mutation')][string]$Mode = 'Focused')

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$runDir = Join-Path ([IO.Path]::GetTempPath()) ('issue05-' + [guid]::NewGuid())
$null = New-Item -ItemType Directory -Path $runDir
$pidFile = Join-Path $runDir 'excel-pid.txt'
$stopFile = Join-Path $runDir 'watchdog-stop.txt'
$dialogLog = Join-Path $runDir 'dialogs.log'
$watchdogScript = Join-Path $root 'tests/dismiss_excel_dialogs.ps1'
$results = [Collections.Generic.List[object]]::new()
$excel = $null
$book = $null
$watchdog = $null

# Reuse production source decoding and header handling without running the importer's main body.
$tokens = $null
$parseErrors = $null
$importPath = Join-Path $root 'tools/import_modules_into_workbook.ps1'
$importAst = [Management.Automation.Language.Parser]::ParseFile(
    $importPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) { throw 'Production importer has syntax errors.' }
foreach ($functionName in @('Read-ModuleSource', 'Split-ModuleSource')) {
    $definition = $importAst.Find({ param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -eq $functionName
    }, $true)
    if ($null -eq $definition) { throw "Missing importer function: $functionName" }
    . ([scriptblock]::Create($definition.Extent.Text))
}

# Existing bridge self-tests temporarily replace these values. Restore outside Excel too.
$bridgeKey = 'HKCU:\Software\VB and VBA Program Settings\EmissionReport\CalibrationBridge'
$bridgeNames = @('Script', 'Host', 'Port')
$bridgeSaved = @{}
foreach ($name in $bridgeNames) {
    $bridgeSaved[$name] = (Get-ItemProperty -LiteralPath $bridgeKey -Name $name `
        -ErrorAction SilentlyContinue).$name
}

function Invoke-Test([string]$entry) {
    try { return [string]$excel.Run("'$($book.Name)'!$entry") }
    catch { return "RUN-ERROR: $($_.Exception.Message)" }
}

function Test-Passed([string]$value) {
    return $value -match 'PASS' -and $value -notmatch 'FAIL|ERROR'
}

function Add-Result([string]$name, [bool]$passed, [string]$detail) {
    $results.Add([pscustomobject]@{ test = $name; passed = $passed; detail = $detail })
    Write-Host "$name : $(if ($passed) { 'PASS' } else { 'FAIL' })"
    if (-not $passed -or $Mode -eq 'Mutation') { Write-Host $detail }
}

function Find-Line([object]$code, [string]$anchor) {
    $lines = $code.Lines(1, $code.CountOfLines) -split '\r?\n'
    $lineNumbers = @(for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i].Contains($anchor)) { $i + 1 }
    })
    if ($lineNumbers.Count -ne 1) { throw "Expected one mutation anchor: $anchor" }
    return $lineNumbers[0]
}

try {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class Issue05Window {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr hwnd, out int processId);
}
"@
    $excel = New-Object -ComObject Excel.Application
    $excelPid = 0
    [void][Issue05Window]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    $quotedArguments = @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $watchdogScript,
        '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dialogLog
    ) | ForEach-Object { '"' + $_ + '"' }
    $watchdog = Start-Process powershell -PassThru -WindowStyle Hidden `
        -ArgumentList $quotedArguments
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $item = Split-ModuleSource (Read-ModuleSource $file.FullName) $file.BaseName
        $type = 1
        if ($file.Extension -eq '.cls') {
            $type = 2
        }
        $component = $book.VBProject.VBComponents.Add($type)
        $component.Name = $item.Name
        if ($component.CodeModule.CountOfLines -gt 0) {
            $component.CodeModule.DeleteLines(1, $component.CodeModule.CountOfLines)
        }
        $component.CodeModule.AddFromString($item.Body)
    }
    Write-Host "Imported $($files.Count) modules into isolated Excel process $excelPid."
    $tests = @(
        'RunCalibrationValidityBaselineSelfTests',
        'RunCalibrationValidityParitySelfTests',
        'RunCalibrationScanBoundarySelfTests',
        'RunHeaderAlignmentRefreshSelfTests',
        'RunHiddenRecordSheetRefreshSelfTests'
    )
    if ($Mode -eq 'Full') {
        $tests = @(
            'RunCalibrationValidityBaselineSelfTests',
            'RunCalibrationValidityParitySelfTests',
            'RunCalibrationScanBoundarySelfTests',
            'RunHeaderAlignmentRefreshSelfTests',
            'RunHiddenRecordSheetRefreshSelfTests',
            'RunAllDeviceExpiryTests',
            'RunMultiVehicleDeviceExpirySelfTests',
            'RunMultiVehicleReportSelfTests',
            'RunReportProofreadingCacheSelfTests',
            'RunQueryCredentialSecuritySelfTests',
            'RunEmbeddedBridgeScriptSelfTests',
            'RunCalibrationBridgeProcessSelfTests',
            'RunReportPackageSeamSelfTests',
            'RunExternalWorkbookSourceParsingSelfTests',
            'RunOutputFormulaValidationSelfTests'
        )
    }
    foreach ($test in $tests) {
        $value = Invoke-Test $test
        $passed = Test-Passed $value
        Add-Result $test $passed $value
    }
    Write-Host "MODE=$Mode TESTCOUNT=$($tests.Count)"

    if ($Mode -eq 'Mutation' -and @($results | Where-Object { -not $_.passed }).Count -gt 0) {
        throw 'Baseline tests failed; mutation run skipped.'
    }
    if ($Mode -eq 'Mutation') {
        $mutations = @(
            @{
                name = 'validation-header'; module = 'modEquipmentTableScan'
                anchor = '    normalizedText = NormalizeValidityHeaderText(headerText)'
                insert = "    Exit Function 'ISSUE05_MUTATION"
                entry = 'RunCalibrationValidityBaselineSelfTests'
                # 基线 01 的中文用例名前缀，以 \u 转义写出，正则不依赖本文件的编码。
                failure = '^FAIL:.*\u57FA\u7EBF 01\uFF1A'
            },
            @{
                # 自动更新在消费扫描结果时重新套用旧的表头口径（保留换行的归一化），
                # 过滤掉旧口径不认的表头下的候选。插入行只能收窄、不能新增候选，所以只
                # 模拟收窄一侧的分叉（换行表头被漏认）；放宽一侧（裸“有效期”、“有效到期”）
                # 由一致性 14、15 在 04 代码上的红灯证明。
                name = 'refresh-header-divergence'; module = 'modDeviceExpiryRefresh'
                anchor = 'Case modEquipmentTableScan.SCAN_EVENT_CANDIDATE'
                insert = '                If Not modEquipmentTableScan.IsCalibrationHeaderText(' +
                    'modEquipmentTableScan.NormalizeScanHeaderText(' +
                    'CStr(scanEvent("HeaderCell").Value2))) Then ' +
                    'scanEvent("RejectReason") = -1 ''ISSUE05_MUTATION'
                entry = 'RunCalibrationValidityParitySelfTests'
                # 一致性 11 的中文用例名前缀，以 \u 转义写出，正则不依赖本文件的编码。
                failure = '^FAIL:.*\u4E00\u81F4\u6027 11\uFF1A'
            }
        )
        foreach ($mutation in $mutations) {
            $code = $book.VBProject.VBComponents.Item($mutation.module).CodeModule
            $line = (Find-Line $code $mutation.anchor) + 1
            $code.InsertLines($line, $mutation.insert)
            try {
                $value = Invoke-Test $mutation.entry
                # Compilation/runtime errors are harness failures, never killed mutants.
                $killed = $value -match $mutation.failure -and $value -notmatch 'RUN-ERROR'
                Add-Result $mutation.name $killed $value
            } finally {
                if ($code.Lines($line, 1) -ne $mutation.insert) {
                    throw 'Mutation line moved; refusing to delete a different line.'
                }
                $code.DeleteLines($line, 1)
            }
            $value = Invoke-Test $mutation.entry
            Add-Result ($mutation.name + '-restored') (Test-Passed $value) $value
        }
    }
} catch {
    Add-Result 'harness' $false $_.Exception.Message
} finally {
    # Shut Excel down first so a failed registry restore cannot leave the process running.
    if ($null -ne $book) {
        try { $book.Close($false) } catch { Add-Result 'close' $false $_.Exception.Message }
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { Add-Result 'quit' $false $_.Exception.Message }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    foreach ($name in $bridgeNames) {
        try {
            if ($null -eq $bridgeSaved[$name]) {
                Remove-ItemProperty -LiteralPath $bridgeKey -Name $name `
                    -ErrorAction SilentlyContinue
            } else {
                Set-ItemProperty -LiteralPath $bridgeKey -Name $name -Value $bridgeSaved[$name]
            }
        } catch {
            Add-Result "restore-$name" $false $_.Exception.Message
        }
    }
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    if ($null -ne $watchdog -and -not $watchdog.WaitForExit(3000)) {
        Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path -LiteralPath $dialogLog) {
        Add-Result 'unexpected-dialog' $false (Get-Content -LiteralPath $dialogLog -Raw)
    }
    # Only remove this run's known temporary files; never recurse over computed paths.
    foreach ($path in @($pidFile, $stopFile, $dialogLog)) {
        Remove-Item -LiteralPath $path -ErrorAction SilentlyContinue
    }
    Remove-Item -LiteralPath $runDir -ErrorAction SilentlyContinue
}
if ($results.Count -eq 0 -or @($results | Where-Object { -not $_.passed }).Count -gt 0) {
    exit 1
}
Write-Host 'ALL PASS'
