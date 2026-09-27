# Run isolated Excel tests without importing local credentials.
# 议题 04 运行器：在 02 的基线与一致性测试之外，加入扫描边界自测；变异体锚点随
# 表头识别实现迁入 modEquipmentTableScan 同步调整。
param([ValidateSet('Focused', 'Full', 'Mutation')][string]$Mode = 'Focused')

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$runDir = Join-Path ([IO.Path]::GetTempPath()) ('issue04-' + [guid]::NewGuid())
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
public class Issue04Window {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr hwnd, out int processId);
}
"@
    $excel = New-Object -ComObject Excel.Application
    $excelPid = 0
    [void][Issue04Window]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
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
        'RunCalibrationScanBoundarySelfTests'
    )
    if ($Mode -eq 'Full') {
        $tests = @(
            'RunCalibrationValidityBaselineSelfTests',
            'RunCalibrationValidityParitySelfTests',
            'RunCalibrationScanBoundarySelfTests',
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
        if (-not $passed) { throw "Test failed: $test" }
    }
    Write-Host "MODE=$Mode TESTCOUNT=$($tests.Count)"

    if ($Mode -eq 'Mutation') {
        $mutations = @(
            @{
                name = 'validation-header'; module = 'modEquipmentTableScan'
                anchor = '    normalizedText = NormalizeValidityHeaderText(headerText)'
                insert = "    Exit Function 'ISSUE04_MUTATION"
                entry = 'RunCalibrationValidityBaselineSelfTests'
                # Chinese case-name prefix of baseline case 01, escaped to keep this file ASCII.
                failure = '^FAIL:.*\u57FA\u7EBF 01\uFF1A'
            },
            @{
                name = 'refresh-header'; module = 'modEquipmentTableScan'
                anchor = 'U("6709,6548,5230,671F"))'
                insert = '    CalibrationHeaderLabels = Array("unused") ''ISSUE04_MUTATION'
                entry = 'RunCalibrationValidityParitySelfTests'
                # Chinese case-name prefix of parity case 01, escaped to keep this file ASCII.
                failure = '^FAIL:.*\u4E00\u81F4\u6027 01\uFF1A'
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
