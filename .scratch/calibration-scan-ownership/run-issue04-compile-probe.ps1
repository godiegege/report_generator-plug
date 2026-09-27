# Diagnostic: import worktree modules, force VBE "Compile VBAProject".
# The watchdog dismisses the compile-error dialog and logs it; on failure we
# also read the active code pane, which VBE leaves on the offending line.
$ErrorActionPreference = 'Stop'
# Derive the module root from this script's location: <root>/.scratch/<feature>/probe.ps1.
$root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$pidFile = Join-Path $env:TEMP ("issue04-cc-pid-" + [guid]::NewGuid().ToString('N') + '.txt')
$stopFile = Join-Path $env:TEMP ("issue04-cc-stop-" + [guid]::NewGuid().ToString('N') + '.txt')
$dialogLog = Join-Path $env:TEMP ("issue04-cc-dialogs-" + [guid]::NewGuid().ToString('N') + '.log')

$tokens = $null
$parseErrors = $null
$importAst = [Management.Automation.Language.Parser]::ParseFile(
    (Join-Path $root 'tools/import_modules_into_workbook.ps1'), [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw "import_modules_into_workbook.ps1 has parse errors: $($parseErrors[0].Message)"
}
foreach ($functionName in @('Read-ModuleSource', 'Split-ModuleSource')) {
    $definition = $importAst.Find({ param($node)
        $node -is [Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -eq $functionName
    }, $true)
    . ([scriptblock]::Create($definition.Extent.Text))
}

try {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class Issue04CompileProbe {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr hwnd, out int processId);
}
"@
    $excel = New-Object -ComObject Excel.Application
    $excelPid = 0
    [void][Issue04CompileProbe]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    $quotedArguments = @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $root 'tests/dismiss_excel_dialogs.ps1'),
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
        if ($file.Extension -eq '.cls') { $type = 2 }
        $component = $book.VBProject.VBComponents.Add($type)
        $component.Name = $item.Name
        if ($component.CodeModule.CountOfLines -gt 0) {
            $component.CodeModule.DeleteLines(1, $component.CodeModule.CountOfLines)
        }
        $component.CodeModule.AddFromString($item.Body)
    }
    Write-Host "Imported $($files.Count) modules."
    if (Test-Path -LiteralPath $dialogLog) { Remove-Item -LiteralPath $dialogLog -Force }
    $compileControl = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compileControl) { throw 'VBE compile command not available' }
    $compileControl.Execute()
    Start-Sleep -Milliseconds 800
    if (Test-Path -LiteralPath $dialogLog) {
        Write-Host 'COMPILE FAILED. Dialog log:'
        Get-Content -LiteralPath $dialogLog
        try {
            $pane = $excel.VBE.ActiveCodePane
            $startLine = 0; $startCol = 0; $endLine = 0; $endCol = 0
            $pane.GetSelection([ref]$startLine, [ref]$startCol, [ref]$endLine, [ref]$endCol)
            $moduleName = $pane.CodeModule.Parent.Name
            $lineText = $pane.CodeModule.Lines($startLine, 1)
            Write-Host "ERROR AT: $moduleName line $startLine col $startCol"
            Write-Host "SOURCE LINE: $lineText"
        } catch {
            Write-Host "cannot read active pane: $($_.Exception.Message)"
        }
    } else {
        Write-Host 'COMPILE OK'
    }
} catch {
    Write-Host "PROBE ERROR: $($_.Exception.Message)"
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    if ($null -ne $watchdog -and -not $watchdog.WaitForExit(3000)) {
        Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue
    }
    foreach ($path in @($pidFile, $stopFile, $dialogLog)) {
        Remove-Item -LiteralPath $path -ErrorAction SilentlyContinue
    }
}
