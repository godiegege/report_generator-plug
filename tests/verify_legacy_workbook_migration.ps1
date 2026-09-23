$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$tempDir = Join-Path $env:TEMP ("legacy-migration-" + [guid]::NewGuid().ToString('N'))
$sourcePath = Join-Path $tempDir 'legacy.xlsm'
$outputPath = Join-Path $tempDir 'migrated.xlsm'
$excel = $null
$book = $null
$watchdog = $null
$dialogLog = Join-Path $tempDir 'dialogs.log'
$pidFile = Join-Path $tempDir 'excel-pid.txt'
$stopFile = Join-Path $tempDir 'watchdog-stop.txt'

function Assert([bool]$condition, [string]$message) {
    if (-not $condition) { throw $message }
}

function Add-Button([object]$sheet, [string]$name, [string]$action) {
    $button = $sheet.Buttons().Add(20, 20, 140, 24)
    $button.Name = $name
    $button.OnAction = $action
}

function Has-Shape([object]$sheet, [string]$name) {
    foreach ($shape in $sheet.Shapes) {
        if ($shape.Name -eq $name) { return $true }
    }
    return $false
}

function New-Excel() {
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.EnableEvents = $false
    $app.AutomationSecurity = 1
    return $app
}

New-Item -ItemType Directory -Path $tempDir | Out-Null
try {
    $excel = New-Excel
    $book = $excel.Workbooks.Add()
    $business = $book.Worksheets.Item(1)
    $business.Name = 'Business'
    $business.Range('A1').Value2 = 'unchanged'
    $lineBreak = [string][char]13 + [string][char]10
    foreach ($name in @('modArkImageResults', 'modArkImageMapping', 'modArkFileText',
                        'modArkJson', 'modArkResultTextScript')) {
        $component = $book.VBProject.VBComponents.Add(1)
        $component.Name = $name
        $component.CodeModule.AddFromString(
            (@('Option Explicit', 'Public Sub RetiredPlaceholder()', 'End Sub') -join $lineBreak))
    }
    $custom = $book.VBProject.VBComponents.Add(1)
    $custom.Name = 'BusinessMacro'
    $custom.CodeModule.AddFromString((@(
        'Option Explicit'
        'Public Function BusinessProbe() As String'
        'BusinessProbe = "KEEP"'
        'End Function'
    ) -join $lineBreak))

    $panel = $book.Worksheets.Add()
    $panel.Name = '结果识别'
    $panel.Range('XFD1').Value2 = 'ER_ARK_IMAGE_PANEL_V1'
    Add-Button $panel 'ER_ARK_SELECT' "'legacy.xlsm'!modArkImageResults.SelectResultFile"
    $review = $book.Worksheets.Add()
    $review.Name = '识别核对_0923_100000'
    $review.Range('XFD1').Value2 = 'ER_ARK_IMAGE_REVIEW_V1'
    $review.Range('A8').Value2 = 'NOx'
    $review.Range('T8').Value2 = 'written 2026-09-23'
    Add-Button $review 'ER_ARK_APPLY' "'legacy.xlsm'!modArkImageResults.ApplyReviewedImageResults"
    Add-Button $review 'ER_ARK_EXTRACT' "'legacy.xlsm'!ExtractResultFile"
    # The source image has no macro and is the evidence reviewers compare against.
    Add-Type -AssemblyName System.Drawing
    $imagePath = Join-Path $tempDir 'source.png'
    $bitmap = New-Object System.Drawing.Bitmap 40, 30
    $bitmap.Save($imagePath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bitmap.Dispose()
    $image = $review.Shapes.AddPicture($imagePath, $false, $true, 10, 200, -1, -1)
    $image.Name = 'ER_ARK_SOURCE_IMAGE'
    $userSheet = $book.Worksheets.Add()
    $userSheet.Name = '图片结果识别'
    $userSheet.Range('A1').Value2 = 'user content'
    Add-Button $userSheet 'ER_ARK_SELECT' "'legacy.xlsm'!BusinessMacro.BusinessProbe"
    Add-Button $business 'OldRenamedButton' "'legacy.xlsm'!modArkImageResults.ExtractResultFile"
    Add-Button $business 'ExternalButton' "'another.xlsm'!modArkImageResults.ExtractResultFile"
    Add-Button $business 'UnqualifiedButton' "'legacy.xlsm'!ApplyReviewedImageResults"
    $book.SaveAs($sourcePath, 52)
    $book.Close($false)
    $book = $null
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $excel = $null

    $importer = Join-Path $root 'tools/import_modules_into_workbook.ps1'
    $shell = Join-Path $env:SystemRoot 'System32/WindowsPowerShell/v1.0/powershell.exe'
    $quote = [string][char]34
    $importArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        ($quote + $importer + $quote), '-Source', ($quote + $sourcePath + $quote),
        '-Output', ($quote + $outputPath + $quote), '-NoVerify', '-SkipLocalCredential',
        '-KeepRetiredApiKey')
    $watchOptions = @{
        FilePath = $shell
        PassThru = $true
        WindowStyle = 'Hidden'
    }
    $stdout = Join-Path $tempDir 'stdout.txt'
    $stderr = Join-Path $tempDir 'stderr.txt'
    $startOptions = @{
        FilePath = $shell
        ArgumentList = $importArgs
        PassThru = $true
        WindowStyle = 'Hidden'
        RedirectStandardOutput = $stdout
        RedirectStandardError = $stderr
    }
    $priorExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $process = Start-Process @startOptions
    $newExcel = $null
    for ($attempt = 0; $attempt -lt 60 -and $null -eq $newExcel; $attempt++) {
        if ($process.WaitForExit(500)) { break }
        $newExcel = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object {
            $priorExcelIds -notcontains $_.Id
        } | Sort-Object StartTime -Descending | Select-Object -First 1
    }
    if ($null -ne $newExcel) {
        Set-Content -LiteralPath $pidFile -Value $newExcel.Id -Encoding ascii
        $watchArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
            ($quote + (Join-Path $PSScriptRoot 'dismiss_excel_dialogs.ps1') + $quote),
            '-PidFile', ($quote + $pidFile + $quote),
            '-StopFile', ($quote + $stopFile + $quote),
            '-LogFile', ($quote + $dialogLog + $quote))
        $watchOptions.ArgumentList = $watchArgs
        $watchdog = Start-Process @watchOptions
    }
    $finished = $false
    for ($second = 0; $second -lt 120; $second++) {
        if ($process.WaitForExit(1000)) {
            $finished = $true
            break
        }
        if (Test-Path -LiteralPath $dialogLog) {
            $process.Kill()
            if ($null -ne $newExcel) { Stop-Process -Id $newExcel.Id -Force }
            throw ("Excel dialog during import: " + (Get-Content -LiteralPath $dialogLog -Raw))
        }
    }
    if (-not $finished) { $process.Kill(); throw 'Importer timed out.' }
    $process.Refresh()
    if ($null -ne $watchdog) {
        Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
        [void]$watchdog.WaitForExit(5000)
        if (-not $watchdog.HasExited) { $watchdog.Kill() }
        $watchdog.Dispose()
        $watchdog = $null
    }
    if (Test-Path -LiteralPath $dialogLog) {
        throw ("Excel dialog during import: " + (Get-Content -LiteralPath $dialogLog -Raw))
    }
    if ($null -ne $process.ExitCode -and $process.ExitCode -ne 0) {
        $failure = (Get-Content -LiteralPath $stderr -Raw) +
            (Get-Content -LiteralPath $stdout -Raw)
        throw "Importer failed (exit $($process.ExitCode)): $failure"
    }
    if (-not (Test-Path -LiteralPath $outputPath)) {
        $failure = (Get-Content -LiteralPath $stderr -Raw) +
            (Get-Content -LiteralPath $stdout -Raw)
        throw "Migrated workbook was not saved: $failure"
    }

    $excel = New-Excel
    $book = $excel.Workbooks.Open($outputPath, 0, $true)
    $names = @($book.VBProject.VBComponents | ForEach-Object { $_.Name })
    foreach ($name in @('modArkImageResults', 'modArkImageMapping', 'modArkFileText',
                        'modArkJson', 'modArkResultTextScript')) {
        Assert (-not ($names -contains $name)) "Retired module remains: $name"
    }
    Assert ($names -contains 'BusinessMacro') 'Business module was removed.'
    $sheetNames = @($book.Worksheets | ForEach-Object { $_.Name })
    Assert (-not ($sheetNames -contains '结果识别')) 'Marked panel remains.'
    $business = $book.Worksheets.Item('Business')
    $review = $book.Worksheets.Item('识别核对_0923_100000')
    $userSheet = $book.Worksheets.Item('图片结果识别')
    Assert ($review.Range('A8').Value2 -eq 'NOx') 'Recognition result was lost.'
    Assert ($review.Range('T8').Value2 -eq 'written 2026-09-23') 'Audit trail was lost.'
    Assert ($review.Range('XFD1').Value2 -eq 'ER_ARK_IMAGE_REVIEW_V1') 'Review marker changed.'
    foreach ($retiredButton in @('ER_ARK_APPLY', 'ER_ARK_EXTRACT')) {
        if (Has-Shape $review $retiredButton) {
            $action = $review.Shapes.Item($retiredButton).OnAction
            throw "Retired review button remains: $retiredButton -> $action"
        }
    }
    Assert (Has-Shape $review 'ER_ARK_SOURCE_IMAGE') 'Review source image was removed.'
    Assert (-not (Has-Shape $business 'OldRenamedButton')) 'Renamed retired button remains.'
    Assert (Has-Shape $business 'ExternalButton') 'External workbook button was removed.'
    Assert (Has-Shape $business 'UnqualifiedButton') 'Unqualified user button was removed.'
    Assert ($userSheet.Range('A1').Value2 -eq 'user content') 'Unmarked page was removed.'
    Assert (Has-Shape $userSheet 'ER_ARK_SELECT') 'User button was removed.'
    $probe = [string]$excel.Run("'migrated.xlsm'!BusinessMacro.BusinessProbe")
    Assert ($probe -eq 'KEEP') 'Business macro did not run.'
    $again = [string]$excel.Run(
        "'migrated.xlsm'!modEmissionReportMenu.MigrateRetiredResultRecognition")
    Assert ($again -eq 'OK') "Second migration failed: $again"

    Add-Type @'
using System;
using System.Runtime.InteropServices;
public class ExcelWindowProcess {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr handle, out int processId);
}
'@
    $excelPid = 0
    [void][ExcelWindowProcess]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    if (Test-Path -LiteralPath $stopFile) { Remove-Item -LiteralPath $stopFile -Force }
    $compileArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        ($quote + (Join-Path $PSScriptRoot 'dismiss_excel_dialogs.ps1') + $quote),
        '-PidFile', ($quote + $pidFile + $quote),
        '-StopFile', ($quote + $stopFile + $quote),
        '-LogFile', ($quote + $dialogLog + $quote))
    $watchOptions.ArgumentList = $compileArgs
    $watchdog = Start-Process @watchOptions

    # One sheet that cannot be cleaned must be reported without stopping the other sheets.
    $blocked = $book.Worksheets.Add()
    $blocked.Name = 'BlockedPanel'
    $blocked.Range('XFD1').Value2 = 'ER_ARK_IMAGE_PANEL_V1'
    Add-Button $business 'LateRetiredButton' "'migrated.xlsm'!modArkImageResults.SetResultApiKey"
    $book.Protect([Type]::Missing, $true)
    $partial = [string]$excel.Run(
        "'migrated.xlsm'!modEmissionReportMenu.MigrateRetiredResultRecognition")
    $book.Unprotect()
    Assert ($partial -like 'ERROR:*BlockedPanel*') "Blocked panel was not reported: $partial"
    Assert (-not (Has-Shape $business 'LateRetiredButton')) 'Cleanup stopped at the blocked sheet.'
    $retry = [string]$excel.Run(
        "'migrated.xlsm'!modEmissionReportMenu.MigrateRetiredResultRecognition")
    Assert ($retry -eq 'OK') "Retry after unprotect failed: $retry"
    $sheetNames = @($book.Worksheets | ForEach-Object { $_.Name })
    Assert (-not ($sheetNames -contains 'BlockedPanel')) 'Blocked panel remains after retry.'

    $book.VBProject.VBComponents.Item('modEmissionReportMenu').Activate()
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    Assert ($null -ne $compile -and $compile.Enabled) 'VBE compile command is unavailable.'
    $compile.Execute()
    for ($attempt = 0; $attempt -lt 50 -and $compile.Enabled; $attempt++) {
        Start-Sleep -Milliseconds 200
    }
    Assert (-not (Test-Path -LiteralPath $dialogLog)) 'VBE compile raised a dialog.'
    Assert (-not $compile.Enabled) 'VBE compile did not complete.'
    Write-Output ('PASS: importer migration, preserved audit, source image and business ' +
        'content, partial-failure reporting, VBE compile.')
} finally {
    if ($null -ne $watchdog) {
        Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
        [void]$watchdog.WaitForExit(5000)
        if (-not $watchdog.HasExited) { $watchdog.Kill() }
        $watchdog.Dispose()
    }
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) } catch {}
    }
    $resolvedTemp = [IO.Path]::GetFullPath($tempDir)
    $tempRoot = [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') + '\'
    if ($resolvedTemp.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase)) {
        Remove-Item -LiteralPath $resolvedTemp -Recurse -Force
    }
}
