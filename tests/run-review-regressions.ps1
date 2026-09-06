param([switch]$Baseline)
$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$fixtureRoot = Join-Path ([IO.Path]::GetTempPath()) ('report-review-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $fixtureRoot)
$excel = $null
$book = $null
$failures = @()
try {
    Add-Type -AssemblyName System.Drawing
    $bitmap = New-Object System.Drawing.Bitmap(16, 16)
    try { $bitmap.Save((Join-Path $fixtureRoot 'photo.png'), [System.Drawing.Imaging.ImageFormat]::Png) }
    finally { $bitmap.Dispose() }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    [void]$book.VBProject.VBComponents.Import((Join-Path $repoRoot 'clsReportProofreadChangeTracker.cls'))
    foreach ($file in Get-ChildItem -LiteralPath $repoRoot -Filter '*.bas') {
        $component = $book.VBProject.VBComponents.Add(1)
        $component.Name = $file.BaseName
        $source = [IO.File]::ReadAllText($file.FullName)
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        if ($file.BaseName -eq 'modEmissionReportCore') {
            # Inject failure at the second rename to exercise real rollback.
            $source = $source.Replace('newPhotos(2).Name = PHOTO_PREFIX & "RIGHT"',
                'If ws.Name = "FailCommitFixture" Then Err.Raise vbObjectError + 3990, , "Injected photo rename failure."' + "`r`n        " +
                'newPhotos(2).Name = PHOTO_PREFIX & "RIGHT"')
            if (-not $Baseline) {
                # Exercise the actual coordinator with controlled UI/archive
                # adapters. Archive VBA-project conversion is a separate test.
                $start = $source.IndexOf('Public Sub ExecuteCustomLinksReportPackageCore(')
                $end = $source.IndexOf('End Sub', $start) + 'End Sub'.Length
                $custom = $source.Substring($start, $end - $start)
                $custom = $custom.Replace('MsgBox', 'ReviewMessage').Replace('InputBox(', 'ReviewInputBox(')
                $custom = $custom.Replace('Application.StatusBar = ', 'ReviewTrace ')
                $custom = $custom.Replace('CreateArchiveWithoutLinks wbReport, archivePath', 'ReviewArchiveFixture wbReport, archivePath')
                $custom = $custom.Replace('pdfCount = ExportReportsByReportNumber(wbReport, outputFolder, pdfExportLog)',
                    'If ThisWorkbook.Worksheets("ReviewControl").Range("B2").Value2 = "FAIL" Then Err.Raise vbObjectError + 3991, , "Injected PDF failure."' + "`r`n    " +
                    'pdfCount = ExportReportsByReportNumber(wbReport, outputFolder, pdfExportLog)')
                $source = $source.Substring(0, $start) + $custom + $source.Substring($end)
                $start = $source.IndexOf('Private Function PickFolder(')
                $end = $source.IndexOf('End Function', $start) + 'End Function'.Length
                $source = $source.Substring(0, $start) +
                    'Private Function PickFolder(ByVal dialogTitle As String) As String' + "`r`n" +
                    'PickFolder = ThisWorkbook.Worksheets("ReviewControl").Range("B1").Value2' + "`r`nEnd Function" + $source.Substring($end)
            }
        }
        $component.CodeModule.AddFromString($source)
    }
    $probe = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'review-probes.vba'))
    if ($Baseline) { $probe = $probe.Split("' PERSISTENCE PROBES")[0] }
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString($probe)
    $result = $excel.Run("'$($book.Name)'!RunReportPackageSeamSelfTests")
    Write-Output "Existing self-tests: $result"
    if ($result -ne 'PASS') { $failures += $result }
    $tests = @('ReviewPhotoRegression', 'ReviewLinkRegression', 'ReviewCacheRegression')
    if (-not $Baseline) { $tests += @('ReviewPackagePersistenceRegression', 'ReviewCustomPackageRegression') }
    foreach ($test in $tests) {
        try {
            if ($test -eq 'ReviewCustomPackageRegression') {
                $customTemplatePath = Join-Path $fixtureRoot 'custom-template.xlsm'
                $book.SaveAs($customTemplatePath, 52)
                $book.Close($false)
                $book = $excel.Workbooks.Open($customTemplatePath)
            }
            $result = $excel.Run("'$($book.Name)'!modEmissionReportCore.$test", $fixtureRoot)
            Write-Output "${test}: $result"
            if ($result -ne 'PASS') { $failures += "${test}: $result" }
        } catch {
            $failures += "${test}: $($_.Exception.Message)"; Write-Output $failures[-1]
            if (Test-Path (Join-Path $fixtureRoot 'trace.txt')) { Get-Content (Join-Path $fixtureRoot 'trace.txt') }
        }
    }
} finally {
    if ($null -ne $excel) {
        for ($index = $excel.Workbooks.Count; $index -ge 1; $index--) { $excel.Workbooks.Item($index).Close($false) }
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    # The only deleted directory is the unique fixture directory created above.
    $resolvedFixture = [IO.Path]::GetFullPath($fixtureRoot)
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\') + '\'
    if (-not $resolvedFixture.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe fixture cleanup path.' }
    Remove-Item -LiteralPath $resolvedFixture -Recurse -Force
}
if ($failures.Count) { throw ($failures -join [Environment]::NewLine) }
