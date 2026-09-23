# 结果识别验证：在隔离 Excel 实例中导入全部根模块与 tests/modArkImageTests.bas，
# 1) 运行 RunArkImageUnitTests（请求编码、解析、文件分派、Excel/Word/PDF 文字提取、核对页、旧面板升级）；
# 2) 确认写入探针：试验日期行写成真实日期，未来日期被拒绝，数值行仍按文本写入；
# 3) 可选 -SampleDir：逐个提取该目录（含子目录）下的样例文件并打印摘要，只读不改。
# 不调用方舟在线接口。可选 -PdfPath 指定含文字层的 PDF，缺省用仓库根目录 NONAME.pdf（存在时）。
# DOCX 夹具用 .NET 直接生成；DOC 夹具在本机有 Word 时由 PowerShell 调 Word 生成（不经 Excel）。
param([string]$PdfPath = '', [string]$SampleDir = '')
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if ($PdfPath -eq '') {
    $candidate = Join-Path $root 'NONAME.pdf'
    if (Test-Path -LiteralPath $candidate) { $PdfPath = $candidate }
}
$tempDir = Join-Path $env:TEMP ("result-recognition-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempDir | Out-Null
$pidFile = Join-Path $tempDir 'excel-pid.txt'
$stopFile = Join-Path $tempDir 'watchdog-stop.txt'
$dialogLog = Join-Path $tempDir 'dialogs.log'
$pngPath = Join-Path $tempDir 'pixel.png'
[IO.File]::WriteAllBytes($pngPath, [Convert]::FromBase64String(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9YwC6i8AAAAASUVORK5CYII='))

# DOCX 夹具：页眉给试验日期，正文表格给一行加油结果。
$docxPath = Join-Path $tempDir 'fixture.docx'
Add-Type -AssemblyName System.IO.Compression
$w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
function Cell([string]$text) { "<w:tc><w:p><w:r><w:t>$text</w:t></w:r></w:p></w:tc>" }
$parts = [ordered]@{
    '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    'word/document.xml' = "<w:document $w><w:body><w:p><w:r><w:t>加油过程排放试验结果</w:t></w:r></w:p><w:tbl>" +
        "<w:tr>$(Cell '指标')$(Cell '结果')$(Cell '单位')</w:tr>" +
        "<w:tr>$(Cell '单位加油量排放')$(Cell '0.021')$(Cell 'g/L')</w:tr></w:tbl></w:body></w:document>"
    'word/header1.xml' = "<w:hdr $w><w:p><w:r><w:t>试验日期：2026年9月20日</w:t></w:r></w:p></w:hdr>"
}
$zipStream = [IO.File]::Create($docxPath)
$zip = New-Object IO.Compression.ZipArchive($zipStream, [IO.Compression.ZipArchiveMode]::Create)
foreach ($name in $parts.Keys) {
    $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
    $writer.Write($parts[$name])
    $writer.Dispose()
}
$zip.Dispose()
$zipStream.Dispose()

# DOC 夹具（旧格式）：有 Word 时生成，否则跳过该项。
$docPath = ''
try {
    $word = New-Object -ComObject Word.Application
    try {
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Add()
        $doc.Sections.Item(1).Headers.Item(1).Range.Text = '试验日期：2026年9月20日'
        $doc.Content.Text = "加油过程排放试验结果`r"
        $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, 1, 3)
        $table.Cell(1, 1).Range.Text = '单位加油量排放'
        $table.Cell(1, 2).Range.Text = '0.021'
        $table.Cell(1, 3).Range.Text = 'g/L'
        [string]$candidate = Join-Path $tempDir 'fixture.doc'
        $doc.SaveAs2([ref]$candidate, [ref]0)
        $doc.Close([ref]0)
        $docPath = $candidate
    } finally {
        $word.Quit([ref]0)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
} catch {
    Write-Output "doc fixture: SKIPPED ($($_.Exception.Message))"
}
$excel = New-Object -ComObject Excel.Application
$book = $null
$watchdog = $null

Add-Type @'
using System;
using System.Runtime.InteropServices;
public class ResultProbeWindowProcess {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr handle, out int processId);
}
'@

try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $excelPid = 0
    [void][ResultProbeWindowProcess]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    $watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $PSScriptRoot 'dismiss_excel_dialogs.ps1'),
        '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dialogLog)

    $book = $excel.Workbooks.Add()
    $files = @(Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }) + @(Get-Item -LiteralPath (Join-Path $PSScriptRoot 'modArkImageTests.bas'))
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

    $unit = [string]$excel.Run("'$($book.Name)'!modArkImageTests.RunArkImageUnitTests",
        $pngPath, $PdfPath, $docxPath, $docPath)
    Write-Output "unit tests: $unit"
    if ($unit -ne 'PASS') { throw $unit }
    if ($PdfPath -eq '') { Write-Output 'pdf extraction: SKIPPED (no PDF)' }
    if ($docPath -eq '') { Write-Output 'doc extraction: SKIPPED (no Word)' }

    if ($SampleDir -ne '') {
        foreach ($sample in (Get-ChildItem -LiteralPath $SampleDir -File -Recurse | Where-Object {
            $_.Name -notlike '~$*' -and $_.Extension -in '.pdf', '.xlsx', '.xlsm', '.xls', '.csv', '.docx', '.doc'
        })) {
            $probe = [string]$excel.Run("'$($book.Name)'!modArkImageTests.ProbeFileText", $sample.FullName)
            Write-Output ("sample {0}: {1}" -f $sample.Name, $probe)
        }
    }

    # 确认写入探针：记录单类目标页（未登记报告页），报告编号人工填写。
    $target = $book.Worksheets.Add()
    $target.Name = 'RDE'
    $target.Range('B3').NumberFormat = 'yyyy"年"m"月"d"日"'
    $review = $book.Worksheets.Add()
    $review.Name = 'review'
    $review.Range('XFD1').Value2 = 'ER_ARK_IMAGE_REVIEW_V1'
    $rows = @(
        @('RDE', '试验日期', '试验', '2026-09-22', '', 'B2'),
        @('RDE', '试验结束日期', '试验', '2026-09-21', '', 'B3'),
        @('RDE', '试验日期', '试验', (Get-Date).AddDays(1).ToString('yyyy-MM-dd'), '', 'B4'),
        @('RDE', 'NOx', '总行程', '8.333', 'mg/km', 'B5'))
    $r = 8
    foreach ($item in $rows) {
        $review.Range("A${r}:U${r}").NumberFormat = '@'
        $review.Cells.Item($r, 1).Value2 = $item[0]
        $review.Cells.Item($r, 2).Value2 = $item[1]
        $review.Cells.Item($r, 3).Value2 = $item[2]
        $review.Cells.Item($r, 4).Value2 = $item[3]
        $review.Cells.Item($r, 5).Value2 = $item[4]
        $review.Cells.Item($r, 7).Value2 = '待核对'
        $review.Cells.Item($r, 9).Value2 = 'RDE'
        $review.Cells.Item($r, 10).Value2 = $item[5]
        $review.Cells.Item($r, 12).Value2 = 'TEST-0001'
        $review.Cells.Item($r, 13).Value2 = '是'
        $review.Cells.Item($r, 14).Value2 = '按原始文件回填'
        $r++
    }
    $review.Activate()
    $excel.Run("'$($book.Name)'!modArkImageMapping.ApplyReviewedImageResults")

    $expected = [DateTime]::new(2026, 9, 22).ToOADate()
    if ([double]$target.Range('B2').Value2 -ne $expected) {
        throw "date not written as real date: $($target.Range('B2').Value2)"
    }
    if ([string]$target.Range('B2').NumberFormat -ne 'yyyy-mm-dd') {
        throw "date format: $($target.Range('B2').NumberFormat)"
    }
    if ([double]$target.Range('B3').Value2 -ne [DateTime]::new(2026, 9, 21).ToOADate()) {
        throw 'date into date-formatted cell'
    }
    if ([string]$target.Range('B3').NumberFormat -notmatch '年') {
        throw 'existing date format not preserved'
    }
    if ($null -ne $target.Range('B4').Value2) { throw 'future date written' }
    if ([string]$review.Range('O10').Value2 -notmatch '^拒绝：识别值不是有效试验日期') {
        throw "future date reason: $($review.Range('O10').Value2)"
    }
    if ([string]$target.Range('B5').Value2 -ne '8.333' -or
        [string]$target.Range('B5').NumberFormat -ne '@') {
        throw 'numeric row not written as text'
    }
    if ([string]$review.Range('P8').Value2 -ne 'RDE/试验日期/试验 -> RDE!B2') {
        throw "audit field: $($review.Range('P8').Value2)"
    }
    Write-Output 'date write-back probe: PASS'
    Write-Output 'PASS'
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    if ($null -ne $watchdog) {
        Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
        [void]$watchdog.WaitForExit(5000)
        if (-not $watchdog.HasExited) { $watchdog.Kill() }
        $watchdog.Dispose()
    }
    $resolvedTemp = [IO.Path]::GetFullPath($tempDir)
    $tempRoot = [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') + '\'
    if ($resolvedTemp.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase)) {
        Remove-Item -LiteralPath $resolvedTemp -Recurse -Force
    }
}
