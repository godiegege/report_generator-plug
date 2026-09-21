param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Output
)

$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $Output) { throw '输出文件已存在，请使用其他路径。' }
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
$wrapper = @'

Public Function VerifyHiddenReportCase() As String
    Dim log As String, issueCount As Long, row As Long, e7Rows As Long
    Dim resultWs As Worksheet, reportName As String
    RunReportProofreading ThisWorkbook, log, issueCount
    Set resultWs = ThisWorkbook.Worksheets(PROOF_SHEET)
    For row = 5 To resultWs.Cells(resultWs.Rows.Count, "G").End(xlUp).row
        reportName = CStr(resultWs.Cells(row, "B").Value2)
        If reportName = "E7" Or reportName = "E7(19753-2024)" Then
            e7Rows = e7Rows + 1
        End If
    Next row
    VerifyHiddenReportCase = CStr(e7Rows) & ";issues=" & CStr(issueCount)
End Function
'@

try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($Source, 0, $true)
    $excel.Calculation = -4135
    $excel.CalculateBeforeSave = $false
    $module = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $originalBody = $module.Lines(1, $module.CountOfLines)
    $updatedBody = [IO.File]::ReadAllText((Join-Path $root 'modEmissionReportCore.bas'))
    $updatedBody = [regex]::Replace($updatedBody, '(?m)^Attribute[^\r\n]*\r?\n', '')

    foreach ($stage in @('before', 'after')) {
        $body = $originalBody
        if ($stage -eq 'after') { $body = $updatedBody }
        $module.DeleteLines(1, $module.CountOfLines)
        $module.AddFromString($body + $wrapper)
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $result = $excel.Run("'$($book.Name)'!modEmissionReportCore.VerifyHiddenReportCase")
        $results.Add([pscustomobject]@{
            stage = $stage
            result = $result
            elapsedMs = $watch.ElapsedMilliseconds
        })
        Write-Output "$stage $result elapsedMs=$($watch.ElapsedMilliseconds)"
        if ($stage -eq 'before' -and $result -notmatch '^1;') {
            throw '未复现原工作簿的 E7 错误行。'
        }
        if ($stage -eq 'after' -and $result -notmatch '^0;') {
            throw '修复后 E7 仍参与校对。'
        }
    }

    # 交付前移除临时验证入口，仅保存正式核心模块与重新生成的校对结果。
    $module.DeleteLines(1, $module.CountOfLines)
    $module.AddFromString($updatedBody)
    if ($book.Worksheets.Item('E7(19753-2024)').Visible -eq -1) {
        throw 'E7 隐藏状态被改变。'
    }
    if ($book.Worksheets.Item('耐久').Visible -eq -1) { throw '耐久隐藏状态被改变。' }
    $book.SaveAs($Output, 52)
    Write-Output "saved=$Output"
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json | Set-Content -LiteralPath (
        Join-Path $PSScriptRoot 'workbook-results.json') -Encoding utf8
}
