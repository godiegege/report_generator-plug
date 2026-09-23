param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Output
)
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $Output) { throw '输出文件已存在。' }
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
$updatedBodies = @{}
$wrapper = @'

Public Function VerifyScanBoundaryWorkbook() As String
    Dim log As String, issueCount As Long, row As Long, windowCount As Long
    Dim timeoutCount As Long, e7Count As Long, expiryCount As Long
    Dim resultWs As Worksheet, reportName As String, checkType As String
    RunReportProofreading ThisWorkbook, log, issueCount
    Set resultWs = ThisWorkbook.Worksheets(PROOF_SHEET)
    For row = 5 To resultWs.Cells(resultWs.Rows.Count, "G").End(xlUp).row
        reportName = CStr(resultWs.Cells(row, "B").Value2)
        checkType = CStr(resultWs.Cells(row, "D").Value2)
        If reportName = "E7" Or reportName = "E7(19753-2024)" Then e7Count = e7Count + 1
        If checkType = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then windowCount = windowCount + 1
        If checkType = "CALIBRATION_SCAN_TIMEOUT" Then timeoutCount = timeoutCount + 1
        If CStr(resultWs.Cells(row, "E").Value2) = "记录单!R320" And _
           CStr(resultWs.Cells(row, "G").Value2) = "错误" Then expiryCount = expiryCount + 1
    Next row
    VerifyScanBoundaryWorkbook = "window=" & CStr(windowCount) & _
        ";timeouts=" & CStr(timeoutCount) & ";e7=" & CStr(e7Count) & _
        ";expiry=" & CStr(expiryCount) & ";issues=" & CStr(issueCount)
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
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $originalCore = $core.Lines(1, $core.CountOfLines)
    foreach ($name in @('modEmissionReportCore', 'modDeviceExpiryRefresh')) {
        $body = [IO.File]::ReadAllText((Join-Path $root ($name + '.bas')))
        $updatedBodies[$name] = [regex]::Replace($body, '(?m)^Attribute[^\r\n]*\r?\n', '')
    }
    $beforeExpiry = 0
    foreach ($stage in @('before', 'after')) {
        if ($stage -eq 'before') {
            $core.DeleteLines(1, $core.CountOfLines)
            $core.AddFromString($originalCore + $wrapper)
        } else {
            foreach ($name in $updatedBodies.Keys) {
                $module = $book.VBProject.VBComponents.Item($name).CodeModule
                $module.DeleteLines(1, $module.CountOfLines)
                $body = $updatedBodies[$name]
                if ($name -eq 'modEmissionReportCore') { $body += $wrapper }
                $module.AddFromString($body)
            }
        }
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $result = $excel.Run("'$($book.Name)'!modEmissionReportCore.VerifyScanBoundaryWorkbook")
        Write-Output "$stage $result elapsedMs=$($watch.ElapsedMilliseconds)"
        $results.Add([pscustomobject]@{
            stage = $stage; result = $result; elapsedMs = $watch.ElapsedMilliseconds
        })
        if ($result -notmatch '^window=(\d+);timeouts=0;e7=0;expiry=(\d+);issues=\d+$') {
            throw '校对产生了扫描超时或隐藏报告回归。'
        }
        if ($stage -eq 'before') {
            if ([int]$Matches[1] -eq 0) { throw '未复现扫描窗口警告。' }
            $beforeExpiry = [int]$Matches[2]
            if ($beforeExpiry -eq 0) { throw '未发现预期的真实过期设备错误。' }
        } elseif ([int]$Matches[1] -ne 0 -or [int]$Matches[2] -ne $beforeExpiry) {
            throw '窗口警告未消失，或真实过期设备错误改变。'
        }
    }
    $core.DeleteLines(1, $core.CountOfLines)
    $core.AddFromString($updatedBodies['modEmissionReportCore'])
    $book.SaveAs($Output, 52)
    Write-Output "saved=$Output"
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json | Set-Content -LiteralPath (
        Join-Path $PSScriptRoot 'workbook-results.json') -Encoding utf8
}
