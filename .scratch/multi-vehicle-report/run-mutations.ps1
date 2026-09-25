# Point-mutation verification for issues 02-05 (incl. review fixes).
# For each mutation: break one new decision point in the source, run
# RunMultiVehicleReportSelfTests in a child process, restore. Every mutation
# must make the self-test FAIL at the scenario marker it belongs to.
# A per-iteration timeout bounds the damage of an occasional Excel COM hang.
# ASCII only: Windows PowerShell 5.1 reads BOM-less UTF-8 as GBK.
param(
    [string]$Only = '',
    [int]$TimeoutSeconds = 150
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$core = Join-Path $root 'modEmissionReportCore.bas'
$runner = Join-Path $PSScriptRoot 'run-one.ps1'
$pidFile = Join-Path $PSScriptRoot 'excel-pid.txt'
$original = [IO.File]::ReadAllText($core)
$utf8 = New-Object Text.UTF8Encoding($false)
function L([string[]]$lines) { $lines -join "`r`n" }
$slotTemplateSignature = 'Private Function IsMultiVehicleSlotTemplate(' +
    'ByVal reportName As String) As Boolean'

# Excel instances that already existed before this run must never be killed.
$protected = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })

$mutations = @(
    @{ name = 'M1 label must sit right of field name'
       old  = '    For columnIndex = lastColumn + 1 To lastColumn + SLOT_LABEL_SEARCH_COLUMNS'
       new  = '    For columnIndex = 1 To lastColumn + SLOT_LABEL_SEARCH_COLUMNS'
       want = 'two-car-mileage' },
    @{ name = 'M2 zero counts as unfilled'
       old  = '        If CDbl(valueCell.Value2) = 0 Then Exit Function'
       new  = '        If False Then Exit Function'
       want = 'empty-values' },
    @{ name = 'M3 multi-vehicle location uses slot label'
       old  = (L @('        vehicleInfo.SendLocation = vehicleInfo.SlotLabel',
                   '        vehicleInfo.ProductionLocation = vehicleInfo.SlotLabel',
                   '        vehicleInfo.VinLocation = vehicleInfo.SlotLabel',
                   '        vehicleInfo.MileageLocation = vehicleInfo.SlotLabel',
                   '        vehicleInfo.TestLocation = vehicleInfo.SlotLabel'))
       new  = (L @('        vehicleInfo.SendLocation = vehicleInfo.SendAddress',
                   '        vehicleInfo.ProductionLocation = vehicleInfo.ProductionAddress',
                   '        vehicleInfo.VinLocation = vehicleInfo.VinAddress',
                   '        vehicleInfo.MileageLocation = vehicleInfo.MileageAddress',
                   '        vehicleInfo.TestLocation = vehicleInfo.TestAddress'))
       want = 'single-car' },
    @{ name = 'M4 filled slots vs configured sample count'
       old  = '    sampleCount = ReadConfiguredSampleCount(ws)'
       new  = '    sampleCount = 0'
       want = 'slot-count-mismatch' },
    @{ name = 'M5 slot sequence gap'
       old  = '        If CLng(filledNumbers(index)) <> index Then'
       new  = '        If False Then'
       want = 'sequence-gap' },
    @{ name = 'M6 duplicate VIN in one report'
       old  = '            If seenVins.Exists(vinKey) Then'
       new  = '            If False Then'
       want = 'vin-duplicate' },
    @{ name = 'M7 multi-vehicle template list'
       old  = (L @($slotTemplateSignature,
                   '',
                   '    Select Case reportName'))
       new  = (L @($slotTemplateSignature,
                   '',
                   '    IsMultiVehicleSlotTemplate = True',
                   '    Exit Function',
                   '    Select Case reportName'))
       want = 'out-of-list' },
    @{ name = 'M8 field-label merge area eligibility'
       old  = ('    If Not IsRangeEligibleForReportOutput(' +
               'anchorCell.Parent, anchorCell) Then Exit Function')
       new  = '    If False Then Exit Function'
       want = 'scope-exclusion' },
    @{ name = 'M9 one filled labeled slot uses slot values'
       old  = '    isSlotLayout = True'
       new  = (L @('    If filledNumbers.Count = 1 Then',
                   '        vehicles.Add BuildReportVehicleInfo(ws, reportName, reportNumber)',
                   '        Exit Function',
                   '    End If',
                   '    isSlotLayout = True'))
       want = 'single-car' },
    @{ name = 'M10 labels stay within anchor height'
       old  = '    For rowIndex = anchorCell.Row To lastRow'
       new  = '    For rowIndex = anchorCell.Row To anchorCell.Row + SLOT_MAX_NUMBER - 1'
       want = 'anchor-height' },
    @{ name = 'M11 exact day order for labeled vehicles'
       old  = '    If vehicleInfo.SlotQualified And _'
       new  = '    If False And _'
       want = 'same-month-date-order' },
    @{ name = 'M12 one segment belongs to every vehicle'
       old  = '            If segments.Count = 1 Then'
       new  = '            If False Then'
       want = 'two-cars' },
    @{ name = 'M13 second segment belongs to second vehicle'
       old  = '                segmentText = CStr(segments(segmentIndex))'
       new  = '                segmentText = CStr(segments(1))'
       want = 'per-vehicle-date-segments' },
    @{ name = 'M14 mismatched segment count blocks'
       old  = (L @('    If Not segmentCountMatches Then',
                   '        slotIssues.Add CreateSlotIntegrityIssue( _'))
       new  = (L @('    If False Then',
                   '        slotIssues.Add CreateSlotIntegrityIssue( _'))
       want = 'date-segment-count' },
    @{ name = 'M15 omitted end year is parsed'
       old  = '        If Not TryParseSlotYearlessDate(partialEnd, True, _'
       new  = '        If True Or TryParseSlotYearlessDate(partialEnd, True, _'
       want = 'shared-partial-year' },
    @{ name = 'M16 reversed abbreviated range blocks'
       old  = '                If vehicleInfo.TestStart > vehicleInfo.TestEnd Then'
       new  = '                If False Then'
       want = 'partial-year-reversed' },
    @{ name = 'M17 ideographic comma separates dates'
       old  = '    normalizedText = Replace(normalizedText, U("3001"), vbLf)'
       new  = '    normalizedText = normalizedText'
       want = 'per-vehicle-date-segments' },
    @{ name = 'M18 fullwidth comma separates dates'
       old  = '    normalizedText = Replace(normalizedText, U("FF0C"), vbLf)'
       new  = '    normalizedText = normalizedText'
       want = 'per-vehicle-date-segments' },
    @{ name = 'M19 fullwidth semicolon separates dates'
       old  = '    normalizedText = Replace(normalizedText, U("FF1B"), vbLf)'
       new  = '    normalizedText = normalizedText'
       want = 'per-vehicle-date-segments' },
    @{ name = 'M20 newline separates dates'
       old  = '    normalizedText = Replace(normalizedText, vbCr, vbLf)'
       new  = '    normalizedText = Replace(normalizedText, vbLf, vbNullString)'
       want = 'per-vehicle-date-segments' },
    @{ name = 'M21 third segment belongs to third vehicle'
       old  = '                segmentText = CStr(segments(segmentIndex))'
       new  = '                segmentText = CStr(segments(IIf(segmentIndex = 3, 2, segmentIndex)))'
       want = 'three-date-segments' },
    @{ name = 'M22 tilde joins a date range'
       old  = '    For Each separator In Array(U("81F3"), U("5230"), "~", U("FF5E"), _'
       new  = '    For Each separator In Array(U("81F3"), U("5230"), U("FF5E"), _'
       want = 'range-separator-variants' },
    @{ name = 'M23 dao joins a date range'
       old  = '    For Each separator In Array(U("81F3"), U("5230"), "~", U("FF5E"), _'
       new  = '    For Each separator In Array(U("81F3"), "~", U("FF5E"), _'
       want = 'range-separator-variants' },
    @{ name = 'M24 end date may omit the month'
       old  = ('        endPattern.Pattern = "^[ ]*(?:([0-9]{1,2})[ ]*" & ' +
               'U("6708") & ")?" & _')
       new  = ('        endPattern.Pattern = "^[ ]*(?:([0-9]{1,2})[ ]*" & ' +
               'U("6708") & ")" & _')
       want = 'day-only-end' },
    @{ name = 'M25 yearless segment reuses previous year'
       old  = '                referenceYear = Year(testStart)'
       new  = '                referenceYear = 0'
       want = 'yearless-segment' },
    @{ name = 'M26 dash needs a following digit'
       old  = '                Like "[0-9]*" Then position = 0'
       new  = '                Like "*" Then position = 0'
       want = 'dash-in-location' },
    @{ name = 'M27 no date segment keeps cell value reading'
       old  = '    If segments.Count = 0 Then Exit Sub'
       new  = '    If False Then Exit Sub'
       want = 'date-value-fallback' },
    @{ name = 'M28 cross summary ignores slot label'
       old  = '    If CStr(reportItem("SlotLabel")) <> vbNullString Then'
       new  = '    If False Then'
       want = 'cross-production' },
    @{ name = 'M29 pair summary drops slot label'
       old  = '        CrossRecordDisplayName(firstItem) & "[" & _'
       new  = '        CStr(firstItem("ReportName")) & "[" & _'
       want = 'cross-mileage' },
    @{ name = 'M30 send summary drops slot label'
       old  = '            sendSummary = sendSummary & CrossRecordDisplayName(reportItem) & "=" & _'
       new  = '            sendSummary = sendSummary & CStr(reportItem("ReportName")) & "=" & _'
       want = 'cross-send-gap' },
    @{ name = 'M31 multi-vehicle must skip the record VIN comparison'
       old  = '            If isSlotLayout Then'
       new  = '            If False Then'
       want = 'record-vin-notice' },
    @{ name = 'M32 record VIN notice stays non-blocking'
       old  = 'reportSheetName, RecordVinManualNoticeField(), 1, _'
       new  = 'reportSheetName, RecordVinManualNoticeField(), 0, _'
       want = 'record-vin-notice' },
    @{ name = 'M33 record VIN notice names the manual check'
       old  = '    RecordVinManualNoticeText = _' + "`r`n" +
              '        U("591A,8F66,62A5,544A,FF0C,8BB0,5F55,5355,0020,0056,0049,004E,0020,7531,4EBA,5DE5,6838,5BF9")'
       new  = '    RecordVinManualNoticeText = _' + "`r`n" +
              '        U("591A,8F66,62A5,544A,FF0C,8BB0,5F55,5355,0020,0056,0049,004E,0020,7531,4EBA,5DE5,586B,5199")'
       want = 'record-vin-notice' },
    @{ name = 'M34 single-vehicle keeps the record VIN comparison'
       old  = '            If isSlotLayout Then'
       new  = '            If True Then'
       want = 'record-vin-single-car' },
    @{ name = 'M35 record VIN notice carries its check type'
       old  = '    RecordVinManualCheckType = U("8BB0,5F55,4E0E,62A5,544A,4E00,81F4,6027")'
       new  = '    RecordVinManualCheckType = vbNullString'
       want = 'record-vin-notice' }
)

$selected = $mutations
if ($Only -ne '') {
    $keys = $Only -split ','
    $selected = $mutations | Where-Object { $k = $_.name.Split(' ')[0]; $keys -contains $k }
}

$reportPath = Join-Path $PSScriptRoot 'mutation-report.json'
$report = [Collections.Generic.List[object]]::new()
if (Test-Path $reportPath) {
    foreach ($row in (Get-Content $reportPath -Raw | ConvertFrom-Json)) {
        if (-not ($report | Where-Object { $_.name -eq $row.name })) { $report.Add($row) }
    }
}
function Set-Row([string]$name, [string]$verdict, [string]$detail) {
    $existing = $report | Where-Object { $_.name -eq $name }
    if ($existing) { $existing.verdict = $verdict; $existing.detail = $detail }
    else { $report.Add([pscustomobject]@{ name = $name; verdict = $verdict; detail = $detail }) }
}

try {
    foreach ($m in $selected) {
        if (-not $original.Contains($m.old)) {
            Set-Row $m.name 'ANCHOR-MISSING' ''
            Write-Host ("{0,-42} ANCHOR MISSING" -f $m.name)
            continue
        }
        [IO.File]::WriteAllText($core, $original.Replace($m.old, $m.new), $utf8)
        Remove-Item $pidFile -ErrorAction SilentlyContinue

        $proc = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
            '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $runner)
        $exited = $proc.WaitForExit($TimeoutSeconds * 1000)
        $timedOut = -not $exited
        if ($timedOut) {
            Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            # Kill only the Excel this iteration started.
            if (Test-Path $pidFile) {
                $orphan = 0
                [void][int]::TryParse((Get-Content $pidFile -Raw).Trim(), [ref]$orphan)
                if ($orphan -gt 0 -and ($protected -notcontains $orphan)) {
                    Stop-Process -Id $orphan -Force -ErrorAction SilentlyContinue
                }
            }
        }
        # Release the watchdog of this iteration.
        $stopPath = Join-Path $PSScriptRoot 'watchdog-stop.txt'
        Set-Content -LiteralPath $stopPath -Value 'stop' -Encoding ascii

        $line = ''
        if (Test-Path (Join-Path $PSScriptRoot 'run-one-results.json')) {
            $resultPath = Join-Path $PSScriptRoot 'run-one-results.json'
            $json = Get-Content $resultPath -Raw | ConvertFrom-Json
            $line = "$($json.result)".Trim()
        }
        $verdict = 'UNEXPECTED-PASS'
        if ($timedOut) { $verdict = 'TIMED-OUT' }
        elseif ($line -match 'FAIL') {
            if ($line -match [regex]::Escape('@' + $m.want)) { $verdict = 'CAUGHT' }
            else { $verdict = 'CAUGHT-ELSEWHERE' }
        }
        Set-Row $m.name $verdict $line
        Write-Host ("{0,-42} {1}" -f $m.name, $verdict)
        Write-Host ("    {0}" -f $line)
    }
} finally {
    [IO.File]::WriteAllText($core, $original, $utf8)
    Write-Output '--- restored original source ---'
    $report | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 $reportPath
}

$selectedNames = @($selected | ForEach-Object { $_.name })
$bad = $report | Where-Object {
    $selectedNames -contains $_.name -and
    $_.verdict -ne 'CAUGHT' -and $_.verdict -ne 'CAUGHT-ELSEWHERE'
}
if ($bad) { Write-Host "`nNOT CAUGHT: $($bad.Count)"; exit 1 }
Write-Host "`nALL SELECTED MUTATIONS CAUGHT"
