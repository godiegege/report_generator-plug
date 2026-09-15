# 隔离 Excel 自测，不导入本地凭据，不打开业务工作簿。
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $repoRoot -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
        $componentType = 1
        if ($file.Extension -eq '.cls') {
            $componentType = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($componentType)
        $component.Name = $file.BaseName
        $component.CodeModule.AddFromString($source)
    }
    $module = $book.VBProject.VBComponents.Item('modDeviceExpiryRefresh').CodeModule
    $module.AddFromString(@'
Public Function RunFuzzyMatchRecordProbe() As String
    Dim result As Object, summary As String
    Set result = CreateObject("Scripting.Dictionary")
    result("MatchedFactoryNumber") = "S210198728100001/VMJ9GFUB"
    result("ManagementNumber") = "BZ24040040"
    summary = BuildMatchedRecordText(result)
    If InStr(summary, "S210198728100001/VMJ9GFUB") = 0 Then
        RunFuzzyMatchRecordProbe = "FAIL: matched factory number missing"
    ElseIf InStr(summary, "BZ24040040") = 0 Then
        RunFuzzyMatchRecordProbe = "FAIL: management number missing"
    Else
        RunFuzzyMatchRecordProbe = "PASS"
    End If
End Function
'@)
    $tests = @(
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunQueryCredentialSecuritySelfTests',
        'RunCredentialTests',
        'RunAdapterInfoTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunEmbeddedBridgeScriptSelfTests',
        'RunCalibrationBridgeProcessSelfTests',
        'RunReportPackageSeamSelfTests',
        'RunFuzzyMatchRecordProbe'
    )
    foreach ($test in $tests) {
        try { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = 'ERROR: ' + $_.Exception.Message }
        $results.Add([pscustomobject]@{ test = $test; result = "$value" })
        Write-Output "$test : $value"
    }
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'results.json')
}
if ($results.Count -ne 12 -or ($results | Where-Object { $_.result -ne 'PASS' })) {
    exit 1
}
