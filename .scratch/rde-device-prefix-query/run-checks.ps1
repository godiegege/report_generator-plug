# 在隔离 Excel 内存工作簿中验证 RDE 出厂编号前缀归组规则，不访问用户工作簿和真实凭据。
# 导入仓库全部模块（不含本地凭据模块），先跑一组前缀规则探针，再跑受影响的 VBA 自测。
param([switch]$ProbeOnly)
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
    # 探针直接调用私有的 ResolveDeviceQueryNumber，逐条列出输入与输出，供人工核对规则边界
    $module = $book.VBProject.VBComponents.Item('modDeviceExpiryRefresh').CodeModule
    $module.AddFromString(@'
Public Function RdePrefixProbe() As String
    Dim cases As Variant
    Dim i As Long
    Dim output As String
    Dim actual As String
    Dim failures As Long
    On Error GoTo Failed
    ' Array(输入编号, 记录单类别, 期望查询编号)
    cases = Array( _
        Array("VMJ9GFUB-GS/" & vbLf & "200702CL/" & vbLf & "8060HT2286/" & vbLf & "8060HT2286/" & vbLf & "AA19093838", "RDE", "VMJ9GFUB"), _
        Array("VMJ9GFUB-PN", "RDE", "VMJ9GFUB"), _
        Array("VMJ9GFUB-FA", "RDE", "VMJ9GFUB"), _
        Array("UAYW1BJD-GS/200703CL/8060HT2086", "rde", "UAYW1BJD"), _
        Array("VMJ9GFUB-PN", "", "VMJ9GFUB-PN"), _
        Array("VMJ9GFUB-PN", "EXHAUST", "VMJ9GFUB-PN"), _
        Array("12100051-2", "RDE", "12100051-2"), _
        Array("JDHM241010-4-2", "RDE", "JDHM241010-4-2"), _
        Array("51527065/0221", "RDE", "51527065/0221"), _
        Array("0045502987", "RDE", "0045502987"), _
        Array("DEV-SAME-EXPIRED", "RDE", "DEV-SAME-EXPIRED"), _
        Array("DEV-001", "RDE", "DEV-001"), _
        Array("ABC-EFM", "RDE", "ABC"), _
        Array("ABC-A", "RDE", "ABC-A"), _
        Array("ABC-ABCD", "RDE", "ABC-ABCD"), _
        Array("-GS", "RDE", "-GS"), _
        Array("VMJ9GFUB-", "RDE", "VMJ9GFUB-"), _
        Array("VMJ9GFUB - GS", "RDE", "VMJ9GFUB"), _
        Array("", "RDE", ""))
    For i = LBound(cases) To UBound(cases)
        actual = ResolveDeviceQueryNumber(CStr(cases(i)(0)), CStr(cases(i)(1)))
        If StrComp(actual, CStr(cases(i)(2)), vbBinaryCompare) <> 0 Then failures = failures + 1
        output = output & IIf(StrComp(actual, CStr(cases(i)(2)), vbBinaryCompare) = 0, "ok   ", "FAIL ") & _
            Replace(CStr(cases(i)(0)), vbLf, "\n") & " [" & CStr(cases(i)(1)) & "] -> " & actual & vbLf
    Next i
    RdePrefixProbe = IIf(failures = 0, "PASS", "FAIL(" & failures & ")") & vbLf & output
    Exit Function
Failed:
    RdePrefixProbe = "ERROR " & Err.Number & ": " & Err.Description & vbLf & output
End Function
'@)
    $tests = @(
        'RdePrefixProbe',
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunReportPackageSeamSelfTests'
    )
    if ($ProbeOnly) { $tests = @('RdePrefixProbe') }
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
    $resultName = 'results.json'
    if ($ProbeOnly) { $resultName = 'probe-results.json' }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot $resultName)
}
