# 共用的期望校验：run-review.ps1 与 run-review-fix-checks.ps1 此前各自整段重复这段逻辑，
# 现集中到一处，两个脚本只登记各自的 $expectedFragments。
# 返回 $true 表示全部满足；任何一项不满足都打印 EXPECT FAIL 明细并返回 $false。
# 判定范围覆盖三类此前漏判的情况：
#   1) 期望登记了但结果缺席（脚本中途崩溃/漏跑，不能因为「没结果就没得判」而通过）；
#   2) 有结果但没登记期望（新增用例必须同步登记期望）；
#   3) FATAL / HARNESS_ERROR / 空结果。
function Test-ReviewExpectations {
    param(
        [Parameter(Mandatory = $true)] $Results,
        [Parameter(Mandatory = $true)] [hashtable] $ExpectedFragments
    )

    $failed = $false
    $seen = @{}

    foreach ($item in $Results) {
        $name = [string]$item.test
        $value = [string]$item.result
        $seen[$name] = $true
        if ($name -eq 'FATAL' -or $value -match 'HARNESS_ERROR' -or
            [string]::IsNullOrWhiteSpace($value)) {
            Write-Host ("EXPECT FAIL {0}: {1}" -f $name, $value)
            $failed = $true
            continue
        }
        if (-not $ExpectedFragments.ContainsKey($name)) {
            Write-Host ("EXPECT FAIL {0}: no expectation registered" -f $name)
            $failed = $true
            continue
        }
        foreach ($fragment in $ExpectedFragments[$name]) {
            if ($value -notmatch $fragment) {
                Write-Host ("EXPECT FAIL {0}: missing '{1}' in {2}" -f $name, $fragment, $value)
                $failed = $true
            }
        }
    }

    foreach ($name in @($ExpectedFragments.Keys)) {
        if (-not $seen.ContainsKey($name)) {
            Write-Host ("EXPECT FAIL {0}: no result recorded" -f $name)
            $failed = $true
        }
    }

    return (-not $failed)
}

# 弹窗看门狗日志判定：日志非空说明自动化期间弹出过模态对话框，
# 即使各用例断言全过也不能算通过（此前只打印不判定）。
function Test-NoUnexpectedDialogs {
    param([Parameter(Mandatory = $true)] [string] $LogPath)

    if (-not (Test-Path -LiteralPath $LogPath)) { return $true }
    $lines = @(Get-Content -LiteralPath $LogPath |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($lines.Count -eq 0) { return $true }

    Write-Host ("EXPECT FAIL dialogs.log: {0} unexpected dialog(s)" -f $lines.Count)
    foreach ($line in $lines) { Write-Host ("  {0}" -f $line) }
    return $false
}
