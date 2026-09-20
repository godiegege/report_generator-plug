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

# 入库 JSON 全文不得出现「四位年 + 两位月 + 两位日」的绝对日期形态（如 2027-09-18）。
# 写回值恒为「今天 + 1 年」，一旦有绝对日期漏进 JSON，入库文件必然随运行日漂移——
# 本断言直接证明「不随运行日漂移」这个被验证的性质（两日连跑只是它的必要条件，
# 且不改系统日期即可复现，见 plan-round2.md:218-222），与「同日连跑 SHA-256 一致」并列。
# 例外只放两条解析器自测的固定夹具：date9_17_2020=2020-09-17（输入 "9/17/2020"）与
# date2020_09=2020-09-30（输入 "2020-09" 的月末）——常量输入的确定性输出，不随运行日变化；
# 「写回值恒为今天+1年」那类漂移风险字段不在例外之内。名单与 JSON 失配时断言照常命中并
# 判失败（fail-closed），不会静默放行。
# （2026-09-19 第三轮审查修复（Standards 2）：此段此前在 run-review.ps1 与
# run-review-fix-checks.ps1 各写一份、逐字重复且注释已各自漂移，现下沉到本共享缝。）
function Test-JsonHasNoAbsoluteDate {
    param(
        [Parameter(Mandatory = $true)] [string] $JsonPath,
        [string[]] $AllowedFixtures = @('date9_17_2020=2020-09-17', 'date2020_09=2020-09-30')
    )

    $absoluteDatePattern = '(?<![0-9-])[0-9]{4}-[0-9]{2}-[0-9]{2}(?![0-9-])'
    $scrubbed = [IO.File]::ReadAllText($JsonPath)
    foreach ($fixture in $AllowedFixtures) { $scrubbed = $scrubbed.Replace($fixture, '') }

    if ($scrubbed -match $absoluteDatePattern) {
        Write-Host ("EXPECT FAIL json-no-absolute-date: " +
            "committed JSON contains an absolute date ({0})" -f $Matches[0])
        return $false
    }

    return $true
}
