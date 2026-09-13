# 自测结果断言：任一自测未返回 PASS 就以非零状态退出，
# 避免失败被运行器吞掉（只收集返回值而不判断）。
function Assert-ReviewResults {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Results,
        [Parameter(Mandatory = $true)]
        [string[]]$ExpectedTests
    )

    $reviewFailures = @($Results | Where-Object {
        $null -eq $_.result -or "$($_.result)".Trim() -ne 'PASS'
    })
    $reviewExecuted = @($Results | ForEach-Object { $_.test })
    $reviewMissing = @($ExpectedTests | Where-Object { $_ -notin $reviewExecuted })

    foreach ($reviewFailure in $reviewFailures) {
        Write-Host "FAILED  $($reviewFailure.test): $($reviewFailure.result)"
    }
    foreach ($reviewName in $reviewMissing) {
        Write-Host "MISSING $reviewName : 未执行或未返回结果"
    }
    if ($reviewFailures.Count -gt 0 -or $reviewMissing.Count -gt 0) {
        Write-Host ("自测未全部通过：失败 {0} 项，缺失 {1} 项。" -f `
            $reviewFailures.Count, $reviewMissing.Count)
        exit 1
    }
    Write-Host "自测全部通过：共 $($Results.Count) 项。"
}
