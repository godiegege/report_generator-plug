# 第五/六轮审查修复验证：P1（modArkImageMapping 缺失模块）+ P2（零阻断自测假阴性）
# + P2（确认写入的人工覆盖留痕：报告编号、覆盖字段）。
# 结构沿用 ../code-review-2026-09-22-round4/run-verify.ps1（看门狗 + 桥接配置兜底还原）。
# Part A  边界自测 + 设备有效期聚合自测（P2 修复不回归）
# Part B  P1 端到端：核对页夹具 -> ApplyReviewedImageResults -> 目标写入 + 留痕 + 缓存失效
# Part C  P1 拒绝路径：未确认行不动、缺原因拒绝、状态非待核对拒绝、单位不一致拒绝
# Part D  P2 变异试验：禁用表头识别后边界自测必须失败（证明新断言有效）
# Part E  导入工具冒烟：tools/import_modules_into_workbook.ps1 导入全部根模块后可编译可运行
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$watchdogScript = Join-Path $root '.scratch/sheet-credential-input/dialog-watchdog.ps1'
$pidFile  = Join-Path $PSScriptRoot 'excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'watchdog-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class H{ [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h,out int pid); }
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File', $watchdogScript,
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)

$bridgeKey = 'HKCU:\Software\VB and VBA Program Settings\EmissionReport\CalibrationBridge'
$bridgeKeyExisted = Test-Path $bridgeKey
$bridgeSaved = @{}
foreach ($n in @('Script','Host','Port')) {
    $v = $null
    if ($bridgeKeyExisted) {
        $v = (Get-ItemProperty -Path $bridgeKey -Name $n -ErrorAction SilentlyContinue).$n
    }
    $bridgeSaved[$n] = $v
}

$results = [Collections.Generic.List[object]]::new()
function Add-Result([string]$part, [string]$status, [string]$detail) {
    $script:results.Add([pscustomobject]@{ part = $part; status = $status; detail = $detail })
    Write-Host ("{0,-12} {1,-6} {2}" -f $part, $status, ($detail -replace '\s+', ' '))
}
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excelPid = 0
    [void][H]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    Write-Host "excel pid = $excelPid"
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1   # msoAutomationSecurityLow：允许 Run 调用导入的宏
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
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
    $unitPath = Join-Path $root 'tests/modArkImageTests.bas'
    $unitSource = [IO.File]::ReadAllText($unitPath)
    $unitSource = [regex]::Replace($unitSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
    $unitComponent = $book.VBProject.VBComponents.Add(1)
    $unitComponent.Name = 'modArkImageTests'
    $unitComponent.CodeModule.AddFromString($unitSource)
    Write-Host "imported $($files.Count) modules"
    $importedNames = @($book.VBProject.VBComponents | ForEach-Object { $_.Name })
    if ($importedNames -notcontains 'modArkImageMapping') {
        throw 'modArkImageMapping 未被导入'
    }

    $pngPath = Join-Path $PSScriptRoot 'test-image.png'
    [IO.File]::WriteAllBytes($pngPath, [Convert]::FromBase64String(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8A' +
        'AusB9YwC6i8AAAAASUVORK5CYII='))
    try {
        $unitResult = [string]$excel.Run(
            "'$($book.Name)'!modArkImageTests.RunArkImageUnitTests", $pngPath)
    } catch {
        $unitResult = "HARNESS_ERROR: $($_.Exception.Message)"
    }
    Add-Result 'F-image-unit' ($(if ($unitResult -eq 'PASS') {'PASS'} else {'FAIL'})) $unitResult

    # ---------- Part A：两个 VBA 自测入口 ----------
    foreach ($test in @('RunCalibrationScanBoundarySelfTests', 'RunAllDeviceExpiryTests')) {
        try   { $value = [string]$excel.Run("'$($book.Name)'!$test") }
        catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
        $ok = if ($test -eq 'RunAllDeviceExpiryTests') { $value -notmatch 'FAIL|ERROR' } else { $value -eq 'PASS' }
        Add-Result 'A-selftests' ($(if ($ok) {'PASS'} else {'FAIL'})) "$test => $value"
    }

    # ---------- Part B/C：确认写入端到端（夹具复刻 CreateReviewSheet 契约） ----------
    # 列位：I 目标工作表 J 目标单元格 K 目标单位 L 报告编号 M 确认写入 N 覆盖原因
    #       O 确认结果 P 覆盖字段 Q 原值/公式 R 操作时间 S 操作人 T 新值 U 车辆标识
    # 先捕获目标页再 Add 其他页（Add 会插到当前页之前）。
    $target = $book.Worksheets.Item(1)
    $target.Name = '报告'
    # 报告页表头带报告编号，并在自动化设置第 13 行登记，使其成为“设置页登记的报告页”。
    $target.Range('A1').Value2 = '报告编号：ABC-2026-0001'
    $settings = $book.Worksheets.Add()
    $settings.Name = '自动化设置'
    $settings.Range('A13').Value2 = '报告'
    $record = $book.Worksheets.Add()
    $record.Name = '记录单'
    $ws = $book.Worksheets.Add()
    $ws.Name = 'P1ReviewFixture'
    $ws.Range('XFD1').Value2 = 'ER_ARK_IMAGE_REVIEW_V1'
    # 列头直接取生产代码的 ReviewHeaders()，夹具与核对页结构不会各自漂移。
    $headers = $excel.Run("'" + $book.Name + "'!modArkImageResults.ReviewHeaders")
    $ws.Range('A7').Resize(1, 21).Value2 = $headers
    if ("$($ws.Range('L7').Text)" -ne '报告编号' -or "$($ws.Range('P7').Text)" -ne '覆盖字段') {
        throw "核对页列头与预期列位不符：L7=$($ws.Range('L7').Text) P7=$($ws.Range('P7').Text)"
    }
    # 与 CreateReviewSheet 一致：数据区文本格式，避免日期/数字串被 Excel 强制转换。
    $ws.Range('A8:U18').NumberFormat = '@'
    function Set-ReviewRow([int]$r, [object[]]$values) {
        $ws.Range("A$r").Resize(1, $values.Count).Value2 = $values
    }
    $ok8 = 'ABC-2026-0001'
    # 行8 合法写入报告页；行9 未确认；行10 缺原因；行11 状态缺失；行12 单位不一致；
    # 行13 非法地址；行14 缺报告编号；行15 报告编号与报告页不符；行16 记录单 + 人工编号。
    Set-ReviewRow 8  @('蒸发','NOx','循环','12.5','ppm','证据','待核对','','报告','C5','ppm',$ok8,'是','图片识别回填')
    Set-ReviewRow 9  @('蒸发','CO','循环','8.1','ppm','证据','待核对','','报告','C6','ppm',$ok8,'否','')
    Set-ReviewRow 10 @('蒸发','THC','循环','3.2','ppm','证据','待核对','','报告','C7','ppm',$ok8,'是','')
    Set-ReviewRow 11 @('蒸发','NOx','循环','9.9','ppm','证据','缺失','','报告','C8','ppm',$ok8,'是','有原因')
    Set-ReviewRow 12 @('蒸发','NOx','循环','7.7','g/kWh','证据','待核对','','报告','C9','ppm',$ok8,'是','有原因')
    Set-ReviewRow 13 @('蒸发','NOx','循环','6.6','ppm','证据','待核对','','报告','A0','ppm',$ok8,'是','有原因')
    Set-ReviewRow 14 @('蒸发','NOx','循环','5.5','ppm','证据','待核对','','报告','C10','ppm','','是','有原因')
    Set-ReviewRow 15 @('蒸发','NOx','循环','4.4','ppm','证据','待核对','','报告','C11','ppm','XYZ-2026-0009','是','有原因')
    Set-ReviewRow 16 @('RDE','CO','全程','3.3','mg/km','证据','待核对','','记录单','D4','mg/km','REC-2026-0002','是','记录单回填')
    Set-ReviewRow 17 @('蒸发','NOx','循环','6.6','ppm','证据','待核对','','报告','XFE1','ppm',$ok8,'是','有原因')
    Set-ReviewRow 18 @('蒸发','NOx','循环','6.6','ppm','证据','待核对','','报告','A9999999','ppm',$ok8,'是','有原因')
    $target.Range('C5').Value2 = '(旧值)'
    $record.Range('D4').Formula = '=1+2'
    # 注意：本机中文版 Excel 上 NumberFormat = "General" 会报 1004（区域相关格式名），
    # 夹具不设置 General——新工作簿单元格默认就是 General；生产代码只用 "@"（区域无关）。

    # 报告页编号查询：登记的报告页返回表头编号，记录单（未登记）返回空。
    $lookupReport = [string]$excel.Run("'" + $book.Name + "'!modEmissionReportCore.GetConfiguredReportNumberForSheet", $book, '报告')
    $lookupRecord = [string]$excel.Run("'" + $book.Name + "'!modEmissionReportCore.GetConfiguredReportNumberForSheet", $book, '记录单')

    # 数据修订标记是递增计数（Part A 的自测已推高它），只断言本次写入使其递增。
    function Get-ChangeMarker {
        try { return [string]$book.Names.Item('__ReportDataChangedAt').RefersTo } catch { return 'MISSING' }
    }
    $markerBefore = Get-ChangeMarker
    $excel.Run("'" + $book.Name + "'!modArkImageResults.ApplyReviewedImageResults")

    # 写入与留痕（CONTEXT.md 人工覆盖留痕：报告编号、字段名、原值、新值、操作人、
    # 操作时间、覆盖原因、确认结果）
    $bOk = $true; $bDetail = [Collections.Generic.List[string]]::new()
    function Expect-B([bool]$cond, [string]$what) {
        if (-not $cond) { $script:bOk = $false; $bDetail.Add($what) }
    }
    Expect-B ($lookupReport -eq $ok8) "lookup(报告)=$lookupReport"
    Expect-B ($lookupRecord -eq '') "lookup(记录单)=$lookupRecord"
    Expect-B ("$($target.Range('C5').Text)" -eq '12.5') "C5=$($target.Range('C5').Text)"
    Expect-B ("$($target.Range('C5').NumberFormat)" -eq '@') "C5fmt=$($target.Range('C5').NumberFormat)"
    Expect-B ("$($ws.Range('L8').Text)" -eq $ok8) "L8=$($ws.Range('L8').Text)"
    Expect-B ("$($ws.Range('N8').Text)" -eq '图片识别回填') "N8=$($ws.Range('N8').Text)"
    Expect-B ("$($ws.Range('O8').Text)" -match '^已写入') "O8=$($ws.Range('O8').Text)"
    Expect-B ("$($ws.Range('P8').Text)" -eq '蒸发/NOx/循环 -> 报告!C5') "P8=$($ws.Range('P8').Text)"
    Expect-B ("$($ws.Range('Q8').Text)" -eq '(旧值)') "Q8=$($ws.Range('Q8').Text)"
    Expect-B ("$($ws.Range('R8').Text)" -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$') "R8=$($ws.Range('R8').Text)"
    Expect-B ("$($ws.Range('S8').Text)".Length -gt 0) 'S8=空'
    Expect-B ("$($ws.Range('T8').Text)" -eq '12.5') "T8=$($ws.Range('T8').Text)"
    # 记录单不是登记的报告页：人工填写的报告编号即被采信并留痕。
    Expect-B ("$($record.Range('D4').Text)" -eq '3.3') "记录单D4=$($record.Range('D4').Text)"
    Expect-B ("$($ws.Range('O16').Text)" -match '^已写入') "O16=$($ws.Range('O16').Text)"
    Expect-B ("$($ws.Range('L16').Text)" -eq 'REC-2026-0002') "L16=$($ws.Range('L16').Text)"
    Expect-B ("$($ws.Range('P16').Text)" -eq 'RDE/CO/全程 -> 记录单!D4') "P16=$($ws.Range('P16').Text)"
    Expect-B ("$($ws.Range('Q16').Text)" -eq '公式: =1+2') "Q16=$($ws.Range('Q16').Text)"
    # 缓存失效标记（人工改动同口径）
    $marker = Get-ChangeMarker
    $beforeNum = if ($markerBefore -match '^=(\d+)$') { [long]$Matches[1] } else { 0 }
    if ($marker -notmatch '^=(\d+)$' -or [long]$Matches[1] -le $beforeNum) {
        $bOk = $false; $bDetail.Add("marker $markerBefore -> $marker")
    }
    Add-Result 'B-apply' ($(if ($bOk) {'PASS'} else {'FAIL'})) ($bDetail -join '; ')

    # 拒绝路径：O9 空（未确认），O10-O15 拒绝且无留痕，目标单元格未被改动
    $cOk = $true; $cDetail = [Collections.Generic.List[string]]::new()
    if ("$($ws.Range('O9').Text)" -ne '') { $cOk = $false; $cDetail.Add("O9=$($ws.Range('O9').Text)") }
    foreach ($r in @(10..15) + @(17..18)) {
        $nv = "$($ws.Range("O$r").Text)"
        if ($nv -notmatch '^拒绝：') { $cOk = $false; $cDetail.Add("O$r=$nv") }
        if ("$($ws.Range("P$r").Text)$($ws.Range("T$r").Text)" -ne '') { $cOk = $false; $cDetail.Add("P/T$r 有留痕") }
    }
    if ("$($ws.Range('O14').Text)" -notmatch '报告编号未填写') { $cOk = $false; $cDetail.Add("O14=$($ws.Range('O14').Text)") }
    if ("$($ws.Range('O15').Text)" -notmatch '不一致') { $cOk = $false; $cDetail.Add("O15=$($ws.Range('O15').Text)") }
    foreach ($r in 17..18) {
        if ("$($ws.Range("O$r").Text)" -notmatch '地址无效') {
            $cOk = $false; $cDetail.Add("O$r=$($ws.Range("O$r").Text)")
        }
    }
    foreach ($addr in @('C7','C8','C9','C10','C11')) {
        if ("$($target.Range($addr).Text)" -ne '') { $cOk = $false; $cDetail.Add("$addr被写入") }
    }
    # A0 是非法地址（行号为 0），目标侧无法引用；O13 的拒绝文案即证明。
    Add-Result 'C-reject' ($(if ($cOk) {'PASS'} else {'FAIL'})) ($cDetail -join '; ')

    # A cleared result must not allow the same review row to overwrite the original audit.
    $originalAudit = [string]$ws.Range('Q8').Value2
    $originalTime = [string]$ws.Range('R8').Value2
    $ws.Range('M10:M15').Value2 = '否'
    $ws.Range('M17:M18').Value2 = '否'
    $ws.Range('O8').ClearContents()
    $ws.Range('O16').Value2 = 'edited result'
    $markerBeforeRepeat = Get-ChangeMarker
    $ws.Activate()
    $excel.Run("'$($book.Name)'!modArkImageResults.ApplyReviewedImageResults")
    $markerAfterRepeat = Get-ChangeMarker
    $repeatOk = ([string]$target.Range('C5').Value2 -eq '12.5') -and
        ([string]$ws.Range('Q8').Value2 -eq $originalAudit) -and
        ([string]$ws.Range('R8').Value2 -eq $originalTime) -and
        ([string]$ws.Range('O8').Value2 -eq '') -and
        ([string]$record.Range('D4').Value2 -eq '3.3') -and
        ($markerAfterRepeat -eq $markerBeforeRepeat)
    $repeatDetail = "target=$($target.Range('C5').Value2); " +
        "original=$($ws.Range('Q8').Value2); time=$($ws.Range('R8').Value2); " +
        "result=$($ws.Range('O8').Value2); record=$($record.Range('D4').Value2); " +
        "marker=$markerBeforeRepeat->$markerAfterRepeat"
    Add-Result 'G-repeat' ($(if ($repeatOk) {'PASS'} else {'FAIL'})) $repeatDetail

    # ---------- Part D：P2 变异试验 ----------
    # 在 IsCalibrationValidityHeaderCell 的空文本守卫后插入 Exit Function，强/弱两个分支
    # 都不再执行（表头彻底漏识）；零阻断用例应因缺少“已核查”通过行而失败。
    # 只插一整行，不改写多行 If 条件，避免括号失衡导致编译错误。
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $procStart = $core.ProcStartLine('IsCalibrationValidityHeaderCell', 0)
    $procEnd = $procStart + $core.ProcCountLines('IsCalibrationValidityHeaderCell', 0)
    $mutLine = 0
    for ($i = $procStart; $i -lt $procEnd; $i++) {
        if ($core.Lines($i, 1) -like '*If normalizedText = vbNullString Then Exit Function*') {
            $mutLine = $i + 1; break
        }
    }
    if ($mutLine -eq 0) { throw '变异锚点未找到' }
    $core.InsertLines($mutLine, '    Exit Function ''MUTATION')
    try   { $mutated = [string]$excel.Run("'$($book.Name)'!RunCalibrationScanBoundarySelfTests") }
    catch { $mutated = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
    if ($mutated -match '已核查|零阻断') {
        Add-Result 'D-mutation' 'PASS' "变异后自测失败，报错指向新断言：$mutated"
    } else {
        Add-Result 'D-mutation' 'FAIL' "变异后自测未按预期失败：$mutated"
    }
    # 还原变异
    if ($core.Lines($mutLine, 1) -like "*Exit Function 'MUTATION*") { $core.DeleteLines($mutLine, 1) }
    else { throw '变异行位置漂移，无法还原' }
    try   { $restored = [string]$excel.Run("'$($book.Name)'!RunCalibrationScanBoundarySelfTests") }
    catch { $restored = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
    Add-Result 'D-restore' ($(if ($restored -eq 'PASS') {'PASS'} else {'FAIL'})) "还原后自测 => $restored"

    # ---------- Part E：导入工具冒烟 ----------
    $importScript = Join-Path $root 'tools/import_modules_into_workbook.ps1'
    $outXlsm = Join-Path $PSScriptRoot 'p1-smoke.xlsm'
    Remove-Item $outXlsm -ErrorAction SilentlyContinue
    $empty = Join-Path $PSScriptRoot 'p1-empty.xlsx'
    $probe = $excel.Workbooks.Add()
    $probe.SaveAs($empty, 51)   # xlOpenXMLWorkbook
    $probe.Close($false)
    $importLog = @()
    $importExit = -1
    try {
        $importLog = & powershell -NoProfile -ExecutionPolicy Bypass -File $importScript `
            -Source $empty -Output $outXlsm -SkipLocalCredential -NoVerify 2>&1
        $importExit = $LASTEXITCODE
    } catch {
        $importLog = @($_.Exception.Message)
    }
    $eOk = ($importExit -eq 0) -and (Test-Path $outXlsm)
    $eDetail = "exit=$importExit"
    if ($eOk) {
        $check = $excel.Workbooks.Open($outXlsm, 0, $true)
        $names = @($check.VBProject.VBComponents | ForEach-Object { $_.Name })
        $eDetail += "; modules=$($names.Count); hasMapping=$($names -contains 'modArkImageMapping')"
        if ($names -notcontains 'modArkImageMapping') { $eOk = $false }
        try {
            $v = [string]$excel.Run("'" + $check.Name + "'!modArkImageResults.IsMeasurementNumber", '12.5')
            if ($v -ne 'True') { $eOk = $false; $eDetail += "; probe=$v" }
        } catch { $eOk = $false; $eDetail += "; probe-error=$($_.Exception.Message)" }
        $panelOk = $true
        try {
            $excel.Run("'$($check.Name)'!modEmissionReportMenu.OpenEmissionReportConsole")
            $panels = @($check.Worksheets | Where-Object {
                [string]$_.Range('XFD1').Value2 -eq 'ER_ARK_IMAGE_PANEL_V1'
            })
            if ($panels.Count -ne 1) { throw "panel count = $($panels.Count)" }
            $panel = $panels[0]
            $panel.Range('B3').Value2 = 'custom-model'
            $firstName = [string]$panel.Name
            $excel.Run("'$($check.Name)'!modEmissionReportMenu.OpenEmissionReportConsole")
            $panels = @($check.Worksheets | Where-Object {
                [string]$_.Range('XFD1').Value2 -eq 'ER_ARK_IMAGE_PANEL_V1'
            })
            if ($panels.Count -ne 1 -or [string]$panels[0].Name -ne $firstName -or
                [string]$panels[0].Range('B3').Value2 -ne 'custom-model') {
                throw 'panel initialization was not idempotent'
            }
            if ([string]$panel.Buttons('ER_ARK_SELECT').OnAction -notmatch 'SelectResultImage' -or
                [string]$panel.Buttons('ER_ARK_EXTRACT').OnAction -notmatch 'ExtractResultImage') {
                throw 'panel buttons are not connected'
            }
        } catch {
            $panelOk = $false
            $eDetail += "; panel-error=$($_.Exception.Message)"
        }
        Add-Result 'H-panel' ($(if ($panelOk) {'PASS'} else {'FAIL'})) `
            'Console creates one panel and preserves its settings on a second initialization.'
        # 跨模块调用探针：modArkImageResults 编译通过即证明 modArkImageMapping 引用可解析；
        # 无核对页时应抛出模块自身的 Fail 错误（COM 异常回到调用方，不弹 VBA 错误框）。
        try {
            $null = $excel.Run("'" + $check.Name + "'!modArkImageMapping.ApplyReviewedImageResults")
            $eDetail += "; mapping-call=returned"
        } catch {
            $eDetail += "; mapping-call=raised(" + (($_.Exception.Message -replace '\s+', ' ').Substring(0, [Math]::Min(80, $_.Exception.Message.Length)) + ")")
        }
        $check.Close($false)
    } else {
        $eDetail += "; " + (($importLog | Select-Object -Last 5) -join ' | ')
    }
    Add-Result 'E-import' ($(if ($eOk) {'PASS'} else {'FAIL'})) $eDetail
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    Add-Result 'FATAL' 'FAIL' "$($_.Exception.Message)"
} finally {
    if ($bridgeKeyExisted) {
        foreach ($n in @('Script','Host','Port')) {
            if ($null -eq $bridgeSaved[$n]) {
                Remove-ItemProperty -Path $bridgeKey -Name $n -ErrorAction SilentlyContinue
            } else {
                Set-ItemProperty -Path $bridgeKey -Name $n -Value $bridgeSaved[$n]
            }
        }
    } elseif (Test-Path $bridgeKey) {
        Remove-Item -Path $bridgeKey -Recurse -Force -ErrorAction SilentlyContinue
    }
    foreach ($junk in @('p1-empty.xlsx', 'p1-smoke.xlsm', 'test-image.png')) {
        Remove-Item (Join-Path $PSScriptRoot $junk) -ErrorAction SilentlyContinue
    }
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'verify.json')
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}
$failed = $results | Where-Object { $_.status -ne 'PASS' }
if ($failed) { Write-Host "`nFAILED: $($failed.Count)"; exit 1 }
Write-Host "`nALL PASS"
