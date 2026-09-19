# 2026-09-18 修复计划（第二轮：回应 `review-fixes.md`）

- 审查对象：`.scratch/code-review-2026-09-18/review-fixes.md`（对第一轮修复的双轴再审）
- 基准：工作树未提交改动（HEAD = `12c94e5`）
- 规格：`.scratch/code-review-2026-09-18/plan.md`（第一轮修复计划）
- 约束：`CONTEXT.md`（术语表，具约束力）、`docs/agents/domain.md`、
  `docs/adr/0001-report-package-execution-seam.md`
- 主审已对 `review-fixes.md` 全部 15 项发现逐条做代码级核验：14 项成立，1 项（Spec (a)
  缺 `"2026-08-19"` 断言）事实成立但定性需改；报告自身有 1 处数字错误
  （`EvaluateCalibrationExpiryCell` 实为 **18 参**，报告写 15 参）。本计划按核验后的事实编写。

## 裁定分级

| 级 | 项 | 依据 |
|---|---|---|
| P0 | 疑似日期登记不分拒绝原因，提示文案对两类值为假陈述 | 两轴共同最重项，且与 `CONTEXT.md` L22 冲突 |
| P1 | 年份越窗需保留闭环但必须换成真陈述 | 第一轮 `plan.md:162-163` 有意纳入，文案错了 |
| P2 | 结果表扫描序言第三份拷贝；年份窗谓词重复；`datePrecision` 魔数 | Fowler 基线，且 P0/P1 落地必然触碰 |
| P2 | 注释示例 `2026/8` 失准；`suspectedDateLocation` 命名失当 | 同上，随 P0 重构自然关闭 |
| P2 | `fix-report.md` 三处准确性修正 | 交付记录必须如实 |
| P3 | 测试缺口两项（`"2026-08-19"` 独立断言、§七 两日连跑） | 验收完整性 |
| — | 余下数据泥团（18 参中的其余 15 个） | 本轮不做，见「本轮不做」 |

## 一、P0：疑似日期登记按拒绝原因分流

### 依据

`modEmissionReportCore.bas:5976` 对 `TryGetCalibrationExpiryDateForValidation` 的**任意** False
都登记疑似日期，而该函数有 6 条 False 出口。经核验，在该调用点实际可达的是三类：

| 出口 | 行 | 语义 | 当前文案是否为真 |
|---|---|---|---|
| 无日期语义 / 整体解析失败 | `:6454`、`:6458-6460` | 真的解析不了 | 真 |
| 行内无设备名 | `:6456-6457` | 该行本就不参与判断 | **假** |
| 年份越窗 | `:6466-6467` | 解析成功、年份超窗 | **假** |

（`IsError` 与对象为 Nothing 两条出口在 `:5974` 之前已被过滤，不可达。）

提示文案（`:5761-5763`）断言「起手是四位年、但整体无法解析为日期；这些设备未参与校准
有效期判断」——后半句对三类都真，**前半句对后两类为假**。

三条加重事实（`review-fixes.md` 未提，主审核验）：

1. **有术语表依据，不止是判断题。** `CONTEXT.md` L22 把设备名要求写成检查的独立构成条件：
   「仅解析具有明确日期语义的有效期值，*且该值所在行必须在有效期列前方的
   『名称/设备名称/仪器名称』列中具有非空设备名称*」。把术语表明确区分的两件事
   合并成一句「无法解析」，比「判断题」更接近硬违规。
2. **放大场景。** `CalibrationExpiryRowHasEquipmentName`（`:6513`）不仅在设备名单元格为空时
   返回 False，在**有效期列左侧没有可识别名称表头**时也返回 False——
   `IsEquipmentNameHeaderText` 只接受精确「名称」或含「设备名称」/「仪器名称」。
   记录单若用「器具名称」，或名称列排在有效期列右侧，则该列每一个可正常解析的日期
   都被登记，输出 `COUNT=N` 条假警告。
3. **零测试覆盖。** 夹具（`:4583-4590`）C5/C6 两行都填了 B 列设备名，这条路径无用例。

### 改动点

**1. 新增拒绝原因枚举**（`modEmissionReportCore.bas`，与 `PROOF_MAX_YEAR` 同区）

```vba
Public Enum CalibrationExpiryRejectReason
    ceRejectNone = 0
    ceRejectInvalidInput = 1        ' 对象为 Nothing / IsError
    ceRejectNoDateSemantic = 2      ' 无日期语义（含整体解析失败）
    ceRejectNoEquipmentName = 3     ' 行内无设备名——CONTEXT.md L22 的独立条件
    ceRejectParseFailed = 4         ' 有日期语义但 Value/Text 均解析失败
    ceRejectYearOutOfWindow = 5     ' 解析成功但年份超出判定窗
End Enum
```

**2. `TryGetCalibrationExpiryDateForValidation`（`:6439`）增原因出参**

```vba
Public Function TryGetCalibrationExpiryDateForValidation( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByRef expiryDate As Date, _
    Optional ByRef rejectReason As CalibrationExpiryRejectReason) As Boolean
```

用 `Optional` 而不是必填：该函数另有 **10 个调用点**全部不关心原因——
`modDeviceExpiryRefresh.bas:700`、`:2577`、`:3059`（生产）与
`modReportPackageSelfTest.bas:406/414/420/429/437/443/451`（断言）。
`Optional` 使这 10 处一字不改、结论不变，本轮行为变更被限制在扫描侧一个调用点。
（**2026-09-19 第三轮勘误**：原文写「12 个」并把 `:461`/`:467` 计入，那两行在 HEAD=`12c94e5`
上是 `TryParseCalibrationExpiryValue` 的调用，属另一个函数。两函数对既有调用点均无改动，
结论不变，只改计数。）

每条 `Exit Function` 之前置 `rejectReason`，成功路径置 `ceRejectNone`。

**3. 两个透传参数合并为一个登记簿**

现状：`suspectedDateCount` + `suspectedDateLocation` 穿过 `EvaluateCalibrationExpiryCell`
（18 参）与 `ScanCalibrationDatesFromHeader`（20 参）两个签名、4 个调用点
（`:5703` 入口透传，`:5888`、`:5902`、`:5930` 三处扫描）。若按原结构给年份越窗再加一对
参数，两个签名会变成 20 / 22 参——把 `review-fixes.md` 已指出的泥团做得更差。

改为单一登记簿：

```vba
' suspectRegistry: key = CalibrationExpiryRejectReason（Long），
' value = Dictionary("Count" -> Long, "Locations" -> String)
ByVal suspectRegistry As Object
```

`ByVal` 即可——Dictionary 是引用类型，被调用方的写入对调用方可见。嵌套 Dictionary 取值
写法沿用仓库既有风格（见 `modDeviceExpiryRefresh.bas:1250-1256` 的 `entry("OriginalDate")`）。
净效果：18 → 17 参、20 → 19 参，且**此后新增拒绝原因不再增加参数**。

`RegisterSuspectedUnparsedDate`（`:6047`）改为
`RegisterCalibrationExpiryReject(registry, reason, valueCell)`，地址上限
`PROOF_SUSPECTED_DATE_MAX_LOCATIONS = 5`（`:145`）按原因分别计。

**4. `EvaluateCalibrationExpiryCell`（`:5976`）按原因分流**

```vba
If Not TryGetCalibrationExpiryDateForValidation( _
    ws, expiryHeaderCell, valueCell, expiryDate, rejectReason) Then

    Select Case rejectReason
        Case ceRejectNoDateSemantic, ceRejectParseFailed, ceRejectYearOutOfWindow
            If LooksLikeIsoPrefixedDateText(SafeRecordCalibrationCellText(valueCell)) Then
                RegisterCalibrationExpiryReject suspectRegistry, rejectReason, valueCell
            End If
        Case Else
            ' ceRejectNoEquipmentName：按 CONTEXT.md L22 该行本就不参与校准判断，
            ' 与普通数字、称重次数同口径维持静默。
            ' ceRejectInvalidInput：调用点已过滤，留空分支防御。
    End Select
    Exit Sub
End If
```

`LooksLikeIsoPrefixedDateText` 前缀闸门保留不动：它挡的是「空值、纯数字、无四位年起手」
这三类噪声，与本次分流正交。

## 二、P1：年份越窗改为独立且为真的文案

第一轮 `plan.md:162-163` 明确要「拦得住，且看得见」，这个闭环保留；只把陈述改对。
汇总段（`:5755-5766`）改为按固定原因顺序输出至多两条提示行，均 severity 1（警告、非阻断）：

| 原因 | 文案（均经 `U()` 编码，口径参照 `ValidateSingleDate` 的年份越界提示） |
|---|---|
| 解析失败类 | 有效期列有 N 处填写起手是四位年、但整体无法解析为日期；这些设备未参与校准有效期判断，请人工确认。（**文案不变**） |
| 年份越窗类 | 有效期列有 N 处填写的年份超出 {PROOF_MIN_YEAR}–{PROOF_MAX_YEAR} 判定窗；这些设备未参与校准有效期判断，请人工确认。 |

年份上下界用 `CStr(PROOF_MIN_YEAR)`/`CStr(PROOF_MAX_YEAR)` 拼接，不写字面量——
文案里出现第三处窗口引用，正是 P2 单源化的理由。

## 三、P2：随 P0/P1 落地必须一并处理的三项

1. **年份窗谓词单源化。** `Year(x) < PROOF_MIN_YEAR Or Year(x) > PROOF_MAX_YEAR` 现有两处
   （`:6466-6467`、`:8153-8154`），二节的文案是第三处引用。提取
   `Private Function IsYearInProofWindow(ByVal candidate As Date) As Boolean`，两处改为调用。
   行为中性。
2. **结果表扫描序言提取。** 五节的新断言要读结果表的**内容列**，若再写一份
   「WorksheetExists / G 列 End(xlUp) / 行 5 起循环」就是第四份拷贝。提取
   `Private Function TryGetProofreadingScanBounds(wb, ByRef ws, ByRef lastRow) As Boolean`，
   `CountProofreadingErrors`（`:5204-5209`）、`ProofreadingResultLevelAtLocation`
   （`:5238-5243`）、`CountMileageProofreadingIssues`（`:5261-5266`）三处改用它；
   新增 `ProofreadingResultDetailAtLocation` 读内容列。行为中性。
3. **`datePrecision` 具名常量。** 新增 `PROOF_DATE_PRECISION_MONTH As Long = 2` 与
   `PROOF_DATE_PRECISION_DAY As Long = 3`，替换 `:6604`（`= 2` 判断）与
   `:8142-8148`（四条分支赋值）的字面量。行为中性。

`suspectedDateLocation` 的命名失当（实为至多 5 个地址的逗号列表，`:6057-6061`）随
一节的登记簿重构消失，无需单独改名。

`:6022` 的注释示例同步修正：删掉 `2026/8`（`TryParseNumericYearMonth` 的正则
`^[ ]*([0-9]{4})[-/]([0-9]{1,2})[ ]*$`（`:8241`）命中它 → 2026-08-31、precision 2，
永远进不了疑似路径），并按分流后的语义重写——`2026-13-45` 属解析失败类，
`9999-08-19` 属年份越窗类。

## 四、P2：`fix-report.md` 三处准确性修正

1. **§七 行尾/BOM 行**补 `fix-probes.bas` 的 BOM 事实：该文件首字节为 `41 74 74`（无 BOM），
   与同段点名计数其 153 个 CRLF 的口径不一致；同目录 `review-probes.bas` 为 `ef bb bf`。
   同时注明 HEAD 即无 BOM、非本轮回归，以及第一轮 `plan.md:305` 的
   「探针 `.bas` 保持 UTF-8 BOM」在该文件上未满足。
2. **§一 `writtenSerial` 理由改述**：`fields(2) = WrittenDate`（`:1498`）源自
   `result("NewDate")`（`:504`，计量系统查询结果），受 `CONTEXT.md`「更新后有效性判断」
   约束；`modDeviceExpiryRefresh.bas` 全文不含 2000/2099 年份闸门。
   「台账侧不加年份闸门」的结论仍由 `:1247` 的 `Int(cellSerial) = Int(writtenSerial)` 成立，
   只改理由表述。
3. **§二补披露**设备名闸门重叠（第一轮只披露了年份窗重叠），并记录本轮已修。

## 五、P3：测试缺口

**新增夹具行**（`modEmissionReportCore.bas` 的 `:4583-4590` 区）。表头在第 3 行、
`RECORD_CALIBRATION_SCAN_DOWN_ROWS = 40`、`sectionEndRow` 由 UsedRange/可打印区推出
（`FindRecordCalibrationSectionEndRow`，不按某列 `End(xlUp)`），故第 7、8 行确在扫描窗内，
且 B8 留空不会截断区段。

| 行 | 内容 | 期望（改动后） | 改动前 |
|---|---|---|---|
| C5 | `2026-13-45`，B5 有设备名 | 警告，文案为「无法解析」 | 同（**结论不变**） |
| C6 | 数字 `3`，B6 有设备名 | 无结果行 | 同（**结论不变**） |
| **C7** | `9999-08-19`，B7 有设备名 | 警告，文案为「年份超出判定窗」 | 警告，文案为「无法解析」（**红**） |
| **C8** | `2026-08-19`，**B8 留空** | 无结果行 | 警告，文案为「无法解析」（**红**） |

C8 是本轮红→绿的核心用例，C7 钉住二节的新文案。断言用
`ProofreadingResultLevelAtLocation` + 新增的 `ProofreadingResultDetailAtLocation`。

**补 Spec (a) 第 2 项**（`modReportPackageSelfTest.bas`，紧随 `:504-508` 的
`"2023-01-01"` 断言）：

```vba
AssertTrue modEmissionReportCore.TryParseCalibrationExpiryValue( _
    "2026-08-19", calibrationExpiryDate), _
    "The ISO text date must keep its existing meaning."
AssertEqual "2026-08-19", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
    "The ISO text date must keep its exact value."
```

定性修正（须写入 fix-report）：第一轮 `plan.md:133` 原文是「**回归不变**：`"2026-08-19"`、
`"2023-01-01"` 及既有 R2–R8 全部用例结论不变」，是一句「结论不变」，并未明写要新增断言；
`"2023-01-01"` 已钉住同一条 ISO 正则 / precision 3 分支。因此这更应归为
**fix-report 准确性问题**——§一 声称「`"2026-08-19"`…结论不变」而无断言支撑——
而非规格实现缺口。补上断言使该声明有据。

**§七 两日连跑**：不改系统日期（对宿主有副作用）。改用更强且可复现的等价手段——
在两个门禁脚本的核对段增加静态断言：**入库 JSON 全文不得出现四位年加两段两位数的
绝对日期形态**，与既有的「同日连跑 SHA-256 一致」并列。这直接证明了「不随运行日漂移」
这个被验证的性质，而两日连跑只是它的一个必要条件。此替代须在 fix-report 中作为
与第一轮 `plan.md:307` 字面要求的偏差如实记录。

## 待决事项（需用户决策，本轮按规格默认处理）

**「有效期已填但设备名为空」是否应当另出提示？**

一节把这类行改为静默，依据是 `CONTEXT.md` L22——这类行本就不参与校准判断。
但填了有效期却漏填设备名，客观上是很常见的录入遗漏，暴露它有实际价值。

- 本轮默认：**按规格维持静默**。暴露它属于新需求，不在第一轮 `plan.md` 规格内，
  需要先补术语与规格，不在修复轮里静默造功能。
- 若确认要暴露：应作为**独立一条**提示（文案如「有效期已填但同行设备名为空」），
  并先经 `/domain-modeling` 把该概念补入 `CONTEXT.md`。届时登记簿结构已就绪，
  只需新增一个原因码，不增参数。

**术语补录时机。** `CONTEXT.md` 与 `docs/agents/domain.md` 全文无「疑似」（grep 零命中）。
本轮改动后用户可见概念实为两个：「疑似日期未能解析」与「有效期年份超窗」。
按 `docs/agents/domain.md` L44-46，应交 `/domain-modeling` 补录，不在本轮静默造词。
建议本轮只落代码，术语单独一轮提交。

## 本轮不做（如实记录理由）

**`EvaluateCalibrationExpiryCell` 余下的数据泥团。** 一节把参数从 18 降到 17
（`ScanCalibrationDatesFromHeader` 20 → 19），但 `dateCount`/`expiredCount`、
`reportName`/`reportNumber`、`wsResult`/`outputRow`/`issueLog`/`issueCount` 这几组泥团仍在。
彻底归并需要引入扫描上下文 UDT 或类模块，横跨 3 个签名与 5 个调用点，且会碰到
第一轮之前就存在的 `dateCount`/`expiredCount` 口径。这是独立重构轮的工作量，
不与行为修复同轮——同轮混入会让「先红后绿」的因果链读不出来。方向已一致（参数在减少）。

**`ExtractDatesFromText` 不下沉年份窗。** 沿用第一轮判断（`fix-report.md` §一）：
该函数同时服务 `TryParseDateValue` → `ReadDateFromAddress` →
`TryGetReportTestEndForCalibration` 的取校准基准日链路，经核验共 7 个调用点
（`:6417`、`:6709`、`:7304`、`:7842`、`:7911`、`:8021`、`:8137`），改动越出范围。

## 先红后绿（须实测并如实记录）

| 轮次 | 做法 | 期望实测结论 |
|---|---|---|
| 红 1 | 先只加 C8 夹具行（B8 空 + C8 `2026-08-19`），不改分流 | `FAIL`：C8 出现警告行，文案为「无法解析」 |
| 红 2 | 先只加 C7 夹具行（`9999-08-19`），不改文案 | `FAIL`：C7 文案为「无法解析」而非「年份超出判定窗」 |
| 绿 | 一至三节落地 | 两项 `PASS`，C5/C6 结论不变，13 项期望全满足，退出码 0 |

## 交付前须实测并如实记录

- `RunReportProofreadingCacheSelfTests`（C5–C8 所在）、`RunReportPackageSeamSelfTests`、
  `RunDeviceExpiryRefreshSelfTests`、`RunDeviceRefreshWorkflowSelfTests` 及余下自测全 PASS
  （第一轮共 10 项，本轮不得减少）
- `run-review.ps1`、`run-review-fix-checks.ps1` 各在全新 Excel 实例重跑：13 项期望全满足、
  退出码 0、`dialogs.log` 为空
- 新增的「JSON 不含绝对日期」静态断言实测通过；两个 JSON 同日连跑 SHA-256 一致
- `python tools/build_bridge_script_module.py --check` 一致（应仍为 74963 字节、
  SHA-1 `b4f99633…`——本轮不碰桥接）
- `git diff --check` 无告警；`.bas` 保持纯 CRLF（0 裸 LF）；`.ps1` 与
  `review-probes.bas` 保持 UTF-8 BOM；`fix-probes.bas` 的无 BOM 状态如实记录而非静默
- 两个结果 JSON 尾字节 `0A`、纯 LF、BOM 完好
- `TryGetCalibrationExpiryDateForValidation` 的 10 个既有调用点逐一确认未改动且结论不变
  （**2026-09-19 第三轮勘误**：原写「12 个」，口径与本文 §一.2 的勘误一致）

实现完成后视为待 Codex Review，不声称已通过。
