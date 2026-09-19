# 2026-09-18 审查修复报告

- 对应计划：`.scratch/code-review-2026-09-18/plan.md`（第一轮）、`plan-round2.md`（第二轮，见 §十）
- 对应审查：`.scratch/code-review-2026-09-18/review.md`（提交 `12c94e5` 双轴审查，含本轮勘误）、`review-fixes.md`（第二轮复审 15 项）
- 修复原则：仅按裁定执行最小修复；既有功能行为不改，行为变更只限「收紧年份窗」与「新增提示行」
- 验证：`fix-results-2026-09-17.json`、`review-results.json`（各 13 项期望全满足，退出码 0）

## 一、P0：校准有效期年份窗上界（本轮唯一可达缺陷）

### 改动

`modEmissionReportCore.bas`：

- 新增 `Private Const PROOF_MAX_YEAR As Long = 2099`，与 `PROOF_MIN_YEAR` 并列；
  另新增 `PROOF_SUSPECTED_DATE_MAX_LOCATIONS`（提示行地址上限，见第二节）。
- `TryGetCalibrationExpiryDateForValidation` 的年份闸门补上界
  （原 `:6299` 只有 `Year(expiryDate) < PROOF_MIN_YEAR`）。这是 `vbDate` 主路径与
  ISO 文本路径**唯一**的汇合点——真实日期序列在 `CalibrationExpiryCellHasDateSemantic`
  与 `TryParseCalibrationExpiryValue` 里两次短路，根本不经过文本入口。
- `TryParseCalibrationExpiryText` 重构为「四条分支先解析、再统一校验年份窗」，
  使解析器对外契约一致；台账侧经 `TryParseCalibrationExpiryValue` 转发，
  由此继承同一年份窗。
- `TryParseUnambiguousTextDate` 删掉自带的 `2000..2099` 字面量窗口（上移后冗余），
  其文档注释注明窗口由唯一调用方收口。

未下沉到 `ExtractDatesFromText`：该函数同时服务 `TryParseDateValue` →
`ReadDateFromAddress` → `TryGetReportTestEndForCalibration` 的取校准基准日链路，
改动会越出本次范围（理由同 `fix-report.md` §七.3）。
台账侧 `TryReadCellDateSerial` 的 `vbDate` / 数值分支不加年份闸门，理由改述如下
（2026-09-18 第二轮审查 §四.2 的准确性修正）：
`fields(2) = WrittenDate`（`modDeviceExpiryRefresh.bas:1498`）源自 `result("NewDate")`
（`:504`），即计量系统查询返回的有效期，受 `CONTEXT.md`「更新后有效性判断」约束；
`modDeviceExpiryRefresh.bas` 全文不含 2000/2099 年份闸门，因此这里的「不加闸门」
不是「另有闸门」，而是**依赖写回侧的年份窗**。保护仍由 `TryBuildLedgerEntry:1247`
的 `Int(cellSerial) = Int(writtenSerial)` 传递过来（单元格现值必须仍等于当初写回的那天，
写回值本身已过闸门）——结论不变，理由如上。

### 先红后绿（实测）

| 轮次 | 状态 | 实测结论 |
|---|---|---|
| 红 | 年份窗回退到改动前（`RunReportPackageSeamSelfTests` 其余用例保留） | `RunReportPackageSeamSelfTests FAIL: A date serial beyond the year window (9999-08-19) must not be accepted.` |
| 绿 | 年份窗落地 | `RunReportPackageSeamSelfTests PASS`，13 项期望全满足，退出码 0 |

### 覆盖的用例

`modReportPackageSelfTest.bas` `CreateCalibrationExpiryFixture` 增补 R9/R10：

- R9：真实日期序列路径（`Value = DateSerial(9999, 8, 19)`，`NumberFormat = "yyyy-mm-dd"`）；
- R10：ISO 文本路径（`NumberFormat = "@"` + `"9999-08-19"`）。

并对解析器直调：`TryParseCalibrationExpiryValue("9999-08-19", d)` 必须 False；
防御性分支回归 `TryParseCalibrationExpiryValue("1900-05", d)` 必须 False
（改动前该文本经 `TryParseNumericYearMonth` 得到 1900-05-31）。
`"2026-08-19"`、`"2023-01-01"` 及既有 R2–R8 结论不变。

## 二、P1：疑似日期但解析失败时消除静默跳过

### 改动

仅加可观测性，**不改阻断语义、不改 `TryGetCalibrationExpiryDateForValidation` 返回值**：

- 新增 `LooksLikeIsoPrefixedDateText`：文本起手是「四位年 + 分隔符」
  （`^[ ]*[0-9]{4}[-/.][0-9]{1,2}`）即为疑似日期填写。空值、`IsNumeric` 的纯数字文本
  （`2020.09`、称重次数 `3`）与无四位年起手的文本一律维持原样静默
  （口径见 `CONTEXT.md` L22）。
- 新增 `RegisterSuspectedUnparsedDate`：计数恒增，地址只记前 5 个，避免异常大的记录单撑爆提示行。
- `EvaluateCalibrationExpiryCell` 的跳过点登记疑似日期，计数与地址经
  `ScanCalibrationDatesFromHeader` 透传到 `ScanCalibrationValidityInRecordSection`；
  扫描结束按既有 `AddProofResult` 通道汇总**一条提示级结果**（severity 1 = 警告，
  不计入阻断：`CountProofreadingErrors` 只统计「错误」），文案口径参照
  `ValidateSingleDate` 的年份越界提示。

第一节落地后 `9999-08-19` 被年份窗挡下并同时进入本提示，形成闭环：拦得住，且看得见。

**补披露（2026-09-18 第二轮审查 §四.3）：本节与设备名闸门重叠，第一轮只披露了年份窗重叠。**
本节把 `EvaluateCalibrationExpiryCell` 的**全部** `False` 出口合并成一句「起手是四位年、
但整体无法解析为日期」，而其中两类出口的语义并非如此：

- **行内无设备名**（`CalibrationExpiryRowHasEquipmentName` 返回 False）：按 `CONTEXT.md` L22
  该行本就不参与校准判断，值本身完全可解析——提示文案对该格为假；放大场景：有效期列左侧
  没有可识别名称表头（如记录单写「器具名称」，或名称列在有效期列右侧）时，该列**每一个
  可正常解析的日期**都会被登记，输出 `COUNT=N` 条假警告；
- **年份越窗**：解析成功、只是年份超出判定窗，文案前半句同样为假。

本节第一轮的登记簿结构把这两类与「真的解析不了」混在一个桶里，文案只能二选一、必有一类为假。
**本轮（第二轮）已按拒绝原因分流修复**，见下文 §十。

### 先红后绿（实测）

| 轮次 | 状态 | 实测结论 |
|---|---|---|
| 红 | 跳过点不登记疑似日期（年份窗已落地） | `RunDeviceRefreshWorkflowSelfTests FAIL: 疑似日期未能解析的填写必须出提示行（非阻断），当前结果表：`（级别列为空 = 无该行） |
| 绿 | 登记与汇总落地 | `RunDeviceRefreshWorkflowSelfTests PASS`，13 项期望全满足，退出码 0 |

### 覆盖的用例

`RunDeviceRefreshWorkflowSelfTests`（`modEmissionReportCore.bas`，同模块可直接驱动完整校对入口）
夹具增补 C5 = `"2026-13-45"`（起手四位年、整体非法，同行 B5 有设备名）与
C6 = `3`（称重次数），断言：

1. 结果表中 `新记录单!C5` 所在行的级别为**警告**（提示级、非阻断）；
2. 结果表中不含 `新记录单!C6` 的结果行（纯数字维持静默）；
3. 内容未再修改时下一轮必须**沿用最近一次校对结果**（若提示被当成阻断，
   `IsReportProofreadingRequired` 会因 `CountProofreadingErrors > 0` 重跑而不是复用缓存）。

新增自测辅助 `ProofreadingResultLevelAtLocation`（读结果表 E/G 列）。

## 三、P2：取日期首/末不一致显式化

**不统一行为**（统一会动到取校准基准日链路，越界），改为把差异锁死：

- `TryParseCalibrationExpiryText` 取最后一个匹配（有效期列同一格多日期时以最晚一个为准）；
  `TryParseDateValue` 取第一个（报告日期链路以最先出现的为准）。两处各加注释写明取法与理由，
  并注明「不要顺手统一」。
- 各补一条自测，固定文本 `2026-08-19 2029-08-18`：
  有效期入口断言 `2029-08-18`（`modReportPackageSelfTest.bas`），
  `TryParseDateValue` 断言 `2026-08-19`（`modEmissionReportCore.bas`，同模块直调私有函数）。

## 四、P2：`isYearMonthOnly` 归并到既有 `datePrecision`

- `TryParseCalibrationExpiryText` 出参由 `isYearMonthOnly As Boolean` 改为
  `datePrecision As Long`（沿用本模块既有口径：2=月、3=日）。
- `TryParseCalibrationExpiryValue` 的 `If isYearMonthOnly Then` 改为 `If textDatePrecision = 2 Then`，
  月末换算逻辑不变。
- `CalibrationExpiryCellHasDateSemantic` 侧丢弃的出参改用 `Dim ignoredPrecision As Long`
  并注明「本函数只关心有无日期语义，不关心精度」。

纯重构：改完既有用例原样通过（10 项 VBA 自测全 PASS）。

## 五、P2：门禁与入库文件整洁项

### 5.1 恢复结果 JSON 结尾换行

`run-review.ps1` 与 `run-review-fix-checks.ps1` 的 `[IO.File]::WriteAllText` 补写结尾 LF
（显式用 `"`n"`，不用 `[Environment]::NewLine`）。实测两个 JSON 尾字节由 `5D` 恢复为 `0A`，
且全文件纯 LF + UTF-8 BOM。

### 5.2 入库 JSON 不再随运行日漂移

`fix-probes.bas`（`.scratch/review-fixes-round2-2026-09-16/`，`run-review-fix-checks.ps1`
复用的探针）的 `FixReopenExpiry` 结果字段改为相对断言形式
`writtenCell==reopenedCell=True;reopenedQueries=0`，绝对日期放在 `|` 之后；
`run-review-fix-checks.ps1` 只把 `|` 之前的部分登记进 JSON，绝对日期只打屏。
期望片段同步改为相对形式（该期望片段实际登记在 `run-review-fix-checks.ps1` 的
`$expectedFragments`，不在 `assert-expectations.ps1`——计划 §5.2 的文件归属有偏差，按实际位置修改）。

实测：连跑两次两个门禁，`fix-results-2026-09-17.json` 与 `review-results.json`
两次运行的 SHA-256 完全相同（`identical=True`）。

### 5.3 数值闸门重复：只改文档

`:6319` 的 `IsNumeric(candidateCell.Value2)` 与文本入口的 `IsNumeric(sourceText)`
继续并存，`fix-report.md` §七.1 的措辞已修正为「两处闸门语义对齐，但作用在不同类型上，
不是同一表达式」。

### 5.4 区域无关声明的作用域

`fix-report.md` §七.2 已限定作用域为 `TryParseUnambiguousTextDate`，
并补注入口 `IsNumeric` 闸门仍区域相关、入口那次 `CDate` 作用于集合内的真 `Date`（恒等转换）。

## 六、审查报告勘误

`review.md` 已按计划 §六补「勘误（2026-09-18 修复轮重判）」一节，并在文首加指向该节的说明；
四处结论（§Spec「P1 仍可复现」、§Spec (a)、§本轮独立核实 第 1 条、§Standards「细节」条）
连同附注的 §Spec (c) 一并重判。原文保留在上便于对照。

## 七、交付前实测记录（2026-09-18 本轮）

| 项 | 命令 | 结果 |
|---|---|---|
| 门禁 1 | `run-review-fix-checks.ps1` | 13 项期望全满足，退出码 0，`dialogs.log` 为空 |
| 门禁 2 | `run-review.ps1` | 13 项期望全满足，退出码 0，`dialogs.log` 为空 |
| 探针 1 口径不变 | 同上 | `parsed1_2=False;parsed3=False;parsed2023=True;parsed9_17_2020=True;date9_17_2020=2020-09-17;parsed2020_09=True;date2020_09=2020-09-30;parsed3_4_2020=False;parsed2020_09dot=False` |
| 探针 2 口径不变 | 同上 | `isNull=False;cstrThrowsError94=False` |
| 桥接模块一致性 | `python tools/build_bridge_script_module.py --check` | 一致（74963 字节，SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`，与修复前相同） |
| 空白告警 | `git diff --check` | 无告警 |
| 行尾/BOM | 逐字节复核 | `.bas` 纯 CRLF（`modEmissionReportCore.bas` 19428 / `modReportPackageSelfTest.bas` 855 / `fix-probes.bas` 153 个 CRLF，0 个裸 LF）；三个 `.ps1` 与 `review-probes.bas` 保持 UTF-8 BOM；两个结果 JSON 纯 LF + BOM + 结尾 `0A` |
| 行尾/BOM 的补记 | 逐字节复核（2026-09-18 第二轮 §四.1） | 上格「探针 `.bas` 保持 UTF-8 BOM」准确但不完整：同格点名计数其 153 个 CRLF 的 `fix-probes.bas`（`.scratch/review-fixes-round2-2026-09-16/`，本轮被改）**首字节为 `41 74 74`，无 BOM**，与同格口径不一致；同目录 `review-probes.bas` 为 `ef bb bf`。该文件 HEAD 即无 BOM、非本轮回归，内容为有效 UTF-8；第一轮 `plan.md:305` 的「探针 `.bas` 保持 UTF-8 BOM」在该文件上未满足，此处如实补记。 |
| 入库文件稳定性 | 两个门禁各连跑两次 | 两个 JSON 两次 SHA-256 相同 |

10 项 VBA 自测全 PASS：`RunDeviceExpiryRefreshSelfTests`、`RunDeviceRefreshWorkflowSelfTests`、
`RunReportProofreadingCacheSelfTests`、`RunQueryCredentialSecuritySelfTests`、
`RunAdapterControlledTests`、`RunBudgetControlledTests`、`RunAdapterInfoTests`、
`RunEmbeddedBridgeScriptSelfTests`、`RunCalibrationBridgeProcessSelfTests`、
`RunReportPackageSeamSelfTests`。

说明：本轮首跑曾因宿主沙箱限制 Excel 写临时文件而报
「内存或磁盘空间不足，Microsoft Excel 无法再次打开或保存任何文档」（13 项全无结果）。
放宽文件访问后同一命令直接通过，属环境问题，与代码无关；此处如实记录。

## 八、与计划的偏差（如实记录）

1. **计划 §5.2 的文件归属**：期望片段登记在 `run-review-fix-checks.ps1`，不在
   `assert-expectations.ps1`；`FixReopenExpiry` 的结果字段由探针
   `.scratch/review-fixes-round2-2026-09-16/fix-probes.bas` 生成，因此该探针也在改动之列
   （计划执行表第 7 行未列出）。`assert-expectations.ps1` 本次未改。
2. **计划的执行顺序**：第 5、6 项（取日期注释、`datePrecision` 归并）与第 3 项同处
   `TryParseCalibrationExpiryText`，为减少同函数反复改写，一并落地；两者均为无行为变更，
   改完既有用例原样通过。
3. **年份窗上移**：`TryParseUnambiguousTextDate` 的自带窗口按计划「上移」后即为冗余，
   故删除而非保留字面量；`PROOF_MAX_YEAR` 常量因此只出现在年份闸门与文本入口两处。

## 九、状态

第一轮（§一–§八）实现完成并实测通过，视为**待 Codex Review**，不声称已通过审查。

## 十、2026-09-18 第二轮审查修复（`plan-round2.md`）

对应复审：`review-fixes.md`（15 项，14 项成立）。本节记录第二轮落地内容、先红后绿实测证据、
与计划的偏差，以及交付前实测清单。

### 10.1 落地内容

`modEmissionReportCore.bas`：

- **P0 按拒绝原因分流（§一）**：新增 `Public Enum CalibrationExpiryRejectReason`
  （`ceRejectNone/InvalidInput/NoDateSemantic/NoEquipmentName/ParseFailed/YearOutOfWindow`）；
  `TryGetCalibrationExpiryDateForValidation` 增 `Optional ByRef rejectReason`，每个 `Exit Function`
  之前置原因、成功路径置 `ceRejectNone`。该函数另有 **10 个调用点**（`modDeviceExpiryRefresh.bas:700`
  /`:2577`/`:3059` 三处生产、`modReportPackageSelfTest.bas:406/414/420/429/437/443/451`
  七处断言）全部不关心原因，因 `Optional` 而**一字未改**（`modDeviceExpiryRefresh.bas` 本轮
  `git diff` 为空，可逐字复核）。（**2026-09-19 勘误**：原文写「12 个调用点…`:461`/`:467`
  九处断言」——那两行在 HEAD=`12c94e5` 上是 `TryParseCalibrationExpiryValue` 的调用、属另一个
  函数，在当前树上则是本轮新增的 R9/R10 断言；计数与 §10.5 同步改为 10 个。）
- **两个透传参数合并为登记簿（§一.3）**：`suspectedDateCount` + `suspectedDateLocation` 由
  `suspectRegistry`（key = 原因码，value = `Dictionary("Count" -> Long, "Locations" -> String)`）取代；
  `EvaluateCalibrationExpiryCell` 18 → 17 参，`ScanCalibrationDatesFromHeader` 20 → 19 参，
  4 个调用点同步。`RegisterSuspectedUnparsedDate` → `RegisterCalibrationExpiryReject`，
  地址上限 `PROOF_SUSPECTED_DATE_MAX_LOCATIONS = 5` 按原因分别计。
- **P1 年份越窗独立文案（§二）**：汇总段按固定原因顺序输出至多两条 severity 1 提示行；
  年份文案的上下界用 `CStr(PROOF_MIN_YEAR)`/`CStr(PROOF_MAX_YEAR)` 拼接。
- **P2 年份窗谓词单源化（§三.1）**：新增 `IsYearInProofWindow`，年份闸门与
  `TryParseCalibrationExpiryText` 改为调用。
- **P2 结果表扫描序言提取（§三.2）**：新增 `TryGetProofreadingScanBounds`，
  `CountProofreadingErrors`、`ProofreadingResultLevelAtLocation`、`CountMileageProofreadingIssues`
  三处改用；新增 `ProofreadingResultDetailAtLocation`。
- **P2 `datePrecision` 具名常量（§三.3）**：新增 `PROOF_DATE_PRECISION_MONTH/DAY`，
  替换 `TryParseCalibrationExpiryValue` 的 `= 2` 判断与 `TryParseDateValue` 四处字面量赋值。
- **P2 注释示例修正（§三）**：`LooksLikeIsoPrefixedDateText` 的注释删掉 `2026/8`
  （`TryParseNumericYearMonth` 会命中它 → 2026-08-31、precision 2，永远进不了疑似路径），
  并按分流语义重写：`2026-13-45` 属解析失败类、`9999-08-19` 属年份越窗类。

`modReportPackageSelfTest.bas`：紧随既有 `"2023-01-01"` 断言补一对 `"2026-08-19"` 断言
（Spec (a) 第 2 项），使第一轮「结论不变」的声明有断言支撑。

两个门禁脚本：核对段增加「入库 JSON 全文不得出现绝对日期」的静态断言（§五，替代两日连跑），
详见 10.4 偏差 5。

### 10.2 先红后绿（实测，逐条为终端原文）

| 轮次 | 状态（临时） | 实测输出 |
|---|---|---|
| 红 2 | 分流回退为第一轮行为：所有 `False` 出口登记进同一个桶，文案只有「无法解析」 | `RunDeviceRefreshWorkflowSelfTests FAIL: …年份超窗的提示必须陈述年份超出判定窗，不得陈述无法解析（对该格为假），当前内容：有效期列有3处填写起手是四位年、但整体无法解析为日期；这些设备未参与校准有效期判断，请人工确认。` |
| 红 1 | 同上（红轮探针保留），并把 C7 文案断言临时换成修复前的「无法解析」期望，使运行走到 C8 断言 | `RunDeviceRefreshWorkflowSelfTests FAIL: …无设备名的行本就不参与校准判断（CONTEXT.md L22），不得报无法解析，当前结果表：警告` |
| 绿 | 分流与两条文案落地、红轮探针删除 | `RESULT: all 13 expectations satisfied`，退出码 0（两个门禁均同） |

红 2 的实测值 `COUNT=3` 正是缺陷的直接证据：C5（真的解析不了）、C7（年份越窗）、C8（无设备名、
日期完全可解析）三格被混成一句「整体无法解析为日期」。

### 10.3 覆盖的用例（§五）

夹具（`RunDeviceRefreshWorkflowSelfTests`）新增两行，C7/C8 均在扫描窗内：

- **C7** `A7="DEV-YEAROUT"`、`B7=底盘测功机`、`C7` 填 `9999-08-19`：解析成功但年份越窗 →
  必须出**警告**级提示行，且 H 列文案含「年份超出{min}–{max}判定窗」；
- **C8** `A8="DEV-NO-NAME"`、`B8` 留空、`C8` 为真实日期 `2026-08-19`（`yyyy-mm-dd`）：
  日期完全可解析、仅因行内无设备名被跳过 → **不得出任何结果行**（`CONTEXT.md` L22）。

断言读结果表用 `ProofreadingResultLevelAtLocation`（G 列级别）+ `ProofreadingResultDetailAtLocation`
（**H 列**文案）。

### 10.4 与计划的偏差（如实记录）

1. **「解析失败类」两个原因必须合并成一条提示行。** 计划 §一.4 的 `Select Case` 把
   `ceRejectNoDateSemantic`、`ceRejectParseFailed`、`ceRejectYearOutOfWindow` 三类都登记，
   但 §二 只给了两条文案（解析失败类、年份越窗类）。若按「一原因一行」实现，
   `ceRejectNoDateSemantic` 将**没有任何文案**——C5 的提示行会静默消失。红轮首跑即实测到这一点
   （`疑似日期未能解析的填写必须出提示行（非阻断），当前结果表：` 为空），故汇总按
   `Array(ceRejectNoDateSemantic, ceRejectParseFailed)` 合并计数与地址，行内地址仍以
   `PROOF_SUSPECTED_DATE_MAX_LOCATIONS` 为显示上限。
2. **年份越窗类不再过文本前缀闸门。** 计划 §一.4 字面把三类都放在
   `If LooksLikeIsoPrefixedDateText(...)` 之内。实测：该闸门读 `.Text`，而**列宽不足时日期单元格的
   `.Text` 退化为 `"####"`**（本轮夹具 C8 实测 `C8.Text=[#######]`）——年份越窗的值已经通过日期
   语义闸门（解析成功），按定义就是在写日期，用显示文本再判一次会让这类填写静默消失，
   正是 §一要消灭的「静默跳过」。故年份越窗类直接登记，其余两类保留闸门。
   影响范围仅限「列宽不足」这一种显示状态；噪音防护（空值、纯数字、无四位年起手）不变。
3. **夹具列宽按真实记录单设置（`Columns("C").ColumnWidth = 20`）。** 上一条的同一实测显示：
   默认列宽下 C8 的 `.Text` 是 `"#######"`，红轮探针因此登记不到 C8，C8 断言会变成**空断言**
   （修复前后都通过）。夹具必须让日期看得见，否则用例因布局而非因逻辑失效。这是夹具改动，
   不改生产行为。
4. **自测读取器改按地址段比对、并读 H 列。** 原实现按子串包含匹配「位置」列：
   合并行的位置是 `新记录单!C5,C8`，子串 `新记录单!C8` **不命中**——C8 断言曾因此在红轮
   假通过（实测：红轮探针下 `RunDeviceRefreshWorkflowSelfTests PASS`）。改为按逗号切分、
   逐段去表名前缀后整段相等比对（`ProofreadingLocationCoversCell`），既避免 `C8` 误命中 `C80`，
   也避免漏判列表中的地址。文案列同理：H 列（校对结果与建议）才是分流结论，F 列是
   `COUNT=n`；读 F 列时 C7 文案断言曾以「当前内容：COUNT=1」失败（实测）。
5. **§五「两日连跑」的等价替代 + 例外名单。** 按计划不改系统日期，改为静态断言「入库 JSON
   全文不得出现四位年加两段两位数的绝对日期形态」。实测 `review-results.json` 里有两处
   **合法的固定夹具值**：`date9_17_2020=2020-09-17`（输入 `"9/17/2020"`）与
   `date2020_09=2020-09-30`（输入 `"2020-09"` 的月末）——它们是常量输入的确定性输出，
   不随运行日变化。故断言按字段名排除这两条，其余任何绝对日期（尤其是「今天 + 1 年」的写回值）
   一律判失败；`FixReopenExpiry` 的绝对日期本就在 `|` 之后、只打屏不入库。此替代与第一轮
   `plan.md:307` 字面要求的偏差已在本文档记录。
6. **待决事项按计划默认处理**：「有效期已填但设备名为空」**维持静默**（`CONTEXT.md` L22 该类行
   本就不参与校准判断），本轮不新增提示行、不新增术语；登记簿结构已就绪，日后若确认要暴露，
   只需新增一个原因码，不增参数。

### 10.5 交付前实测清单（2026-09-18 第二轮）

| 项 | 命令 | 结果 |
|---|---|---|
| 门禁 1 | `run-review-fix-checks.ps1` | 13 项期望全满足，退出码 0 |
| 门禁 2 | `run-review.ps1` | 13 项期望全满足，退出码 0 |
| 弹窗日志 | 两门禁同跑 | `dialogs.log` 未生成（无任何意外弹窗） |
| 10 项 VBA 自测 | 两门禁同跑 | 全 `PASS`（含 `RunDeviceRefreshWorkflowSelfTests`、`RunReportPackageSeamSelfTests`） |
| 桥接模块一致性 | `python tools/build_bridge_script_module.py --check` | 一致（74963 字节，SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`） |
| 空白告警 | `git diff --check` | 无告警 |
| 行尾/BOM | 逐字节复核 | `modEmissionReportCore.bas` 纯 CRLF（0 裸 LF，19738 个 CRLF，776023 字节）；`run-review.ps1`/`run-review-fix-checks.ps1` 保持 UTF-8 BOM（本轮编辑曾一度剥掉 BOM，已按 HEAD 的 `ef bb bf` 复原并在复原后的树上重跑两个门禁）；两个结果 JSON 纯 LF + BOM + 结尾 `0A` |
| 行尾/BOM 的补记 | 逐字节复核（2026-09-19 第三轮） | 上格只点名了 `modEmissionReportCore.bas`，本轮同样被改的 `modReportPackageSelfTest.bas` 未记：实测 **863 个 CRLF、0 裸 LF、无 BOM**，性质成立，此处补记。`plan-round2.md:274` 的「`.bas` 保持纯 CRLF（0 裸 LF）」对本轮所有被改 `.bas` 生效，上格记录不完整。 |
| 既有裸 LF 文件 | 逐字节复核 | `clsReportProofreadChangeTracker.cls`（17）与 `modQueryCredentialLocal.bas`（37）含裸 LF，**本轮未改、非本轮引入**，`git status` 中未列出 |
| 结果 JSON 无漂移 | `git diff` | 两个 JSON 的差异只有第一轮的预期改动（相对断言、结尾 LF），无运行日痕迹 |
| 同日连跑 SHA-256 | 两个门禁各再跑一次，前后比对 | `fix-results-2026-09-17.json` `33a3b6b8f56c23e2…9938b5`、`review-results.json` `b452071a66f19e5d…368fec` 两次完全相同（`identical=True`） |
| 10 个既有调用点未变 | `git diff --stat` / 逐点复核 | `modDeviceExpiryRefresh.bas` **无差异**（`:700`/`:2577`/`:3059` 三处生产调用点逐字未改）；`modReportPackageSelfTest.bas` 的 `:406/414/420/429/437/443/451` 七处断言调用点与 HEAD 逐字节一致（`400-457` 行整段比对无差异），该文件差异只有新增断言（R9/R10 落在 `:461`/`:467`，`"2026-08-19"` 一对落在 `:512-516`）。（**2026-09-19 勘误**：原文写「12 个…`:461/:467` 九处断言调用点逐字未改」——这两行在 HEAD 上是 `TryParseCalibrationExpiryValue` 的调用，在当前树上则是本轮**新增**的断言，两种读法下都不成立；实质结论不变。） |
| 审查用 diff 快照 | 重新生成 `_core.diff.utf8.txt` / `_selftest.diff.utf8.txt` / `_scratch.diff.utf8.txt` | 三份快照按原口径（无 BOM、纯 CRLF、结尾 `0A`）重新生成为**当前树**的 `git diff`；旧快照停留在第二轮落地前，已作废 |

### 10.6 状态

第二轮实现完成并实测（先红后绿），视为**待 Codex Review**，不声称已通过审查。
术语补录（「疑似日期未能解析」「有效期年份超窗」）按计划仍留待 `/domain-modeling` 单独一轮。
