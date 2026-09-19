# 2026-09-18 修复轮代码审查（双轴）

- 审查对象：工作树未提交改动（基准 `12c94e5` = HEAD，`git diff` 工作树对比）
- 规格：`.scratch/code-review-2026-09-18/plan.md`（本轮修复计划，§一–七 为需求）
- 标准：`CONTEXT.md`（术语表，具约束力）、`docs/agents/domain.md`、`docs/agents/issue-tracker.md`、`docs/adr/0001-report-package-execution-seam.md`；无 `CODING_STANDARDS.md`/`CONTRIBUTING.md`；另加 Fowler 坏味道基线
- 方法：Standards 与 Spec 两轴并行独立审查（子代理互不污染），另由主审独立复跑门禁与逐字节核验

## 主审独立验证（不属于两轴，供判断）

1. **门禁实测**：`run-review.ps1` 与 `run-review-fix-checks.ps1` 各在全新 Excel 实例重跑，13 项期望全满足、退出码 0、弹窗日志为空；10 项 VBA 自测全 PASS（含 P0 的 `RunReportPackageSeamSelfTests` 与 P1 的 `RunDeviceRefreshWorkflowSelfTests`）。
2. **入库不漂移（5.2）**：两个结果 JSON 在真实重跑前后 SHA-256 逐字节一致（`B452071A…` / `33A3B6B8…`）；绝对日期（`2027-09-18`）只打屏、未进 JSON。
3. **字节级核验**：两个 JSON 尾字节 `0A` + 纯 LF + BOM（5.1 ✓）；三个 `.bas` CRLF 计数与 fix-report §七 所记逐项一致（19428 / 855 / 153，0 裸 LF）；`git diff --check` 无告警。
4. **桥接一致性**：`python tools/build_bridge_script_module.py --check` 一致（74963 字节，SHA-1 `b4f99633…`，与修复前相同）。
5. **关键声明抽查**：`TryParseUnambiguousTextDate` 确为单调用方（`:8147`）；`ExtractDatesFromText` 确实服务多条链路（不下沉年份窗的决策有据）；`FixReopenExpiry` 新格式生产方与消费方一致，旧格式命中均在未改动的第一轮 `.scratch/review-fixes-2026-09-16/`；`assert-expectations.ps1` 确未改动且不含该期望（§八.1 属实）；红轮引文与 diff 中断言消息逐字吻合。
6. **勘误 2 核实**：E8D 夹具（`modDeviceExpiryRefreshSelfTest.bas:1255-1292`）确实驱动 `TryReadCellDateSerial` 的 vbString 分支（`modDeviceExpiryRefresh.bas:1849-1853`）并以 `GetControlledQueryCount() = 0` 断言。

## Standards

**结论：无硬违规。** `CONTEXT.md` L22 得到遵守——非日期值维持静默，疑似日期路径只加可观测性、不改阻断语义（severity 1 = 警告 `:5395-5402`；`CountProofreadingErrors` 只统计「错误」`:5212`）。ADR-0001 单一执行缝隙未被绕过；issue-tracker 约定与本轮产物无涉。

**判断题（Fowler 基线，均为 judgement call）**

1. **重复代码** —— 结果表扫描序言第三份拷贝：新 `ProofreadingResultLevelAtLocation`（`:5238-5243`）与 `CountProofreadingErrors`（`:5204-5209`）、`CountMileageProofreadingIssues`（`:5261-5266`）同为 WorksheetExists / G 列 End(xlUp) / 行 5 起循环。
2. **数据泥团 / 过长参数表** —— `suspectedDateCount`+`suspectedDateLocation` 穿过 3 个签名、3 个调用点（`:5703`、`:5891`、`:5905`、`:5933`）；`EvaluateCalibrationExpiryCell` 达 15 参（新 `:5952-5953`）。可与既有 `dateCount`/`expiredCount` 泥团一并归并。
3. **重复代码** —— 年份窗谓词 `Year(x) < PROOF_MIN_YEAR Or Year(x) > PROOF_MAX_YEAR` 在 `:6466-6467` 与 `:8153-8154` 两处重复；共享 `IsYearInProofWindow` 可单源化。
4. **基本类型偏执** —— `datePrecision` 魔数字面量 2/3（`:6604`、`:8142-8148`）；具名常量可把「2=月、3=日」编码一次（该重构本身是对 `isYearMonthOnly` 的改进）。
5. **命名失当** —— `suspectedDateLocation` 实为逗号连接的至多 5 个地址列表（`:6057-6061`），不是单个位置。
6. **注释示例失准** —— `:6022` 把 `2026/8` 列为疑似日期例子，但 `TryParseNumericYearMonth`（`:8241`）能成功解析它，该写法永远进不了疑似路径。（主审独立复核确认。）

**代码事实性指摘（本轴最重）**：疑似日期登记条件是**复合闸门**——`TryGetCalibrationExpiryDateForValidation` 对「行内无设备名」（`:6456-6457`）与「年份越窗」（`:6466-6467`）也返回 False。行内无设备名的完全可解析日期会被登记，并得到「整体无法解析为日期」（提示文案 `:5762`、注释 `:5979-5983`）这一对该格而言不实的陈述。fix-report §二披露了年份窗重叠（且该重叠是计划有意接受的闭环），**未披露设备名重叠**。另注：远未来的计量写回（如 9999）现在扫描侧不可见，会落入同一条提示。

**fix-report 准确性**：

- `:160`「三个 `.ps1` 与 `review-probes.bas` 保持 UTF-8 BOM」准确但不完整——同段点名计数的 `fix-probes.bas`（本轮被改，`:123-126`）无 BOM，其 BOM 状态被静默略过（HEAD 即无 BOM，非本轮回归；主审核实该文件为有效 UTF-8）。
- §一「`writtenSerial` 来自已通过年份闸门的写回」不精确——`writtenSerial`（`modDeviceExpiryRefresh.bas:1239`；写回时由计量返回产生，`fields(2)`=`WrittenDate` `:1498`）受的是「更新后有效性判断」（`CONTEXT.md` L31）约束，不是单元格年份闸门；「台账侧不加年份闸门」的结论仍经 `:1247` 的 `Int` 相等成立，仅理由表述失准。

**术语**（`docs/agents/domain.md` L44-46）：新用户可见概念「疑似日期」（`:5751-5762`）未入 `CONTEXT.md`——属领域空缺，应交 `/domain-modeling` 补录，而非静默造词。

## Spec

**裁定：P0/P1/P2 核心均正确实现且有能失败的测试；3 项发现，无阻断项。**

**已追踪核实（非采信自述）**：

- **P0 年份窗**覆盖 vbDate 主路径：上界 `:6466-6467` 位于两处 vbDate 短路（`:6486-6489`、`:6576-6581`）下游——正是计划 §一要求的汇合点；文本入口在 `:8153-8154` 统一收口；`TryParseUnambiguousTextDate` 的字面量窗口删除属行为中性（单调用方 `:8147`）。
- **R9/R10** 接入能失败的断言（`modReportPackageSelfTest.bas:461-472`）：回退闸门会使 R9 经 vbDate 短路翻回 True，故该测试钉住的是汇合点本身，不只是文本路径；解析器直调断言 `:513-518`。
- **P1 保持非阻断**：severity 1 → 警告（`:5398-5399`）；`CountProofreadingErrors` 只统计「错误」（`:5212`）；缓存复用断言（`:4621-4629`）证明警告不触发 `IsReportProofreadingRequired`（`:3922`）。C6=3 的静默依赖 `IsNumeric` 闸门 `:6035`（必要——否则 `2020.09` 会命中前缀正则）。
- **5.2 相对断言**确实消除运行日漂移：日期置于 `|` 之后（`fix-probes.bas:157-166`），JSON 只登记 `|` 之前（`run-review-fix-checks.ps1:89`）；逐字节核查两个 JSON 无残留绝对日期、尾字节 `0A`、BOM 完好（5.1 ✓）。

**发现**：

1. **(c) 疑似日期登记范围宽于计划收窄口径**（本轴最重）。`:5976-5988` 对 `TryGetCalibrationExpiryDateForValidation` 的**每一种**失败都登记，包括设备名行过滤（`:6456-6457`）。无设备名行里的有效日期解析无碍、因别的原因被跳过，却得到断言「整体无法解析为日期」（`:5762-5763`）的警告——对该格为假。规格：`plan.md:150-151`「需要暴露的只有…没能解析成功的那一类」、`:160`「其余情形…维持现状静默」；计划自身的噪声论证（`:148-149`）被违反。修法建议：按「解析/语义失败」具体原因登记（如给 `TryGet` 加原因出参）。注意：仅补一次 `TryParseCalibrationExpiryValue` 复查不足以完全修复——年份越窗的值（计划有意纳入提示的闭环）复查仍会成功，同样得到不实的「无法解析」文案；原因出参才是稳解。
2. **(a) §一 验收回归用例缺失**：`plan.md:133` 的 `"2026-08-19"` 独立 ISO 文本回归断言不存在——现有覆盖只有 `"2023-01-01"`（`:504-508`）与多日期串。补一对 `AssertTrue`+`AssertEqual` 即可闭合。
3. **(a) §七 验收未完全执行**：`plan.md:307` 要求「连跑两日内容一致」，fix-record（`:130-131`、`:161`）只做了同日连跑。意图已在结构上满足（JSON 已无日期），但字面的两日验证未执行。

无未要求的范围蔓延；偏差（`assert-expectations.ps1` 文件归属、窗口删除而非保留字面量）已在 fix-report §八如实记录且判断得当。

## 摘要

- **Standards 轴**：9 项（0 硬违规 + 6 判断题 + 3 准确性指摘）；最重：疑似日期登记条件是复合闸门，无设备名行的有效日期会得到不实的「无法解析」陈述（fix-report 未披露该重叠）。
- **Spec 轴**：3 项（实现有误 1、缺失 2）；最重：登记范围宽于计划收窄口径——设备名过滤的跳过也被当作「疑似日期未能解析」上报（与 Standards 轴最重项为同一根因，两轴各自独立发现）。
