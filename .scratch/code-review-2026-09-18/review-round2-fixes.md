# 2026-09-18 第二轮修复审查（双轴）

- 审查对象：工作树未提交改动（基准 `12c94e5` = HEAD，无中间提交，`git diff` 工作树对比）
- 规格：`.scratch/code-review-2026-09-18/plan-round2.md`（本轮修复计划，§裁定分级 + §一–五 + 待决事项 + 「本轮不做」+ 先红后绿 + 交付前清单均为需求）；背景规格 `plan.md`（第一轮，已单独审过、视为基线）；实现声明 `fix-report.md` §十
- 标准：`CONTEXT.md`（术语表，具约束力）、`docs/agents/domain.md`、`docs/agents/issue-tracker.md`、`docs/adr/0001-report-package-execution-seam.md`；无 `CODING_STANDARDS.md`/`CONTRIBUTING.md`；另加 Fowler 坏味道基线
- 方法：Standards 与 Spec 两轴并行独立审查（子代理互不污染），另由主审独立复跑门禁与逐字节核验

## 主审独立验证（不属于两轴，供判断）

1. **审查基线有效性**：三份 diff 快照（`_core/_selftest/_scratch.diff.utf8.txt`）与当前树重新生成的 `git diff` 归一化比对（去 BOM、统一 LF）SHA-256 完全一致——快照即当前树，审查对象无漂移。
2. **门禁实测**：`run-review.ps1` 与 `run-review-fix-checks.ps1` 各在全新 Excel 实例重跑，13 项期望全满足、退出码 0、`dialogs.log` 未生成；10 项 VBA 自测全 PASS（含 P0 的 `RunReportPackageSeamSelfTests` 与 P0/P1 的 `RunDeviceRefreshWorkflowSelfTests`）。
3. **入库不漂移（5.2）**：两个结果 JSON 重跑前后 SHA-256 逐字节一致（`33A3B6B8…` / `B452071A…`，与 §10.5 记录吻合）；绝对日期（本轮实测 `writtenCell=2027-09-19`）只打屏、在 `|` 之后、未进 JSON；本地复跑「JSON 无绝对日期」静态断言逻辑，两文件命中数均为 0。
4. **字节级**：`modEmissionReportCore.bas` 776023 字节、纯 CRLF（与 §10.5 逐字吻合）；`modReportPackageSelfTest.bas` 863 CRLF、0 裸 LF（补上了 Spec 轴 (a)2 指出缺失的复核，该性质成立，仅 fix-report 未记录）；两个 `.ps1` 与 09-17 `review-probes.bas` 带 UTF-8 BOM；`fix-probes.bas` 无 BOM（HEAD 即无，已披露）；两个 JSON 纯 LF + BOM + 结尾 `0A`；`git diff --check` 无告警。
5. **桥接一致性**：`python tools/build_bridge_script_module.py --check` 一致（74963 字节，SHA-1 `b4f99633…`，与修复前相同）。
6. **关键声明抽查**：12 个既有调用点冻结属实（`modDeviceExpiryRefresh.bas` diff 为空，3 生产 + 9 断言逐点在位）；登记簿单点创建（`:5818`）→ 4 调用点透传 → 按原因登记 → 汇总输出，接线完整；`IsYearInProofWindow` 单源（仅 `:6767`/`:8464` 两处调用）；结果表扫描序言单源（4 个读取器全走 `TryGetProofreadingScanBounds`）；`AddValidDateToCollection` 内部有 DateSerial 往返校验，`CDate` 作用于集合内真 Date 为恒等转换，无未保护异常路径；C5（`2026-13-45`）四条分支全不命中 → `ceRejectNoDateSemantic` 桶 → 「解析失败类」文案，分桶正确；C7（General 格式写 `"9999-08-19"`，Excel 自动转日期序列）走 vbDate 主路径 → `ceRejectYearOutOfWindow` → 免前缀闸门直接登记 → 年份文案行，拒绝原因真实可达且有测试钉住。

## Standards

**结论：无硬违规。** 已逐字节核验：两个 `.bas` 纯 CRLF 无 BOM、两个 `.ps1` 带 UTF-8 BOM、两个结果 JSON 纯 LF+BOM+结尾 `0A`，均合仓库惯例；`git diff --check` 无告警。语义侧：无设备名行与纯数字维持静默、疑似日期仅出提示级（severity 1，不阻断、不进 `CountProofreadingErrors`）符合 `CONTEXT.md` L22；年份窗上界堵住 9999 序列经 L31「试验结束日期 ≤ 有效期」被判有效绕过校准的路径，与 L22/L31 不冲突；改动全部走既有校对/`AddProofResult` 通道，未形成 ADR-0001 禁止的平行出具流程；12 个既有调用点经 `Optional` 出参零改动属实。

**基线坏味道（均为判断题）**

1. **重复代码** —— `ProofreadingResultLevelAtLocation`（`:5306`）与 `ProofreadingResultDetailAtLocation`（`:5372`）扫描循环完全相同，仅读 G/H 列之差 → 提取带列参数的单一实现。
2. **重复代码** —— 绝对日期静态断言块（`$absoluteDatePattern` + scrub 循环）在 `run-review.ps1` 与 `run-review-fix-checks.ps1` 逐字重复 → 抽共享函数；scrub 名单失配时会 fail-closed，风险低。
3. **基本类型偏执** —— `suspectRegistry` 用 `Dictionary("Count"/"Locations")` 字符串键、地址逗号拼接成串，下游 `CollectCalibrationExpirySuspects`/`ProofreadingLocationCoversCell` 再 `Split`——表名含逗号会误切（仅自测辅助路径，影响小）→ 可收拢为小类型。
4. **命名失当** —— `LooksLikeIsoPrefixedDateText` 的正则同时接受 `/`、`.` 分隔符，"Iso" 名不副实 → 改名如 `LooksLikeYearPrefixedDateText`。
5. **注释过度引用标准** —— `PROOF_MAX_YEAR` 注释（`:144-148`）称「按 `CONTEXT.md` L22 这类值只能来自人工录入笔误」，L22 并无该表述 → 弱化措辞；fix-report §10.6 已把相关术语补录列入 `/domain-modeling` 待办，方向正确。

## Spec

**裁定：P0/P1/P2/P3 均按计划落地且有能失败的测试；4 项发现，无阻断项。**

**(a) 规格要求但缺失/不完整，2 条：**

1. **C5「无法解析」文案无绿态断言。** `plan-round2.md` §五 夹具表要求 C5 期望「警告，文案为『无法解析』」，实现只断言 C5 级别；§二「解析失败类」文案（「整体无法解析为日期」）在绿态无任何断言钉住，C7 仅钉年份文案——该文案回归不会被测试抓到。补一条 `ProofreadingResultDetailAtLocation(…, "C5")` 的 `InStr` 断言即可闭合。
2. **交付前清单「`.bas` 保持纯 CRLF（0 裸 LF）」复核记录不全。** fix-report §10.5 只逐字节复核了 `modEmissionReportCore.bas`，本轮同样被改的 `modReportPackageSelfTest.bas` 未记录。主审本轮已补复核：863 CRLF、0 裸 LF，性质成立——fix-report 补记一行即可。

**(b) 规格未要求的行为（蔓延），2 条，均轻度：**

1. §四 只要求就地修正 09-18 fix-report 三处；实现另在 09-17 `fix-report.md` 新增 §7 交叉索引，且该文件旧表「探针 .bas 保持 UTF-8 BOM」的不实陈述未就地更正、仅靠新增节纠正（与仓库「勘误节保留原文」惯例一致，但属计划未点名的额外改动）。
2. §五 静态断言「全文不得出现四位年加两段两位数」自加两条夹具日期例外名单，超出计划字面；已披露且属必要（否则门禁恒失败）。

**(c) §10.4 自报六项偏差逐项判定：均如实披露、未发现引入新问题。** ①「解析失败类两原因合并一条」实为计划本意（§一出口表本就把「无日期语义/整体解析失败」归为一类「真的解析不了」），属披露过度而非不足；②年份越窗免 `.Text` 前缀闸门有 C8 `.Text="#######"` 实测依据，成立且必要（否则列宽不足时整类提示静默消失）；③夹具列宽仅测试侧改动、必要；④自测读取器改地址段比对 + 读 H 列修正了红轮假通过，且 §三.2「读内容列」措辞本身失准（F 列是 `COUNT=n`，文案在 H 列）；⑤两日连跑 → 静态断言的替代已被 plan-round2 §五 明文预授权；⑥待决事项维持静默本就是计划默认处理，不算偏差。

**另核对**：枚举/登记簿/`IsYearInProofWindow`/`TryGetProofreadingScanBounds`/具名常量/注释示例修正均按 §一–三 落地；12 个既有调用点未改属实；红绿程序偏差（红 1 临时换 C7 断言）已披露。

## 摘要

- **Standards 轴**：5 项发现（0 硬违规 + 5 判断题）；最重：两处本轮新增的重复形状（结果表读取器循环、门禁脚本的绝对日期断言块），后续演化易再分叉。
- **Spec 轴**：4 项发现（缺失 2、轻度蔓延 2）；最重：C5「无法解析」文案无绿态断言——§五 夹具表明确要求的文案断言缺失，该文案回归不会被测试抓到。

**总体结论：无阻断项。** 两轴最重项均为一行级补齐（补一条断言 / 抽一个共享函数）；建议随手补 Spec (a) 两条后提交。术语补录（「疑似日期未能解析」「有效期年份超窗」）按 §10.6 留待 `/domain-modeling` 单独一轮，非本轮发现。

## 勘误（2026-09-19 第三轮核验）

1. **「主审独立验证」第 6 条与 Spec 轴「另核对」的「12 个既有调用点（3 生产 + 9 断言）逐点在位」
   不成立。** HEAD 上非扫描侧调用点实为 10 个（3 生产 + 7 断言）；`:461`/`:467` 在 HEAD 上属
   `TryParseCalibrationExpiryValue`，在当前树上是本轮新增的断言。错数源自 `plan-round2.md:81-84`，
   本报告复述而未独立核出。实质结论（既有调用点冻结）仍成立，证据见 `plan-round3.md` 二节。
2. **Standards 5 的行号 `:144-148` 应为 `:138-142`**（常量在 `:143`；`:144` 起是
   `PROOF_SUSPECTED_DATE_MAX_LOCATIONS` 的注释）。该项实质成立：L22 确无「人工录入笔误」表述。
3. **Standards 3 的失效机理错挂。** 登记簿地址来自 `valueCell.Address(False, False)`，
   永不含表名与逗号，`CollectCalibrationExpirySuspects`（`:5974`）不可能因表名误切；
   表名在 `:5943` 拼 `recordWs.Name & "!" & locationText` 时才出现，真实误切面只有
   `ProofreadingLocationCoversCell`（`:5331`）。定级「仅自测辅助路径、影响小」不变。
