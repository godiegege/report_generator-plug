# 代码审查报告（2026-09-18）

- 审查对象：提交 `12c94e5`「fix(device-expiry): 文本日期判定归一，消除区域歧义并补分支覆盖」
- 基准点：`fe0cfb9`，对比命令 `git diff fe0cfb9...HEAD`（三点和 merge-base 比较）
- 提交列表：`12c94e5` 一个提交
- 变更：10 个文件 —— `modEmissionReportCore.bas`（+225/-82 区间）、`modDeviceExpiryRefreshSelfTest.bas`、`modReportPackageSelfTest.bas`，以及 `.scratch/code-review-2026-09-17/` 下 7 个门禁与证据文件（新增 `assert-expectations.ps1`，改 `fix-report.md`、`review-probes.bas`、`run-review.ps1`、`run-review-fix-checks.ps1`、两个结果 JSON）
- 标准来源：`CONTEXT.md`（术语表，定义具约束力）、`docs/agents/domain.md`、`docs/agents/issue-tracker.md`、`docs/adr/0001-report-package-execution-seam.md`；仓库确认无 `CODING_STANDARDS.md` / `CONTRIBUTING.md`；另加 Fowler 坏味道基线
- 规格来源：`.scratch/code-review-2026-09-17/fix-report.md` §七（本轮裁定原文，本次提交的直接规格）与 §五（上一轮，已落在 `fe0cfb9`）、`.scratch/code-review-2026-09-17/review.md`（`7565b3d` 双轴审查，findings 1–7）、`.scratch/device-expiry-refresh/spec.md`（L23/L43/L94/L98/L130-131/L200）、`CONTEXT.md` L22/L25/L31

> **勘误（2026-09-18 修复轮）**：按用户确认的领域约束（计量系统不出现英文日期；
> 记录单日期统一 `xxxx-xx-xx`）重判，本文的 §Spec「P1 仍可复现」、§Spec (a)、
> §本轮独立核实 第 1 条、§Standards「细节」条四处结论已修正，摘要随之变动。
> **冲突处以文末「勘误」节为准**，处置见 `.scratch/code-review-2026-09-18/plan.md`。

## Standards

**结论：无硬违规。**

**标准清单。** 确认不存在 `CODING_STANDARDS.md` 与 `CONTRIBUTING.md`。具约束力来源为 `CONTEXT.md`、`docs/agents/domain.md`、`docs/agents/issue-tracker.md`、`docs/adr/0001-report-package-execution-seam.md`。`.gitattributes` 只把 `calibration_bridge/bridge.vbs` 与 `modCalibrationBridgeScript.bas` 钉为 `eol=crlf`，故 CRLF/BOM 规则属历史惯例而非工具强制。

**惯例保持（逐字节核对，非推断）。** 三个 `.bas` 纯 CRLF（19251 / 2275 / 811 个 CRLF，0 个裸 LF）；三个 `.ps1` 与 `review-probes.bas` 均带 UTF-8 BOM；`git diff --check` 与 `git status` 干净。

**`CONTEXT.md` L22 符合性。** `CalibrationExpiryCellHasDateSemantic`（`modEmissionReportCore.bas:6338`）与 `TryParseCalibrationExpiryValue`（`:6428`）共用同一入口，服务于 L22「仅解析具有明确日期语义的有效期值」；夹具 R5–R8 经 `D5:D8` 取得非空名称单元格，符合 L22 要求。本次改动**减少**了 Shotgun Surgery（两套分歧判定 → 一个入口）。

**判断题（基线坏味道）**

- **重复代码** —— 数值闸门仍留在两处：`:6319` 的 `IsNumeric(candidateCell.Value2)`（看格式）与新入口 `:7955` 的 `IsNumeric(sourceText)`。`fix-report.md` §1 称二者是「同一表达式、同一口径」，此说法不准确；恰恰是造成双路径分裂的那个闸门，依然存在两份。
- **基本类型偏执 / 精度口径分歧** —— `isYearMonthOnly As Boolean`（`:7948`）重新发明了本模块已用 `datePrecision As Long`（2=月、3=日）表达的精度概念（见 `TryParseDateValue` `:7818-7860`）；调用方 `:6308-6309` 声明两个出参却全部丢弃。
- **重复代码（可接受）** —— `TryParseNumericYearMonth`（`:8051`）与 `TryParseYearMonth`（`:8078`）形状重复；注释 `:8048-8050` 已说明并入会移动 `TryParseDateValue` 的基准日，故拆分有据。
- **取日期不一致** —— 入口取最后一个匹配（`:7959`），`TryParseDateValue` 取第一个（`:7851`），同一个辅助函数两种取法。L22 未规定此项。
- **区域无关声明与 `IsNumeric` 冲突** —— `:7987-7988` 断言「同一文本在任何机器上结果一致」，但入口闸门（`:7955`）用的 `IsNumeric` 本身受区域影响（`"2020.09"` 只在「.」为小数点分隔符的区域算数值）。
- **细节** —— 两个结果 JSON 都丢了结尾换行（已逐字节复核：`fe0cfb9` blob 以 LF 结尾，HEAD 不以 LF 结尾）；`.scratch/code-review-2026-09-17/` 下的 `.md`/`.json` 为纯 LF，而其余已跟踪的 `.md`/`.json` 为 CRLF —— **不归因于本次提交**（`core.autocrlf=true` 掩盖了差异，`.gitattributes` 未覆盖这些文件）。

## Spec

**成立的声明（已在代码中核实）**：裁定① 归一是真的 —— 扫描侧 `modEmissionReportCore.bas` L6337-6338 与台账侧 L6428 都调用 `TryParseCalibrationExpiryText`。裁定④ R5–R8 夹具确实存在（`modReportPackageSelfTest.bas` L658-665，`NumberFormat="@"` 在 `Value2` 之前设置）且真正约束新分支（删掉 `TryParseUnambiguousTextDate` 则 R5 失败；删掉 `TryParseNumericYearMonth` 则 R7 失败）；E8D2 的期望确实被断言（L1326 `DateDiff("d",e8d2ExpectedDate,DateAdd("yyyy",1,Date))=0`），且解析器一退化会先在 L1322 的 `queries=1` 上失败。裁定⑤ 属实 —— `assert-expectations.ps1` L27-31（有结果无期望）与 L40-45（有期望无结果）均判失败；两个脚本都调用 `Test-NoUnexpectedDialogs` 并以 `exit 1` 结束（`run-review.ps1` L131-134）。

**(c) 声明有误。** §七.2「全程只用正则 + `DateSerial`，不再调用 `CDate`/`IsDate`」对入口点不成立：`TryParseCalibrationExpiryText` L7959 调用 `CDate(datesFound(...))`，且 L7955 的闸门是区域敏感的 `IsNumeric`（`IsNumeric("2020.09")` 在 en-US 为 True、在 de-DE 为 False）。R7 能接受 `"2020-09"` 依赖的正是 `IsNumeric("2020-09")` 为 False。只有 `TryParseUnambiguousTextDate` 是 CDate-free；结论层面的区域无关性仍成立（集合里装的是真 Date），但所声称的机制不成立。

**(a) 部分完成。** §七.4 称台账侧经「台账侧转发的同一入口」锁定，但 R5–R8 直接调用 `TryParseCalibrationExpiryValue`，而非真实接缝 `TryReadCellDateSerial` 的 vbString 分支（`modDeviceExpiryRefresh.bas` L1849-1853）。该接缝只被 E8D2 的重开步碰到，而重开步又走 ISO —— 恰恰是新分支唯一不需要的写法。留存的证据仍是聚合级（`fix-results` 只记 `RunDeviceExpiryRefreshSelfTests` PASS），故 `review.md` (a)2「不能证明 E8D 实际执行」只被回答了一半。

**(b) 范围蔓延。** §七.5 只要求去掉 `elapsedMs`；两个脚本还顺带改成了 `[IO.File]::WriteAllText` + BOM + LF（`run-review.ps1` L96-101）。未经要求，但可辩护。

**P1 仍可复现 —— 是。** 两段都 ≤12 的四位年文本（`10/5/2027` —— E8D2 自己的注释 L1331-1334 已承认这种写法「按无歧义口径必须被拒绝」）以及 §七.2 承认放弃的英文月份写法（`17-Sep-2020`、`Sep 17, 2020`），现在两侧都失败：扫描侧 → `CalibrationExpiryCellHasDateSemantic` 为 False → 设备被静默跳过（spec L94「必须具有明确日期语义」、L98）；台账侧 → `TryReadCellDateSerial` 为 False → `TryBuildLedgerEntry` L1246-1247 返回 False → 记录被清除（台账误删）。`fix-report` §五 裁定收紧口径应是「必须含四位年」；§三 把 en-US 情形推迟处理。`7565b3d` 的 P1 类别被收窄而非关闭，且现在取决于日期是怎么写的。

## 本轮独立核实（不属于上述两轴）

两点两个子代理都未报，逐行核对后确认，供判断：

1. **年份窗在「唯一入口」内部仍不统一。** `TryParseUnambiguousTextDate`（L8019）执行 `PROOF_MIN_YEAR..2099` 窗口，而 `ExtractDatesFromText` 的正则路径与 `TryParseNumericYearMonth`（L8051）完全不设年份窗。后果：文本 `1900-05` 获得日期语义（年月 → 1900-05-31），而 `5/6/1900` 被拒。下游两侧也不对称：扫描侧在 L6299 用 `Year < PROOF_MIN_YEAR` 过滤，台账侧 `TryReadCellDateSerial`（`modDeviceExpiryRefresh.bas:1849-1853`）无年份闸门。**当前无实际分歧**：该函数唯一调用点 L1247 要求 `Int(cellSerial) = Int(writtenSerial)`，即必须已存在写回登记，而写回本身被扫描侧年份闸门挡住。属解析器契约层面的归一不彻底，不是现行缺陷。
2. **§七.5「入库文件不再必然脏树」只达成一半。** `elapsedMs` 已去除，但结果里仍嵌运行日期：提交的 `fix-results-2026-09-17.json` 记 `writtenCell=2027-09-18;reopenedCell=2027-09-18`，而 `fix-report.md` §四 前一天记的是 `2027-09-17` —— 该文件仍会随每次运行变脏。

## 摘要

- **Standards 轴**：6 项发现（0 项硬违规 + 6 项判断题）；最重：数值闸门仍在 `:6319` / `:7955` 两处、且 `fix-report.md` §1 的「同一口径」等价声明不准确 —— 这正是本轮要闭合的双路径分歧类别。
- **Spec 轴**：5 项发现（缺失/部分 2、越界 1、疑误 1、P1 未关闭 1）；最重：`7565b3d` 的 P1 被收窄而非关闭 —— 月日都 ≤12 的四位年文本与英文月份写法在扫描侧静默跳过、在台账侧清除记录。

## 勘误（2026-09-18 修复轮重判）

本节按领域约束重判本文四处结论。原文保留在上便于对照，**冲突处以本节为准**。

领域约束（用户 2026-09-18 确认）：

1. 计量系统不出现英文日期，其日期格式统一为紧凑数字（如 `20260819`）；
2. 记录单的日期格式统一为 `xxxx-xx-xx`（ISO 全日期），不出现紧凑格式、英文月份名、
   中文年月，也不出现年月精度写法。

### 1. §Spec「P1 仍可复现」——定级过高，实际不可达

原文把「两段都 ≤12 的四位年文本（`10/5/2027`）」与「英文月份写法（`17-Sep-2020`、
`Sep 17, 2020`）」两侧同时失败列为最重的 P1（扫描侧静默跳过 + 台账侧误删）。重判：

- 约束 2 规定记录单日期格式统一为 `xxxx-xx-xx`，原文所举两类写法都不会出现在记录单里；
- 写回侧 `modDeviceExpiryRefresh.bas:3120-3124` 已按格式分流：`NumberFormat = "@"`
  写 ISO 字符串，其余写真实日期序列。自动写回产生的内容恒为 ISO 文本或真 `Date`，
  二者都能解析回读，`TryBuildLedgerEntry:1246` 不会因解析失败进入 `staleKeys`；
- 紧凑格式 `20260819` 也已在桥接层归一（`calibration_bridge/bridge.vbs:1369-1390`
  的 `ParseExpiryDate` 同时接受 `yyyy-mm-dd` 与 `yyyymmdd`，经 `IsoDate()` 统一成 ISO）。

结论：台账误删无可达路径，扫描侧静默跳过只对按约束不会出现的写法成立。
应从「最重」降为「不可达」，**不列为待修项**。

### 2. §Spec (a)「接缝未覆盖」——部分不成立

原文称 R5–R8 只直接调用 `TryParseCalibrationExpiryValue`，真实接缝
`TryReadCellDateSerial` 的 vbString 分支未被覆盖。重判：

E8D（`modDeviceExpiryRefreshSelfTest.bas:1255-1292`）设 `NumberFormat = "@"` 后写入
`"2023-01-01"`，写回、存盘、重开，重开时单元格仍是文本，`TryBuildLedgerEntry` →
`TryReadCellDateSerial:1849-1853` 的 vbString 分支确实被驱动，并以
`GetControlledQueryCount() = 0` 断言。

结论：ISO 文本已有真实接缝覆盖。应改判为「非 ISO 写法未覆盖」，并注明按约束 2 无需补。

### 3. §本轮独立核实 第 1 条（年份窗）——结论有误，实为本轮唯一可达缺陷

原文结论「当前无实际分歧，不是现行缺陷」有误：该条只比较了文本分支之间的差异，
未检查 `vbDate` 主路径，也未注意到 `:6299` / `:6622` 全仓**没有年份上限**。
（全仓 `> 2099` 只出现在 `modEmissionReportCore.bas:8019`，位于按约束 2 永不触发的
`TryParseUnambiguousTextDate` 内。）

应升为 **P0**：有效期列录入 `9999-08-19`、`2226-08-19` 这类越界年份时，解析成功且远在
未来 → 设备被判为「在有效期内」→ 该设备的校准有效期检查被静默绕过。这是漏检方向的
失效：合规门禁本身失去作用且无任何痕迹。处置见 `plan.md` 第一节。

### 4. §Standards「细节」条（换行符）——描述不成立，方向无误

原文称「`.scratch/code-review-2026-09-17/` 下的 `.md`/`.json` 为纯 LF，而其余已跟踪的
`.md`/`.json` 为 CRLF」——实测不成立：所有 `.md` 的 blob 均为纯 LF
（`core.autocrlf=true` 入库归一）；工作区里 `CONTEXT.md` 为 CRLF，但 `AGENTS.md`、
`docs/agents/domain.md` 同样是 LF。该条已自行标注「不归因于本次提交」，结论方向无误，
仅描述需收紧。

同条中「结尾换行丢失」部分完全成立，归本次提交（`fe0cfb9` 两个 JSON 尾字节为 `0a`，
`12c94e5` 为 `5d`），处置见 `plan.md` §5.1。

### 附：§Spec (c)「声明有误」——定性偏重

`:7959` 调用 `CDate` 属实，但 §七.2 该条写在 `TryParseUnambiguousTextDate` 的说明里，
作用域就是该函数，而它确实 CDate-free。站得住的是另一半（入口 `IsNumeric` 闸门区域敏感）。
建议改判为「声明作用域不清」，处置见 `plan.md` §5.4。
