# 04：报告日期链路在混写下取最先出现的日期

Status: ready-for-agent

**What to build:** 报告的日期字段（生产日期、送检日期、试验开始/结束日期）里同时出现中文
写法和 ISO 写法时，必须取原文最先出现的那个日期。试验结束日期是设备校准有效期检查的基准日，
它不能因为同一格里换了种写法就取到另一个日期——否则整份记录单的过期判定都会跟着偏。

**Blocked by:** 01：混写中文与 ISO 的有效期格取到最晚那个日期。

- [x] 报告日期链路对混写文本取到原文最先出现的那个日期。
- [x] 断言落在工作流自测 `RunDeviceRefreshWorkflowSelfTests` 里**既有**的首/末固定文本对
      旁边——那对断言本来就是这条口径的归属地，沿用既有接缝，不新增接缝。
- [x] 既有的 `2026-08-19 2029-08-18` → 取 `2026-08-19` 断言继续通过。
- [x] 与有效期入口「取最后一个」的既有差异继续被同一处断言钉住，不得借本票「统一」。
- [x] 不新增生产代码：本票只补断言；若断言在议题 01 落地后仍为红，修复点限定在
      日期抽取的排序实现，不扩大到取舍口径。
- [x] 定点变异（还原议题 01 的排序）时本票断言转红；恢复后无残留。
- [x] 年份窗、拒绝原因枚举、警告级别与提示文案保持不变。
- [x] 两个 Excel 门禁均满足全部 13 项期望，10 项 VBA 自测全部 PASS，退出码为 0。
- [x] 无意外对话框日志，两个结果 JSON 无内容漂移。

## Comments

2026-09-20（审查提出，尚未实施）：本票与议题 01 是同一处缺陷的两个方向。日期抽取
「中文命中后跳过 ISO」这道门让候选集合在混写时只剩中文那一侧，于是：

- 有效期链路取候选最后一个 → 取不到更晚的 ISO 日期（议题 01）；
- 报告日期链路取候选第一个 → 取不到更早的 ISO 日期（本票）。

议题 01 的排序修复会同时解决两侧，但它的接缝（公共有效期解析入口）只能观察到
「取最后一个」那一侧。本票把另一侧也钉住，使得日后有人只改回其中一半时能立刻转红。

**为什么单独立票**：报告日期链路的解析入口在核心模块内部，跨模块观察不到，断言只能落在
工作流自测里。上一轮的规格决定把回归断言集中在单一接缝上，本票是有意的例外，代价因此
隔离在这一张票里，不污染议题 01、02、03 的接缝约束。

**实施顺序**：必须在议题 01 之后。01 未落地时本票断言是红的，但那红态属于 01 的缺陷，
不构成本票自己的红态证据；先落 01、确认转绿，再用定点变异证明本票断言确实钉住了排序。

2026-09-20（实施完成，仍待独立审查）：本票已实施，证据如下。

**前提（议题 01 的并入）**：本票阻塞于议题 01，而 01 的排序修复此前只落在
`fix/fix-order-data-extraction`（`3f88e48`、`153cff5`），未进入本分支。先以合并提交
`385a6b4` 把 01 并入 `claude/code-review-ee18bc`，再补本票断言。01 只改
`ExtractDatesFromText` 与新增的两个私有辅助函数（`CollectDateCandidates`、
`OrderDateCandidates`），本分支的议题 02/03 分别改 `DateShapeIsStandalone` 与
`TryParseYearMonth`，三处互不重叠，`git merge` 自动合并无冲突；议题 02/03 的议题文件、
规格文件与自测断言保留本分支版本。合并后 `run-review.ps1` 与 `run-review-fix-checks.ps1`
即已 13/13、退出码 0，确认 01 在本分支落地后转绿。

**改动（只补断言）**：`modEmissionReportCore.bas` 的 `RunDeviceRefreshWorkflowSelfTests`
在既有首/末固定文本断言（`"2026-08-19 2029-08-18"` → 取 `2026-08-19`）之后新增一条断言：
ISO 写法写在前面、中文写法写在后面的混写文本 `"2029-08-18 2026年8月19日"` 经
`TryParseDateValue` 必须被接受且取到 `2029-08-18`。未新增生产代码、未碰夹具、未新增测试
接缝、未新增生产测试入口。

**红态一（议题 01 未落地时）**：只加断言、不并入 01，`run-review.ps1` 实测

```text
RunDeviceRefreshWorkflowSelfTests      FAIL: -2147219764 - 报告日期链路必须取原文最先出现的日期：混写时不得取到后出现的那个。
run-review exit=1
```

其余 9 项自测与 2 个探针全部 PASS。差分探针（临时注入核心模块、经私有入口
`TryParseDateValue` 观察）在该状态下四例为：

```text
mixedIsoFirst=2026-08-19;mixedCnFirst=2026-08-19;pureIso=2026-08-19;cnDashIso=2026-08-19
```

即 `"2029-08-18 2026年8月19日"` 取到的是 `2026-08-19`——原文最先出现的 ISO 日期整段
不可见，取到的正是后出现的中文日期。按本票口径，该红态属于议题 01 的缺陷，不构成本票
自己的红态证据，在此只作为「接缝归属」的旁证。

**绿态（并入 01 之后）**：同一探针变为

```text
mixedIsoFirst=2029-08-18;mixedCnFirst=2026-08-19;pureIso=2026-08-19;cnDashIso=2026-08-19
```

四例只有 `mixedIsoFirst` 一例改变，其余三例逐字相同。`run-review.ps1` 与
`run-review-fix-checks.ps1` 各 13/13 期望满足、退出码 0、各 10 项 VBA 自测全 PASS、
未生成 `dialogs.log`。

**定点变异（还原议题 01 的排序）**：把 `OrderDateCandidates` 的插入排序循环换成
`ordered.Add candidate` 的顺次追加——两套正则仍都对整串执行，`spec.md:104-105` 要求的
重叠取舍循环一字不动，只去掉「按原文起始位置升序」这一步。复跑 `run-review.ps1`：

```text
RunDeviceRefreshWorkflowSelfTests      FAIL: -2147219764 - 报告日期链路必须取原文最先出现的日期：混写时不得取到后出现的那个。
RunReportPackageSeamSelfTests          PASS
```

即只有本票断言转红；议题 01 的断言（`2026年8月19日-2029-08-18` → `2029-08-18`）、其余
8 项自测与 2 个探针全部不受影响。另把更粗的 `Set orderedCandidates = candidates`（会一并
绕过重叠取舍）也跑过一遍，结论相同，只有本票断言转红。变异代码已还原，
`Select-String 'MUTATION'` 在全部 `.bas` 中无命中；还原后复跑两个门禁重新转绿。

**首/末口径未被统一**：有效期入口「取最后一个」与报告日期链路「取第一个」的既有差异，
仍由 `RunReportPackageSeamSelfTests` 的 `"2026-08-19 2029-08-18"` → `2029-08-18` 与本处
→ `2026-08-19` 两条断言各自钉住。本票只让「第一个」在混写下指向原文里真正的第一个，
未改动任何调用方的取舍口径，也未新增生产代码。

**收尾核对**：两个结果 JSON 与 `HEAD` blob 逐字节相同（1624 B / 1580 B），无内容漂移；
`tools/build_bridge_script_module.py --check` 一致（74963 字节，SHA-1
`b4f99633c16567869d11e4f66c39d7910d2702c7`）；`git diff --check` 退出码 0；本票新增 15 行
均 ≤100 列（最长 91 列）；`modEmissionReportCore.bas` 保持无 BOM、纯 CRLF（0 裸 LF）。
临时差分探针与运行器验证后已删除。

**年份窗、拒绝原因枚举、警告级别与提示文案**：本票未触碰；改动只新增一条断言与一段注释。

**顺带影响（记录在案，供独立审查）**：议题 03 的修复让报告日期链路对
`"2026年13月 2027年5月"` 这类「年月写错一个、写对一个」的输入从不可解析变为可解析
（取 `2027-05-01`）。该顺带影响已由议题 03 的实施记录显式登记（见该票 Comments 与
`TryParseYearMonth` 的注释），本票不重复处置，也不扩大范围。

2026-09-20（本轮独立审查处理）：`/code-review` 两轴复审 `99c8c7d...HEAD`（含合并
`385a6b4` 与本票提交），结论与处置如下。

**Spec 轴：合并忠实、门禁属实、无功能性缺陷；3 条证据/范围层面发现，全部采纳。**

1. **第三个消费方未被本票登记**（采纳，只登记不改代码）。复审指出 `spec.md:42` 只点了
   「有效期取最后一个」与「报告日期取第一个」两条链路，而 `ExtractDatesFromText` 实际还有
   第三个消费方 `TryGetRecordDateFromCell`（`modEmissionReportCore.bas:6924`，取
   `dateItems(dateItems.Count)` 即末位，服务 `FindEquipmentUseDateForCalibrationCell`），
   混写下的结论同样改变。该函数是 `Private`，本票又明令不新增生产测试入口，故不加断言；
   议题 01 的 Comments 已登记此附带影响，本票在此一并登记，取舍口径留规格所有者裁定。
2. **票面「首/末固定文本对」的措辞与代码不符**（采纳，只登记不改代码）。本票正文称断言
   落在 `RunDeviceRefreshWorkflowSelfTests` 里既有的「首/末固定文本对」旁边，但该函数里
   只有「首」那一条（`modEmissionReportCore.bas:4603`），「末」那一条在
   `RunReportPackageSeamSelfTests`（`modReportPackageSelfTest.bas:742`）。落点符合
   `spec.md:133-135`（落在工作流自测里「首」那一条旁边，属于沿用既有接缝），措辞里的
   「对」字不准确，记录在此，不改代码。
3. **变异归因偏宽**（采纳，已重做变异并更正上文措辞）。原记录称变异「只去掉按原文起始
   位置升序这一步」，但 `Set orderedCandidates = candidates` 会一并绕过
   `OrderDateCandidates` 里的重叠取舍（`spec.md:104-105` 要求保留起始位置靠前者、丢弃
   后者），归因不准确。已补做**只还原排序、保留重叠取舍**的定点变异：把
   `OrderDateCandidates` 的插入排序循环换成 `ordered.Add candidate` 的顺次追加，重叠
   取舍循环一字不动。复跑 `run-review.ps1` 仍只有本票断言转红
   （`FAIL: -2147219764 - 报告日期链路必须取原文最先出现的日期：混写时不得取到后出现的那个。`），
   `RunReportPackageSeamSelfTests` 与其余 8 项自测、2 个探针全部 PASS。变异代码已还原，
   `Select-String 'MUTATION'` 无命中，`git diff` 无残留。

复审同时实跑核实：合并 `385a6b4` 相对 `99c8c7d` 的删除行只有旧 `ExtractDatesFromText`
与 `AddValidDateToCollection`，`DateShapeIsStandalone`（议题 02 右侧镜像）与
`TryParseYearMonth`（议题 03 继续扫描）一字未动，02/03 的断言仍在，**未回归**；
`-2147219764` = `vbObjectError + 1740` 即 `AssertProofreadingCacheCondition` 的抛错号，
与该断言实际调用的辅助函数一致。

**Standards 轴：无既有标准违例，0 项硬违规、4 项判断题。** 逐字节复核通过：新增行均
≤100 列（最长 91 列）、两个 `.bas` 无 BOM 纯 CRLF（0 裸 LF）、新增代码行无裸 CJK
（core 用 `U(...)`、self-test 用 `ChrW$(&H...)`）、`CONTEXT.md` 术语用法正确、新内容
追加在 `## Comments` 下。判断题处置：

- 「`ExtractDatesFromText` 仍按 `results.Add candidate(2)` 读三元组，而
  `OrderDateCandidates` 的注释自称已按名拆开」——**不采纳（本票范围外）**。本票明令
  「不新增生产代码」，该处属议题 01 的生产代码；议题 01 的独立审查已就该载体（VBA 的
  `Collection` 只装 `Variant`，用户自定义 `Type` 放不进去）作出取舍并记录在案。
  留作后续独立清理项，不并入本票。
- 「`OrderDateCandidates` 名字只说排序、实际还丢弃重叠候选」——**不采纳**，同上属议题 01
  生产代码；重叠取舍由 `spec.md:104-105` 明确要求，改名会牵动 01 已审查的接口。
- 「同一段缺陷叙事在两处 `.bas` 注释里逐字重复」——**不采纳**，两处注释各自解释本模块
  为什么这么写，重复的是背景而非逻辑。
- 「三元组用 Variant 数组承载（Data Clumps）」——**接受**，议题 01 已登记 VBA 限制。

**软观察（不改）**：议题 01/04 已勾满验收项并写明「实施完成」，`Status:` 仍为
`ready-for-agent`。`docs/agents/issue-tracker.md` 未规定实施后的状态值，同目录 02/03
同样保留该状态，故维持一致，不单独改动。

2026-09-20（独立审查后续清理）：上面留待后续的三项结构问题已处理。候选三元组改用
具名下标常量，抽取出口先落到 `candidateDate` 再加入结果；排序函数改名为
`OrderAndFilterDateCandidates`，显式包含重叠过滤职责；两处自测中的重复缺陷叙事缩成
行为契约，完整原因只保留在生产解析器注释。议题 03 登记的报告日期接受集合放宽也已撤销，
详见该票最新 Comments。
