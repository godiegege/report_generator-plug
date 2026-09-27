# 06: 收口：清理旧入口、变异验证与全量回归

**What to build:** 完成重构的收口，使两条路径不可能再次悄悄分叉：删除已无调用方的旧公开入口和私有副本；代码注释中引用 CONTEXT.md 具体行号之处改为引用术语名称；针对“两条路径表头口径分叉”构造变异体，确认一致性测试能杀死它，并复跑扫描预算解耦工作中已有的关键变异体；在 Excel 中执行全部相关自测作为最终回归。

**Blocked by:** 05

**Status:** resolved

- [x] 设备有效期自动更新模块与报告核心中不再存在校准扫描相关的旧公开入口或重复私有实现
- [x] 仓库内（不含历史 .scratch 探针）无对已删除入口的引用
- [x] 注释不再以行号引用 CONTEXT.md
- [x] “表头口径分叉”变异体被一致性测试杀死；“扫描时钟与查询时钟合并”“截断仍判合格”变异体仍被杀死
- [x] 变异体结果以实际执行输出记录在本议题 Comments 中
- [x] 全部相关自测在 Excel 中实际执行通过；实施完成后进入 Codex Review，不自行声称已通过审查

## Comments

- 2026-09-27（议题 04 审查遗留）：可打印范围与隐藏判定目前有两份实现，收口时需要处理：
  - 扫描模块的 `GetValiditySectionPrintableRange` / `ValidityAnchorHasHiddenRowsOrColumns`
    按有效期检查侧口径复制自报告核心；
  - 报告核心的 `GetEffectiveReportOutputRange` / `AreaHasHiddenRowsOrColumns` 仍服务非校准
    用途（报告输出范围等），因此保留。

  本票需确认两份口径不再分叉：要么让非校准调用方改用扫描模块的实现，要么明确记录两者
  用途不同、各自保留。同样的判断也适用于报告核心 `NormalizeRecordTitleText` 与扫描模块
  `NormalizeValidityHeaderText`（语义逐字一致的两份归一化）。
- 2026-09-27（议题 05 交接）：上条提到的扫描模块两个函数已改名为 `GetSectionPrintableRange`
  / `AnchorHasHiddenRowsOrColumns` 并改为 Public：自动更新的设备列定位与台账复判改用它们，
  自动更新模块自有的 `GetPrintableSearchRange` 已删除。报告核心那两份非校准实现未动。
  扫描模块里 `IsCalibrationHeaderText` / `NormalizeScanHeaderText` /
  `MergedAreaHasHiddenRowsOrColumns` 仍保留，只服务共享窗口边界的“下一张表”判定和自动更新的
  设备编号列定位（spec 要求窗口语义与编号读取不变），不再参与有效期表头识别。
  “表头口径分叉”变异体已随议题 05 的运行器 `run-issue05-tests.ps1` 实施（见议题 05 评论），
  本票复跑即可。
  议题 05 审查留给本票的两项：① `IsCalibrationHeaderText` / `NormalizeScanHeaderText` 现在
  只服务窗口边界与编号列定位，名称易与有效期表头识别混淆，建议改名（注意 05 运行器变异体的
  插入行引用了这两个名字）；② 台账复判 `IsLedgerEntryDeviceUnchanged` 不重新判断
  `HeaderRef` 是否仍被扫描认作有效期表头，旧口径下写回过的单元格仍会复判（偏保守），
  评估是否需要对齐。
- 2026-09-27：完成（实现提交 8ab6240，审查修复见后续提交）。
  - 删除（均已无生产调用方）：报告核心的旧“设备使用日期 / 区段试验日期”定位簇
    `FindEquipmentUseDateForCalibrationCell`、`FindRecordSectionTestEndDate` 及其私有辅助
    `IsEquipmentSpecificUseDateLabel`、`IsRecordSectionTestDateLabel`、
    `IsExcludedCalibrationReferenceDateLabel`、`TryReadDateAttachedToLabel`、
    `IsRecordDateCandidateLinkedToExcludedLabel`，随之失效的 `RECORD_USE_DATE_*` 五个常量；
    该簇是 `TryGetRecordDateFromCell` 唯一的生产调用方，审查后一并删除它与只守护它的自测断言
    （`AssertDateExtractionConsumerPaths` 中“记录单日期读取链路”一条）。自动更新模块的兼容别名
    `RegisterRoundWrittenCell` 删除。自动更新模块已无归一化、隐藏判定、可打印范围的私有副本。
  - 改名（交接 ①）：`IsCalibrationHeaderText` → `IsNextTableHeaderText`、
    `NormalizeScanHeaderText` → `NormalizeLayoutHeaderText`、`CalibrationHeaderLabels` →
    `NextTableHeaderLabels`。`IsNextTableHeaderText` 仍为 Public：只有本模块调用，但表头口径分叉
    变异体要从自动更新模块插入对它的调用。历史运行器 `run-issue05-tests.ps1` 的 Mutation 模式
    仍写旧名，已不能编译，作为历史探针保留；复跑用 `run-issue06-tests.ps1`。
  - 两份实现的去留（议题 04 遗留）：各自保留，并在两侧注释写明用途与“不得互相调用”。报告核心的
    `NormalizeRecordTitleText`、`GetPrintableSearchRange` / `GetEffectiveReportOutputRange`、
    `AreaHasHiddenRowsOrColumns` 的调用方逐一核对均为非校准定位（报告编号、VIN、日期、里程、
    样车槽位、记录单标题与页码）；唯一与校准沾边的是区段边界定位
    `FindRecordCalibrationSectionEndRow`，spec 列为 Out of Scope。扫描模块的三份属于有效期
    扫描口径，spec 规定由扫描模块独占。
  - 台账复判（交接 ②）：评估后保留现状，不对齐，理由写在 `IsLedgerEntryDeviceUnchanged` 注释：
    旧口径下写回过的记录，其校准依据来自对该设备的真实查询，对本报告仍为真；按新表头口径丢掉它
    只会在漏判方向上放松阻断；新的写回只出自区段扫描认出的候选，这类记录不会再新增。
    该保留行为未单独加测试。
  - CONTEXT.md 行号引用：8 处“CONTEXT.md L22”改为「记录单设备校准有效期检查」；另去掉两处
    对已删除过程名（原逐格判定、原逐表头遍历）的注释引用。
  - 运行器 `run-issue06-tests.ps1`：Focused 在 05 的 5 项上补 `RunBudgetControlledTests`、
    `RunDeviceRefreshWorkflowSelfTests`（两个预算变异体的判定入口）；Full 同 05 的 15 项；
    Mutation 四个变异体，插入点按文本锚定，“截断仍判合格”插在锚点之前：
    - `validation-header`（05 沿用，回归型）：有效期表头识别直接退出；
    - `refresh-header-divergence`（表头口径分叉）：自动更新消费候选时重新套用旧表头口径，
      只模拟收窄一侧，放宽一侧由一致性 14、15 在 04 代码上的红灯证明（见议题 05）；
    - `scan-clock-merged`（扫描时钟与查询时钟合并）：扫描耗时不再扣掉查询计时段；
    - `truncated-still-concludes`（截断仍判合格）：超时行照常登记后置 `scanComplete = True`，
      三条结论均失去完成度守卫（比原变异体只撤一处守卫更强）。
    扫描预算解耦工作的第三个变异体（查询计时段不累计）本票不要求，未复跑。
  - Excel 实际执行（审查修复后的最终代码）：编译探针 `COMPILE OK`；Mutation 模式先跑聚焦
    7/7 PASS，再逐个变异：
    ```
    validation-header : PASS
    FAIL: -2147219764 - 基线 01：单张设备表：第 1 行 E 列不符。
      期望：记录单!C4
      实际：记录单!1:90
    validation-header-restored : PASS
    refresh-header-divergence : PASS
    FAIL: -2147219764 - 一致性 11：单元格内换行的有效期表头：两条路径的有效期单元格集合不同。
      自动更新：（空）
      有效期检查：C4
    refresh-header-divergence-restored : PASS
    scan-clock-merged : PASS
    FAIL: -2147218003 - 查询耗时不得计入记录单扫描预算，扫描时钟多走了 602ms
    scan-clock-merged-restored : PASS
    truncated-still-concludes : PASS
    FAIL: -2147219764 - 扫描未完成不得断言未识别到有效期字段（记录单里有这一列），当前行数：1
    truncated-still-concludes-restored : PASS
    ALL PASS
    ```
    （变异体行的 PASS 表示“被杀死”，下一行是被测入口返回的失败文本。）
    Full：第一次 14/15，`RunEmbeddedBridgeScriptSelfTests` 失败（“批量请求未返回 results
    根节点，标准输出：”为空），与议题 04/05 记录的桥进程偶发同一现象，本票未改桥接代码；
    重跑 15/15 PASS。审查修复前的提交 8ab6240 上也是同样情形（第一次 14/15 同一失败，重跑
    15/15）。本会话内该偶发 4 次 Full 中出现 2 次。
  - 两轴审查（Standards / Spec，基点 5aa6211）：Spec 无阻断项；采纳 `TryGetRecordDateFromCell`
    只剩自测调用（已删）、运行器一行超宽（已拆）、`GetPrintableSearchRange` 注释列举不全
    （已改为概括）。未采纳：运行器与 05 近乎整份复制（沿用每议题一个运行器的既有做法）；“两份
    各自保留”的决定分写在 5 处注释，可考虑收成 ADR（留作可选）。待 Codex Review。
