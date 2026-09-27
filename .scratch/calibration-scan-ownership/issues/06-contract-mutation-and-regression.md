# 06: 收口：清理旧入口、变异验证与全量回归

**What to build:** 完成重构的收口，使两条路径不可能再次悄悄分叉：删除已无调用方的旧公开入口和私有副本；代码注释中引用 CONTEXT.md 具体行号之处改为引用术语名称；针对“两条路径表头口径分叉”构造变异体，确认一致性测试能杀死它，并复跑扫描预算解耦工作中已有的关键变异体；在 Excel 中执行全部相关自测作为最终回归。

**Blocked by:** 05

**Status:** ready-for-agent

- [ ] 设备有效期自动更新模块与报告核心中不再存在校准扫描相关的旧公开入口或重复私有实现
- [ ] 仓库内（不含历史 .scratch 探针）无对已删除入口的引用
- [ ] 注释不再以行号引用 CONTEXT.md
- [ ] “表头口径分叉”变异体被一致性测试杀死；“扫描时钟与查询时钟合并”“截断仍判合格”变异体仍被杀死
- [ ] 变异体结果以实际执行输出记录在本议题 Comments 中
- [ ] 全部相关自测在 Excel 中实际执行通过；实施完成后进入 Codex Review，不自行声称已通过审查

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
