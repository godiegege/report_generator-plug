# 05: 设备有效期自动更新改为消费扫描结果

**What to build:** 设备有效期自动更新删除自有的区段遍历、表头识别、文本归一化、隐藏判定和可打印范围实现，改为消费扫描模块的区段扫描结果；设备编号读取、RDE 试验设备前缀规则、更换设备残留旧日期判定、查询、更新后有效性判断、写回、读回复核、台账与设备有效期更新记录保持不变。

对报告校对人员可见的变化（均与有效期检查的既有判定对齐）：
- 表头在单元格内换行（如“有效↵期”）的设备表，过期设备现在会被自动更新；
- 带冒号的有效期表头（如“校准有效期：”）现在会被自动更新识别；
- 缺少设备上下文的裸“有效期”类文本（如附注）不再触发查询或写回；
- 不含“校准/检定”的单独“有效到期”表头不再触发自动更新。

**Blocked by:** 04

**Status:** resolved

- [x] 上述四项变化各有一个测试：在 04 完成时的代码上失败，本票完成后通过
- [x] 四项变化对应的夹具加入一致性测试，两条路径认出的有效期单元格集合相同
- [x] 02 的有效期检查基线快照仍逐条不变
- [x] RDE 前缀归组、多车逐样车判定、部分试验日期不可解析不自动更新、同区段多报告分别判定与校准区间历史的现有测试全部通过
- [x] 设备有效期更新记录的字段与文案不变
- [x] 设备有效期自动更新全部自测（含受控适配器、预算、受保护写回、保留日期台账子集）在 Excel 中实际执行通过

## Comments

- 2026-09-27（来自议题 02 审查）：发现第五项口径分叉，未列入上面四项变化。有效期表头合并
  且只隐藏非锚点列（如合并 C3:D3、隐藏 D 列）时，自动更新的 `AreaHasHiddenRowsOrColumns`
  遍历整个合并区、整张表跳过；有效期检查只看锚点 C3、照常识别。Excel 实测：自动更新得到
  `H13`，有效期检查得到 `C4,H13`。02 的基线 12 已固定有效期检查的行为（登记 C4），本票改为
  消费扫描结果后应随之对齐，并把该情形加入一致性测试（夹具
  `BuildBaselineHiddenColumnHeaderFixture("D")`）。
- 2026-09-27：完成。自动更新 `CollectExpiredDevicesInSection` 改为消费
  `ScanRecordSectionValidityCandidates`：只取已识别日期（`EXPIRY_REJECT_NONE`）的候选交给
  保留下来的业务动作（`CollectExpiredFromCandidate`：更换设备残留判定、读编号/名称、登记
  待查设备），截断事件转成原格式的 `scanWindowDiagnostic`，`Complete=False` 转成
  `scanTimedOut`。删除自有的 `IsCalibrationHeaderInSection` / `CollectExpiredFromHeader` /
  逐格判定与去重、`GetPrintableSearchRange`、`IsDeviceNameHeaderText`。查询、写回、读回、
  台账、更新记录与文案未动。
- 连带对齐（同一口径的其余消费点，否则会出现新的分叉）：
  - 设备列定位 `ResolveSectionHeaders`：可打印范围改用扫描模块；有效期表头（并排设备表的
    切分标记）改用 `IsCalibrationValidityHeaderCell` + 锚点隐藏判定，名称列改用扫描模块的
    名称列口径 `IsEquipmentNameHeaderCellText`。编号列仍用原归一化与整合并区隐藏判定，
    设备编号读取不变。不对齐切分标记时，换行表头在左、并排右表的过期设备会越界读到左表
    编号——新增回归用例 `AssertNewlineHeaderSideBySideRefresh`，已用“切分改回旧口径”的
    临时副本实测：该用例失败（右表未按本表编号写回），恢复后通过。
  - 台账复判 `IsCellInProofreadScope` / `AppendSharedWrittenCellVerdicts`：范围与隐藏判定
    改用扫描模块（锚点口径），与扫描结果的取舍一致。
  - 扫描模块 `GetValiditySectionPrintableRange` / `ValidityAnchorHasHiddenRowsOrColumns`
    改名为 `GetSectionPrintableRange` / `AnchorHasHiddenRowsOrColumns` 并公开。
    `IsCalibrationHeaderText` / `NormalizeScanHeaderText` / `MergedAreaHasHiddenRowsOrColumns`
    保留，只服务共享窗口边界（spec 要求窗口语义不变）与编号列定位，注释已改。
- 关于“带冒号表头”：改造前实测“校准有效期：”自动更新本来就识别（旧归一化把全角冒号
  转半角后仍含“有效期”），一致性 13 在 04 代码上即通过，作为守护保留。冒号真正造成分叉的
  是断开关键词的写法，故“改造前失败”的用例用“有效：期”（一致性 12、自测“冒号断开的表头”）。
- 测试（TDD）：先在 04 代码上跑红——`RunHeaderAlignmentRefreshSelfTests` 四项全部失败
  （换行/冒号断开：应查询实际 0；裸有效期/有效到期：不应查询实际 1），一致性 11、12、14、15、
  16 失败（16 即上条的 `H13` vs `C4,H13`），13 通过；改造后全部通过。
- 运行器 `run-issue05-tests.ps1`（逐项运行、不因单项失败中止）。Excel 实际执行：
  编译探针 COMPILE OK；Focused 4/4 PASS；Mutation 两个变异体均被杀死并在恢复后 PASS——
  `validation-header`（基线 01 失败）与新的口径分叉变异体 `refresh-header-divergence`
  （自动更新消费扫描结果时重新套用旧表头口径，一致性 11 失败）；Full 14/14 PASS
  （含 `RunAllDeviceExpiryTests`、多车设备有效期、多车报告、校对缓存、凭据、桥接脚本与
  进程、报告包、外部数据源、公式输出），无意外弹窗。待 Codex Review。
