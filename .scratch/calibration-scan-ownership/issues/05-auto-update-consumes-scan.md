# 05: 设备有效期自动更新改为消费扫描结果

**What to build:** 设备有效期自动更新删除自有的区段遍历、表头识别、文本归一化、隐藏判定和可打印范围实现，改为消费扫描模块的区段扫描结果；设备编号读取、RDE 试验设备前缀规则、更换设备残留旧日期判定、查询、更新后有效性判断、写回、读回复核、台账与设备有效期更新记录保持不变。

对报告校对人员可见的变化（均与有效期检查的既有判定对齐）：
- 表头在单元格内换行（如“有效↵期”）的设备表，过期设备现在会被自动更新；
- 带冒号的有效期表头（如“校准有效期：”）现在会被自动更新识别；（实施更正：“校准有效期：”
  在 04 上自动更新本就识别，真正分叉的是冒号断开关键词的写法，如“有效：期”，见评论）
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
    名称列口径 `IsEquipmentNameHeaderRawText`。编号列表头本身仍用原归一化与整合并区隐藏
    判定；但并排表的列界随切分标记变化，取哪一列编号会随之改变（修正，见下方审查修复）。
    不对齐切分标记时，换行表头在左、并排右表的过期设备会越界读到左表编号——新增回归用例 `AssertNewlineHeaderSideBySideRefresh`，已用“切分改回旧口径”的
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
- 2026-09-27 审查修复（Standards / Spec 两轴审查，基点 eaa8a10）：
  - 截断诊断串抽到扫描模块 `FormatScanWindowDiagnostic`，有效期检查与自动更新共用
    （原先两处各拼一次）；基线 08 的字面期望未变。
  - `IsEquipmentNameHeaderCellText` 改名 `IsEquipmentNameHeaderRawText`（入参是未归一化
    文本，不是单元格）。
  - 注释更正：`ResolveSectionHeaders` 不再声称“设备编号读取不变”——编号列表头口径不变，
    但并排表列界随切分标记对齐而变，取哪列编号、名称列认不认换行写法都会随之改变（修正）；
    扫描模块注释去掉夹具地址与中英混写；运行器变异体注释改为如实说明“只模拟收窄一侧”，
    放宽一侧由一致性 14、15 的改造前红灯证明；运行器里过时的“保持 ASCII”注释改掉。
  - 票据正文“校准有效期：”一条加了实施更正注记。
  - 审查提出、经核实后不改（记录在此）：
    - 台账复判范围改用 `GetSectionPrintableRange` 后，工作表隐藏或打印区无效时返回
      Nothing、复判整段不做。生产流程定位记录单标题（`CollectRecordFormTitleCells`）用的是
      同口径的 `GetEffectiveReportOutputRange`，这两种情况下根本不会进入自动更新，因此不存在
      丢阻断的生产路径。
    - 台账复判 `IsLedgerEntryDeviceUnchanged` 不重新判断 `HeaderRef` 是否仍被扫描认作有效期
      表头：旧口径（“有效到期”、缺上下文的裸“有效期”）下写回过的单元格仍会按台账复判、可能
      阻断。方向是多判不漏判，且台账逻辑按 spec 不在本票范围，交议题 06 评估。
    - 截断诊断的产出点现为该表头右扫之后（与有效期检查一致）；预算恰在右扫中耗尽时自动更新
      只报“扫描未完成”、不再同时报截断，影响可忽略。
    - `IsCalibrationHeaderText` / `NormalizeScanHeaderText` 名称易误导、事件字典用字符串键、
      `CollectExpiredFromCandidate` 参数多：前者交议题 06 收口改名，后两者为既有设计。
  - 修复后 Excel 实际执行：编译探针 COMPILE OK；Mutation 两个变异体均被杀死、恢复后 PASS
    （含 Focused 4/4）；Full 第一次 13/14，`RunEmbeddedBridgeScriptSelfTests` 失败（“批量请求
    未返回 results 根节点”，与议题 04 记录的桥进程偶发同一现象，本票未改桥接代码），重跑
    Full 14/14 PASS。待 Codex Review。
- 2026-09-27 外部审查补测（审查对象 be0c0f4 指出：随之对齐的消费点缺“改造前失败”测试，
  隐藏表/无效打印区的跳过只有论证没有测试）：
  - `AssertNewlineNameHeaderInRecord`：名称列表头“设备↵名称”，更新记录须带出
    “仪器名称：底盘测功机”。
  - `AssertLedgerScopeFollowsAnchorHidden`：已写回的合并有效期单元格 C2:D2 事后只隐藏 D 列，
    较早报告（试验结束早于校准日）仍须按台账阻断、不再查询。
  - `RunHiddenRecordSheetRefreshSelfTests`（报告核心，已并入 `RunAllDeviceExpiryTests` 与
    运行器）：走正式校对入口，可见记录单作阳性对照（查询 1 次并写回），隐藏记录单不发起查询、
    不改单元格，证明隐藏表在生产路径上进不到自动更新与台账复判。打印区无效无法经 PageSetup
    构造，未单独覆盖。
  - 改造前核对：生产模块取 eaa8a10、测试取当前版本的临时副本中，前两例均失败（更新记录无设备
    名称；较早报告未被阻断），隐藏记录单用例通过（它是守护，旧代码同样进不到该路径）。
  - 修复后 Excel 实际执行：编译探针 COMPILE OK；Focused 5/5；Mutation 两个变异体均被杀死、
    恢复后 PASS；Full 15/15 PASS。待 Codex Review。
