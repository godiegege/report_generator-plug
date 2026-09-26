# 01: 提交在途的写回修复

**What to build:** 设备有效期自动更新目前有一批未提交的写回修复：写回失败或读回失败时，若单元格已保留经核实的新日期，仍登记其校准依据；新增“回滚未恢复原值”和“读回失败”两种受控故障夹具，并配有对应自测。本票把这批修复整理完、验证完并单独提交，使后续扫描重构从干净的基线开始，修复与重构不混在同一变更中。

**Blocked by:** None (can start immediately)

**Status:** ready-for-human

- [x] 在途修复经审阅，无残留调试输出；注释风格与所在模块一致
- [x] 设备有效期自动更新全部自测在 Excel 中实际执行通过（含受保护写回、保留日期台账子集）
- [x] 报告核心中的设备刷新工作流自测、多车设备有效期自测实际执行通过
- [x] 修复以独立提交落库，提交信息说明行为变化
- [ ] 实施完成后进入 Codex Review，不自行声称已通过审查

## Comments

- 2026-09-26：修复已提交为 d981142，并以 c8dae94 合并入 main。提交前在 Excel 中实际执行，
  全部 PASS：RunDeviceExpiryRefreshSelfTests、RunProtectedExpiryWriteSelfTests、
  RunRetainedExpiryLedgerSelfTests、RunDeviceRefreshWorkflowSelfTests、
  RunMultiVehicleDeviceExpirySelfTests、RunBudgetControlledTests、RunAdapterControlledTests、
  RunCalibrationScanBoundarySelfTests。待 Codex Review，状态暂不改为 resolved。
- 2026-09-26（审查收口）：双轴审查（Standards/Spec，基准 472d7f2...HEAD）确认行为忠实、
  无范围外夹带、Date1904/文本口径与夹具收尾无误；发现两类问题并已修复：
  1. 注释与断言语言：模块既有注释全为中文，本次新增英文注释/断言改回中文；
     故障模式魔数 0–4 补为具名常量 FEW_FAULT_*（与 WS_* 同风格）。
  2. 汇总文案残余：WS_WRITE_FAILED 还覆盖"写回成功后读回失败"路径，原值已不在；
     现以 OriginalRetained 标记区分，仅当原值确实保留（写回前失败并正常回滚）才写
     "保留原值并阻断"，读回失败且残留日期无法核实时只写"阻断。"。该路径暂无夹具
     覆盖（现有读回失败夹具的单元格都保留可核实的新日期），随既有文案口径记录在案。
  修复后在 Excel 中重跑六套自测（RunDeviceExpiryRefreshSelfTests、
  RunDeviceRefreshWorkflowSelfTests、RunMultiVehicleDeviceExpirySelfTests、
  RunBudgetControlledTests、RunAdapterControlledTests、RunCalibrationScanBoundarySelfTests）
  全部 PASS，无对话框日志。已知口径备注：保留日期守卫用精确序列值比较，与模块按天
  比较的既有口径不一致，fail-closed、方向保守，不阻塞本票。
  状态改为 ready-for-human：待 Codex Review 通过后再置 resolved。
