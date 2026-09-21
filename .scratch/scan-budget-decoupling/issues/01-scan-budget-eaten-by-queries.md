# 01：查询耗时不得吃掉记录单扫描预算，扫描未完成不得给结论

Type: task

Status: resolved

Blocked by: none

**What to build:** 让两个预算各自只计自己那一类时间；扫描被截断时不再输出以"扫完整个
区段"为前提的三条结论（未识别到字段 / 未识别到日期 / 均已核查）。

**Out of scope:** 不调整 30000ms 额度，不改 bridge 每台设备重新登录的结构，不改扫描窗口。

## Acceptance Criteria

- [x] `modQueryAdapter` 的整轮预算只累计查询计时段内的耗时，计时段外的墙钟流逝不消耗预算。
- [x] 查询抛错时计时段同样合上，错误原样上抛，不改变既有的失败登记路径。
- [x] `IsCalibrationScanBudgetExpired` 按"墙钟减查询耗时"判定，600ms 查询不得让扫描时钟走动。
- [x] 扫描超时时不再出现"未识别到校准/检定有效期字段"，`CALIBRATION_SCAN_TIMEOUT` 仍按错误阻断。
- [x] "关联报告试验结束日期缺失"在超时时仍照原口径登记并阻断。
- [x] 定点变异（撤掉守卫、撤掉扣减、不累计查询耗时）各自使对应断言转红。
- [x] 11 项 VBA 自测全部 PASS。

## Test Notes

`.scratch/scan-budget-decoupling/run-full-suite.ps1`（全量）与 `run-one.ps1 -Tests <入口>`（单项）。

## Comments

2026-09-21：由 2026-09-20 17:05 的真实校对结果发现，详见 `spec.md`。

## Answer

**改动**

- `modQueryAdapter.bas`：删除 `mBudgetStartTime`，改为查询计时段累计
  （`BeginQuerySegment` / `EndQuerySegment` / `IsQuerySegmentOpen` / `ElapsedMsSince`）；
  `GetRoundElapsedMs` 只返回查询耗时；`CaptureRoundBudgetState` / `RestoreRoundBudgetState`
  一并保存与恢复计时段字段（连接探测借用预算时不会把探测耗时算进本轮）。
- `modDeviceExpiryRefresh.bas`：新增 `GetCalibrationScanElapsedMs`（墙钟减查询耗时），
  `IsCalibrationScanBudgetExpired` 改为读它；查询调用点走新的 `QueryDeviceExpiryTimed`
  包装，保证计时段一处开、一处合，查询抛错也先合上再上抛；新增受控夹具开关
  `BeginForcedScanBudgetExpiredFixture` / `EndForcedScanBudgetExpiredFixture`。
- `modEmissionReportCore.bas`：`ScanCalibrationValidityInRecordSection` 的三条扫描结论
  加 `And Not scanTimedOut` 守卫；新增自测读取器 `CountProofreadingResultsWithFieldText`。
- `CONTEXT.md`：「记录单设备校准有效期检查」补两类预算各自计时、扫描未完成不得给结论的口径。

**测试**

- `RunBudgetControlledTests` 新增 B7（非查询时间不消耗查询预算、查询时间消耗查询预算、
  计时段必须合上）与 B8（600ms 查询不得让扫描时钟走动，同时必须计入查询预算）。
- `RunDeviceRefreshWorkflowSelfTests` 新增用例：强制扫描预算耗尽后跑一轮校对，断言
  `CALIBRATION_SCAN_TIMEOUT` 行在、`未识别到校准/检定有效期字段` 行不在、整轮仍阻断。
- 全量 11 项自测 PASS（`results-full.json`）。

**定点变异**（`mutation-results.json`，三个变异体逐一还原）

| 变异 | 转红的断言 |
| --- | --- |
| 撤掉 `And Not scanTimedOut` 守卫 | 扫描未完成不得断言未识别到有效期字段，当前行数：1 |
| 扫描时钟不扣查询耗时 | 查询耗时不得计入记录单扫描预算，扫描时钟多走了 602ms |
| 计时段结束不累计耗时 | 查询计时段内的耗时必须消耗整轮查询预算 |

**仍然存在**：一台慢设备仍可能吃掉整轮 30s 查询预算并返回 `ROUND_TIMEOUT`（见 issues/02）。
