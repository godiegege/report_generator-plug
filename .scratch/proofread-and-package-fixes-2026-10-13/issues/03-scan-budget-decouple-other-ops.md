# 03：扫描预算改为仅累计记录单单元格扫描耗时，解耦其他操作

Status: resolved

## 目标

重构 `modEquipmentTableScan.bas` 中的扫描计时机制。不再采用“整轮墙钟耗时减查询时间”的粗糙方式，改为通过扫描计时段（`BeginCalibrationScanSegment` / `EndCalibrationScanSegment`）仅在记录单单元格扫描（`ScanRecordSectionValidityCandidates` 及 `ResolveCalibrationScanWindow`）时累计扫描时间，使样车读取、结果登记、写回等其他校对工作不再挤占扫描预算。

## 验收项

- [x] `modEquipmentTableScan.bas` 增加计时段机制（`mScanElapsedMs`、`mScanSegmentStart`、`mScanSegmentDepth`）。
- [x] `ScanRecordSectionValidityCandidates` 及 `ResolveCalibrationScanWindow` 使用计时段进行计时。
- [x] `GetCalibrationScanElapsedMs` 仅计算扫描段内累计的毫秒数，不再扣减 `modQueryAdapter.GetRoundElapsedMs()`。
- [x] 其他非扫描操作（包括样车读取、写回、结果登记以及空转等待）不消耗扫描预算。
- [x] 现有全部自测通过。

## Comments

- 在 `modEquipmentTableScan.bas` 中重构扫描计时钟为计时段模型：使用 `BeginCalibrationScanSegment` 和 `EndCalibrationScanSegment`。
- `GetCalibrationScanElapsedMs` 仅返回当前及历史扫描计时段累计耗时，彻底解耦整轮墙钟与查询耗时。
- `ScanRecordSectionValidityCandidates` 与 `ResolveCalibrationScanWindow` 统一纳入扫描计时段。
- 在 `modDeviceExpiryRefreshSelfTest.bas` 的 `RunBudgetControlledTests` 中增加非扫描操作（等待）不计入扫描预算、以及扫描计时段内耗时准确计入扫描预算的断言，实测 PASS。
