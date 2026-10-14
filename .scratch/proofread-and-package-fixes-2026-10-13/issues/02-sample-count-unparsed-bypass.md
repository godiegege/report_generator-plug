# 02：样品数量无法解析时执行数量校验并阻断

Status: resolved

## 目标

修复 `modEmissionReportCore.bas` 中 `CheckSlotCompleteness` 的样品数量检查逻辑。移除仅在 `sampleCount > 0` 时才校验的限制，当 `sampleCount <= 0 Or sampleCount <> filledNumbers.Count` 时均产生 `MULTI_VEHICLE_SLOT_COUNT_MISMATCH` 阻断。

## 验收项

- [x] `CheckSlotCompleteness` 中当 `sampleCount <= 0 Or sampleCount <> filledNumbers.Count` 时均登记 `MULTI_VEHICLE_SLOT_COUNT_MISMATCH` 阻断。
- [x] 样车已填 2 辆配空白数量或 4 辆等不可解析情况时，产生阻断项。
- [x] 现有全部自测通过，新增空白数量和非法数量的自测断言。

## Comments

- 修改 `CheckSlotCompleteness`，将 `If sampleCount > 0 Then` 替换为 `If sampleCount <= 0 Or sampleCount <> filledNumbers.Count Then`。
- 在 `RunMultiVehicleReportSelfTests` 的 `slot-count-mismatch` 步骤中增加两辆样车配空白数量及配不可解析数量（4辆）的阻断断言，实测 PASS。
