# 01：相同 VIN 移除不换行空格，阻断重复车辆并参与跨报告比较

Status: resolved

## 目标

在 `modEmissionReportCore.bas` 的 `NormalizeVinForProof` 中移除不换行空格（`Chr$(160)` 与 `U("00A0")`），保证带该字符的 VIN 与无该字符的同一 VIN 规范化后完全一致，触发同一报告内样车槽位 VIN 重复阻断（`MULTI_VEHICLE_VIN_DUPLICATE`），并参与跨报告逻辑校对。

## 验收项

- [x] `NormalizeVinForProof` 显式替换 `Chr$(160)` 与 `U("00A0")` 为 `vbNullString`。
- [x] 多车报告同一 VIN 带 NBSP 时，依然被识别为重复并产生 `MULTI_VEHICLE_VIN_DUPLICATE` 阻断。
- [x] 现有全部自测通过，新增带 NBSP 的重复 VIN 夹具测试断言。

## Comments

- 在 `modEmissionReportCore.bas` 中的 `NormalizeVinForProof` 补充对 `Chr$(160)` 及 `U("00A0")` 的替换移除。
- 在 `RunMultiVehicleReportSelfTests` 的 `vin-duplicate` 步骤中增加带 NBSP 的样车 VIN 重复阻断断言，实测 PASS。
