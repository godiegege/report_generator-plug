# 规格说明：校对与出具缺陷修复（2026-10-13）

## 背景与目标

根据代码审查与复现反馈，修复校对与报告包出具链路中的 7 项缺陷（1 项 P1，6 项 P2）：
1. [P1] 相同 VIN 可绕过重复车辆阻断：`NormalizeVinForProof` 未移除不换行空格（NBSP，0xA0 / U+00A0），带该字符的同一 VIN 被识别为不同车辆并绕过重复校验与跨报告逻辑比对。
2. [P2] 样品数量无法解析时跳过数量校验：多车报告 `CheckSlotCompleteness` 中数量检查仅在 `sampleCount > 0` 时执行，无法解析（如空白或“4辆”）时跳过数量一致性校验。
3. [P2] 扫描预算包含其他校对操作耗时：`modEquipmentTableScan.GetCalibrationScanElapsedMs` 使用整轮墙钟耗时扣减查询耗时，仍包含了样车读取、结果登记与写回等其他校对工作时间，违反扫描独立计时要求。
4. [P2] 纵向合并设备名称导致查询编号错误：`modDeviceExpiryRefresh.ReadDeviceNameAtRow` 直接读取单元格未取合并区域首格，导致纵向合并的设备名称非首行返回空，无法触发微粒计数分析仪截取规则。
5. [P2] 单份和批量出具的终态日志未保存：批量出具和单份出具的产物与 COMPLETED 登记发生在最后一次 `SaveWorkbookOrRaise` 之后，且异常路径未保存失败日志，关闭工作簿后磁盘日志停留在 STARTED。
6. [P2] 旧出具入口仍绕过报告包流程：旧按编号导出入口 `ExportNumberedPdfReports` 自行导出并判定完成，缺少统一批次、产物清单和终态记录，违反 ADR-0001。应将兼容入口转入报告包模块。
7. [P2] 失败路径仍吞掉应用程序恢复错误：错误处理忽略恢复函数的错误，日志无法反映计算、事件或宏安全设置未恢复，违反技术设计 line 99 恢复错误记录要求。

## 议题清单

- `01-vin-nbsp-duplicate-bypass.md`: [P1] 相同 VIN 移除不换行空格，阻断重复车辆并参与跨报告比较
- `02-sample-count-unparsed-bypass.md`: [P2] 样品数量无法解析时执行数量校验并阻断
- `03-scan-budget-decouple-other-ops.md`: [P2] 扫描预算改为仅累计记录单单元格扫描耗时，解耦其他操作
- `04-vertically-merged-equipment-name.md`: [P2] 设备名称读取支持纵向合并单元格，正确解析微粒计数分析仪编号
- `05-persist-final-report-package-log.md`: [P2] 批量与单份出具完成及失败时保存终态日志与产物信息
- `06-legacy-export-route-to-report-package.md`: [P2] 旧出具入口转入报告包模块，统一批次、产物与终态记录
- `07-log-application-recovery-error-on-failure.md`: [P2] 失败路径记录应用程序恢复错误，避免吞掉计算、事件与宏安全恢复失败
