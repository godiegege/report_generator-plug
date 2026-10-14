# 06：旧出具入口转入报告包模块

Status: resolved

## 目标

在 `modEmissionReportCore.bas` 中将旧按编号导出 PDF 宏入口 `ExportNumberedPdfReports` 转入报告包执行模块（调用 `modReportPackage.ExecuteReportPackage(ThisWorkbook, "BATCH")`），消除绕过报告包流程的平行导出实现，统一生成批次、产物清单与终态记录，符合 ADR-0001 要求。

## 验收项

- [x] `ExportNumberedPdfReports` 委托至 `modReportPackage.ExecuteReportPackage(ThisWorkbook, "BATCH")`。
- [x] 移除 `ExportNumberedPdfReports` 内重复的门禁校验、无批次导出与无日志判定逻辑。
- [x] 兼容旧宏入口绑定的同时，确保生成统一批次、产物清单与终态记录。
- [x] 现有全部自测通过并增加针对性断言。

## Comments

- `modEmissionReportCore.bas` 中的 `ExportNumberedPdfReports` 已精简为直接调用 `modReportPackage.ExecuteReportPackage(ThisWorkbook, "BATCH")`，移除了原本逾百行的重复重算、残留外链、预检与未记录批次的导出逻辑。
- 在 `modReportPackageSelfTest.bas` 的 `RunReportPackageSeamSelfTests` 中补充断言，验证通过旧入口触发时正确生成报告包执行日志与终态状态。
- 全部 14 项自测套件运行通过。
