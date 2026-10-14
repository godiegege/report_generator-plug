# 07：失败路径记录应用程序恢复错误

Status: resolved

## 目标

在 `modEmissionReportCore.bas` 的报告包执行异常处理（`ExecuteBatchReportPackageCore`、`ExecuteSingleReportPackageCore` 和 `ExecuteCustomLinksReportPackageCore` 的 `ErrorHandler`）中，捕获 `modOfficeSafety.RestoreExcelState` 应用程序恢复错误，作为次要问题附加到终态失败记录中，避免吞掉计算模式、事件通知或宏安全设置恢复失败，符合技术设计 line 99 要求。

## 验收项

- [x] `ExecuteBatchReportPackageCore` 失败分支捕获 `RestoreExcelState` 错误，附加到 `Detail` 并写入终态日志。
- [x] `ExecuteSingleReportPackageCore` 失败分支捕获 `RestoreExcelState` 错误，附加到 `Detail` 并写入终态日志。
- [x] `ExecuteCustomLinksReportPackageCore` 失败分支捕获 `RestoreExcelState` 错误，附加到 `Detail` 并写入终态日志。
- [x] 恢复失败不替代主错误，主错误与恢复错误均在日志与提示中可观察。
- [x] 现有全部自测通过并增加针对性断言。

## Comments

- 在 `ExecuteBatchReportPackageCore`、`ExecuteSingleReportPackageCore` 及 `ExecuteCustomLinksReportPackageCore` 的 `ErrorHandler` 中，在调用 `RestoreExcelState` 时捕获异常描述 `restoreFailureText`，并在 `MarkReportPackageFailed` 时将其作为次要问题附加在主错误后（如 `Main error; Excel 状态恢复失败：...`），写入报告包执行日志并落盘保存。
- 在 `modReportPackageSelfTest.bas` 的 `RunReportPackageSeamSelfTests` 中增加注入无法恢复的 Office 状态（非法的 AutomationSecurity 与 Calculation）断言，验证 `RestoreExcelState` 正确报错且恢复错误与主错误均被保留在终态记录与报告包执行日志中。
- 全部 14 项自测套件运行通过。
