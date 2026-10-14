# 05：批量与单份出具完成及失败时保存终态日志与产物信息

Status: resolved

## 目标

在 `modEmissionReportCore.bas` 的 `ExecuteBatchReportPackageCore` 和 `ExecuteSingleReportPackageCore` 中，在登记产物和终态（`MarkReportPackageCompleted`）之后，调用 `PersistDeliveryWorkbookLog ThisWorkbook` 将终态与产物信息落盘；并在 `ErrorHandler` 登记失败（`MarkReportPackageFailed`）后调用 `PersistDeliveryWorkbookLogQuietly ThisWorkbook`，防止关闭工作簿后磁盘日志停留在 STARTED 状态。

## 验收项

- [x] `ExecuteBatchReportPackageCore` 正常完成后调用 `PersistDeliveryWorkbookLog ThisWorkbook`。
- [x] `ExecuteBatchReportPackageCore` 异常处理中调用 `PersistDeliveryWorkbookLogQuietly ThisWorkbook`。
- [x] `ExecuteSingleReportPackageCore` 正常完成后调用 `PersistDeliveryWorkbookLog ThisWorkbook`。
- [x] `ExecuteSingleReportPackageCore` 异常处理中调用 `PersistDeliveryWorkbookLogQuietly ThisWorkbook`。
- [x] 现有全部自测通过。

## Comments

- 在 `modEmissionReportCore.bas` 的 `ExecuteBatchReportPackageCore` 正常完成处添加 `PersistDeliveryWorkbookLog ThisWorkbook`，在 `ErrorHandler` 处添加 `PersistDeliveryWorkbookLogQuietly ThisWorkbook`。
- 在 `ExecuteSingleReportPackageCore` 正常完成处添加 `PersistDeliveryWorkbookLog ThisWorkbook`，在 `ErrorHandler` 处添加 `PersistDeliveryWorkbookLogQuietly ThisWorkbook`。
- 保证终态状态与产物记录及时落盘，避免退出工作簿时丢失终态日志。自测通过。
