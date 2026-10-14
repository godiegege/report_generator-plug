# 04：设备名称读取支持纵向合并单元格，正确解析微粒计数分析仪编号

Status: resolved

## 目标

修复 `modDeviceExpiryRefresh.bas` 中的 `ReadDeviceNameAtRow`。读取设备名称单元格时，若属于合并单元格（`targetCell.MergeCells`），读取合并区域首格（`targetCell.MergeArea.Cells(1, 1)`），确保纵向合并的多行设备名称在非首行也能正确读出名称，进而正确触发微粒计数分析仪的出厂编号括号截取规则，避免将 CPC 附注一并送查。

## 验收项

- [x] `ReadDeviceNameAtRow` 检查单元格是否合并，若是则取合并区域首格。
- [x] 纵向合并的设备名称（如微粒计数分析仪跨多行）在每一行都能读出有效设备名称。
- [x] 微粒计数分析仪带括号 CPC 附注时，正确截取出厂编号主体送查。
- [x] 现有全部自测通过，新增纵向合并设备名称的自测断言。

## Comments

- 修改 `modDeviceExpiryRefresh.bas` 的 `ReadDeviceNameAtRow`，若单元格为合并单元格（`targetCell.MergeCells`），取 `targetCell.MergeArea.Cells(1, 1)`。
- 在 `modDeviceExpiryRefreshSelfTest.bas` 的 `RunDeviceExpiryRefreshSelfTests`（测试 J）中增加纵向合并单元格夹具测试断言，第二行正确读取微粒计数分析仪并截取查询编号送查，实测 PASS。
