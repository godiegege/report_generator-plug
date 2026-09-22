# 01：修复记录单设备有效期扫描窗口误报

Type: bug

Status: resolved

Review: 待 Codex Review

## 实现

`modDeviceExpiryRefresh.ResolveCalibrationScanWindow` 共用边界查找；
`modEmissionReportCore.IsCalibrationExpiryScanCandidate` 复用日期解析器的成功与拒绝原因，
不向其他模块暴露 VBA 枚举类型。自动更新与有效期校验均使用该边界。

## 验证

- 新增 `RunCalibrationScanBoundarySelfTests`，修复前在长记录单短设备表夹具失败：
  `自动更新扫描截断警告数错误：1`。
- 修复后 `RunCalibrationScanBoundarySelfTests`、`RunDeviceExpiryRefreshSelfTests`、
  `RunDeviceRefreshWorkflowSelfTests` 均 PASS。
- `RunReportPackageSeamSelfTests`、`RunReportProofreadingCacheSelfTests`、
  `RunBudgetControlledTests` 均 PASS，共执行并通过 6 项自测入口。
- 真实工作簿通过实际 `RunReportProofreading` 验证：窗口警告 3 → 0，问题数 10 → 7，
  `R320` 两条真实过期设备错误保留；扫描超时 0、隐藏 E7 结果行 0。
- 原文件不覆盖；交付文件为桌面同名前缀的 `-校对修复.xlsm`，保留隐藏报告修复。
- 详见 `../workbook-results.json` 与 `.scratch/scan-budget-decoupling/scan-boundary-*.json`。
- PowerShell 验证脚本语法检查、`git diff --check` 通过。
- 重新打开交付文件验证通过：两个模块除 VBE 自动调整的空白外与源码一致，临时
  验证入口未保留；窗口警告 0、超时 0、E7 结果 0、R320 真实错误 2。

## Comments

2026-09-21：用户接受设备表边界方案。

实现中跨模块引用枚举的两次编译尝试失败，最终使用核心模块内部的枚举与布尔接口，
最终执行结果以上述通过的自测为准。

2026-09-22 第二轮审查（`../../review-wb-compare/report.md`）：实现与验证声明复核
属实，动态三入口在隔离 Excel 复跑全 PASS，本议题复核通过。遗留判断题：边界查找
与调用方遍历同一区域且无缓存解析，预算消耗约翻倍（CONTEXT.md L28 未禁止）；
自测未接入 `RunAllDeviceExpiryTests` 聚合器。未修改查询服务配置与有效期业务门槛。
