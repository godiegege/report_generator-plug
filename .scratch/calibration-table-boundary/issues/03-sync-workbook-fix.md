# 03：将有效期文本识别修复同步到附件工作簿

Type: bug

Status: resolved

Review: 待 Codex Review

## 范围与实现

用户明确设备名称不可能为空。本次仅处理名称完整时，旧版工作簿将
“有效期至2024-01-01”等文本误判为表头、漏检自身及后续过期设备的问题。

仓库已有候选优先修复，本次同步 `modDeviceExpiryRefresh` 及核心模块中配套的
双路径回归断言。未新增名称为空场景的业务逻辑，也未改动仓库生产源码。

交付桌面副本：`19753-2024混动报告-19753-2024-WLTC-20260901-新模块-有效期修复.xlsm`。
原工作簿不覆盖。通过 Excel 更新 VBA 后，仅将 VBA 工程部件写入原文件的副本。

## 验证

2026-09-22，重新打开交付文件，在内存中加入临时探针后运行：

- `RunBoundaryBugProbes3`：PASS，四个有设备名称的日期/表头场景通过。
- `RunBoundaryBugProbes`：PASS，八个既有边界场景通过。
- `RunCalibrationScanBoundarySelfTests`：PASS，自动更新与有效期校验双路径通过。
- VBA 模块总数保持 41，仅两个目标模块代码发生变化，且与仓库源代码一致。
- ZIP 部件逐项比较：仅 `xl/vbaProject.bin` 变化，其他部件内容完全相同。
- 原文件哈希与审查前一致；交付文件验证前后哈希一致，临时探针未写入文件。
- PowerShell、Python 语法检查及 `git diff --check` 通过。

首次中间文件保存因 Excel 不接受带正斜杠的输出路径失败；将路径转为 Windows
绝对路径后成功保存，以上结果均来自最终文件。

证据位于 `.scratch/review-20260922/delivery-verification.json` 和
`.scratch/review-20260922/delivered-workbook-tests.json`。

## Comments

用户在审查后要求修复附件未同步的问题，本次已交付修复副本，待 Codex Review。

2026-09-22 第二轮审查（`../../review-wb-compare/report.md`）：独立用 oletools 提取
交付文件全部 41 个 VBA 模块，与仓库工作区源码规范化后逐字一致（仅类模块 VBE
导出文件头差异），`RunBoundaryBugProbes3` 等三入口在隔离 Excel 复跑全 PASS，
上一轮 P1 确认已解决，本议题复核通过。
