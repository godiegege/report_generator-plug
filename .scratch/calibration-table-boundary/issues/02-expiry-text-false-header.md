# 02：有效期数据文本被误判为下一表头，静默漏检过期设备

Type: bug

Status: resolved

Review: 待 Codex Review

## 原因与修复

`ResolveCalibrationScanWindow` 原先先做表头子串匹配，再判设备日期候选，
导致“有效期至2024-01-01”等数据文本提前结束本表扫描。
改为先调用 `IsCalibrationExpiryScanCandidate`；仅非候选单元格才通过
`ElseIf` 判定下一表头。保留真实第二表头、隐藏行、合并单元格和窗口上限规则。

在 `RunCalibrationScanBoundarySelfTests` 中保留三组回归：孤立文本有效期、
文本有效期后仍有设备、带说明文字的有效期。两条路径分别断言过期设备阻断数量，
有效期校验同时断言日期数与过期数。夹具留空设备编号以避免依赖外部查询。

## 验证

2026-09-21，使用独立 Excel COM 实例、新建临时工作簿和工作区 VBA 模块实测：

| 既有探针 | 修复前 | 修复后 |
| --- | --- | --- |
| 孤立伪表头设备 | 0，漏检 | 1 |
| 伪表头切表 | 6，漏检 | 10 |
| 真实第二表头 | 9 | 9 |
| 带说明文字的有效期 | 6，漏检 | 10 |

- 四个缺陷探针及八个原有边界探针全部通过。
- 扩展的 `RunCalibrationScanBoundarySelfTests` 通过，验证两条路径均保留阻断。
- 新增阻断断言在修复前失败：`自动更新遗漏了过期设备阻断：0`。
- 验证脚本 PowerShell 语法检查及 `git diff --check` 通过。
- 验证期间修正了测试辅助函数的参数误用：关闭扫描诊断会让原有窗口警告断言失败，
  已恢复默认扫描诊断；最终结果见下方 after 文件。
- 仅修改源码及回归测试，未更新业务工作簿。

运行器：`../verify-candidate-first.ps1`。
结果：`../candidate-first-before.json`、`../candidate-first-after.json`。

## Comments

用户要求核实 Bug #1，存在则修复；本次已复现并实施最小生产代码修复。

2026-09-22 第二轮审查（`../../review-wb-compare/report.md`）：候选优先修复与三组
回归复核属实，`RunBoundaryBugProbes3` 等动态探针复跑全 PASS，本议题复核通过。
发现回归（P2，探针证据 `../../review-findings-assessment/`）：边界表头判定用弱
谓词 `IsCalibrationHeaderText`（纯子串），与外层强谓词不一致——有效期列填
"有效期见附页"等无日期语义的附注文本时被当作新表边界提前截断，伪表头又因缺
设备上下文关键词不被外层认领，其下方设备静默漏检（夹具 9 错误 → 6，0 警告；
HEAD 代码 9 全检出）。设备名称完整也触发，建议边界改用强谓词或要求该行无设备名，
并补自测夹具。另：截断警告诊断串未输出实际边界值，排查价值有限（P3）。
