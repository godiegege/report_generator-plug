# 代码审查报告（第二轮，2026-09-22）

## 范围与方法

- 基准：HEAD `6cfd64c`，审查工作区未提交改动（`git diff HEAD`：CONTEXT.md +6、modDeviceExpiryRefresh.bas +67−8、modEmissionReportCore.bas +158−5；`git diff --cached` 为空）。`AGENTS.md`、`clsReportProofreadChangeTracker.cls` 的 M 标记为 CRLF 行尾幻影，内容 diff 为空。
- 规格：`.scratch/calibration-table-boundary/issues/01、02、03`（均"待 Codex Review"，本报告即该复核）+ CONTEXT.md L28-35。
- 工作簿比对：附件 `19753-2024混动报告-…-有效期修复.xlsm`（sha256 `f5e09903…`，只读副本 `.scratch/review-xlsm-sample.xlsm`）内嵌 41 个 VBA 模块全部提取（`extract_all.py` → `comparison.json`）：11 个标准模块与仓库工作区源码规范化后逐字一致；`clsReportProofreadChangeTracker` 仅差 VBE 导出文件头，代码一致。上一轮报告的 P1（附件落后于仓库修复）已由议题 03 交付解决。
- 动态探针：隔离 Excel 导入工作区源码，`RunBoundaryBugProbes3`、`RunBoundaryBugProbes`、`RunCalibrationScanBoundarySelfTests` 全部 PASS（`workspace-tests-review2.json`）。首次运行因 C:/E: 盘瞬时占满报"内存或磁盘空间不足"，空间恢复后重试通过，与代码无关。
- 上一轮 P1 复核：附件三入口 PASS 证据（`delivered-workbook-tests.json`）与本次独立提取、动态运行相互印证。

## Standards

硬违规 1 项：

1. **[硬] 技术设计 §14 违反（modEmissionReportCore.bas 自测 hunk）**：`2026-08-25-report-package-reliability.md:161`"测试只针对公开行为，不断言私有过程"。`AssertCalibrationScanBoundaryCase` 直调 `Private ScanCalibrationDatesFromHeader` 并断言内部计数 `dateCount`/`expiredCount`。缓解：刷新路径一半经 Public `ExecuteDeviceExpiryRefresh`；仓库既有自测有同类做法，但规范在文。

判断题 5 项（基线坏味道，均非硬违规）：

2. **CONTEXT.md 格式不一致**：新增 L31-35 段落无"**术语**：…+_避免_"结构且硬换行成 6 行，全文件其余条目均为单物理行。domain.md 只约束用词不约束格式。
3. **Duplicated Code**：firstCol/lastCol 合并区计算在 `ResolveCalibrationScanWindow`、`CollectExpiredFromHeader`(L2630)、`ScanCalibrationDatesFromHeader`(L6768) 三处同形；"MergeArea 归一 + 按地址 Dictionary 去重"亦重复，宜提取。
4. **Data Clumps**：`ResolveCalibrationScanWindow` 8 参含 4 个 ByRef 出参结伴传递，可捆为窗口上下文（与仓库既有风格一致）。
5. **预算权衡**：边界遍历后调用方再遍历同一区域；`IsCalibrationExpiryScanCandidate` 与 `CollectExpiredFromCell` 均走无缓存解析，同一格解析两遍，边界查找预算消耗约翻倍。CONTEXT.md L28 未禁止，属可接受权衡。
6. **自测放置与接入**：自测放进 2 万行生产模块而非专用自测模块（根因：`PrepareProofreadingSheet`/`AssertProofreadingCacheCondition` 为 Private）；`RunCalibrationScanBoundarySelfTests` 未接入 `modDeviceExpiryRefreshSelfTest.RunAllDeviceExpiryTests` 聚合器（既有惯例是 PowerShell `Application.Run` 外部驱动，本轮已实际跑通，非死代码，但聚合器日常运行不覆盖它）。截断计数对刷新 issues 与结果表两套表示各写一遍；夹具跨用例顺序变异，脆弱。

无发现项：`ScanCalibrationDatesFromHeader` 行为收紧与新 CONTEXT.md 段落一致；`IsCalibrationExpiryScanCandidate` 紧邻解析器放置、枚举不跨模块有注释理由；超时只置标志交调用方登记阻断，符合 L28"扫描未完成只登记并阻断"。

## Spec

总体：issue 01（共用边界、枚举不外露、双路径接入）、issue 02（候选优先 + 三组回归）、issue 03（工作簿同步）均已落实；L28 超时语义未破坏；无范围蔓延。

发现 4 项（主会话已逐条源码复核，第 2 项经动态探针证实为回归）：

1. **[P2] 列向截断提示被移除（modDeviceExpiryRefresh.bas:2555-2604）**：旧代码在 `sectionLastCol > 表头+8` 时发窗口截断警告；新代码静默钳制 `scanLastCol = sectionLastCol`，截断仅由行方向 `lastEquipmentRow` 驱动。区段右缘外（表头右侧 8 列之外）的设备列不再有任何提示。注意张力：新 CONTEXT.md L31 明确"不以打印区宽度判断"，而旧列向警告恰以打印区宽度（sectionLastCol）为依据，删除它符合新段落精神；残余风险是"设备数据在表头右侧 8 列之外"这一角落静默漏扫。建议要么按 L33"窗口外确有待检查项才提示"补列向实际填写范围探测，要么在 CONTEXT.md 段落写明列向按固定边距静默钳制。
2. **[P2·回归，动态探针证实] 附注文本切断设备表致静默漏检（modDeviceExpiryRefresh.bas:2587-2595）**：L32"下一处同列有效期表头归属新表"实现为"非候选才查表头"，而边界用的 `IsCalibrationHeaderText` 是弱谓词（纯子串），与外层表头发现用的强谓词 `IsCalibrationValidityHeaderCell`（要求设备上下文关键词）不一致。有效期列中"带设备名、无日期语义、含'有效期'的文本"（如"有效期见附页"）会被当作新表边界提前截断，且该伪表头因缺设备上下文关键词不会被外层循环认领——其下方真实设备行无人扫描、无任何警告。探针证据（`.scratch/review-findings-assessment/`）：夹具 10 行设备（C10 留空）基线 9 错误；C10 填"有效期见附页"后仅 6 错误、0 窗口警告，C11-C13 三台设备静默丢失；同一夹具 HEAD 代码 9 错误全检出——本次改动引入的回归。"设备名称不可能为空"的前提不豁免此场景（探针中每行都有设备名）。建议：边界表头判定改用与外层一致的强谓词（含设备上下文要求），或要求该单元格所在行无设备名。
3. **[P3] 截断警告诊断串信息量不足（modDeviceExpiryRefresh.bas:3696-3697、modEmissionReportCore.bas:6805）**：`Actual` 固定输出 `DOWN_ROWS=40; RIGHT_COLS=8`。复核修正：新语义下截断只在固定上限绑定时触发，该串仍属实（不是错误信息），但未输出 `lastEquipmentRow` 等实际边界值，排查价值有限，建议补充。
4. **[P3] 自测夹具对附注场景无回归覆盖**：`RunCalibrationScanBoundarySelfTests` 覆盖了伪表头日期文本，但未覆盖"无日期语义的附注文本"（发现 2 的触发形态），建议随发现 2 的修复补夹具。

## 结论

- Standards：6 项发现（1 硬违规：自测断言私有过程，违反技术设计 §14；其余为判断题）。
- Spec：3 项发现（0 缺失硬需求；最重为列向截断提示移除的规格张力，P2）。
- 附件工作簿：与仓库源码逐字一致，动态三入口 PASS，上一轮 P1 已解决；议题 01/02/03 可标记为已复核。
- 本次审查仅新增 `.scratch/review-wb-compare/` 证据与本报告，未修改生产代码。
