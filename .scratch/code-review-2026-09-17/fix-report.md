# 2026-09-17 审查修复报告

- 对应审查：`.scratch/code-review-2026-09-17/review.md`（提交 7565b3d 双轴审查）
- 修复原则：仅按裁定执行最小修复，**所有既有功能行为不变**
- 验证：`fix-results-2026-09-17.json`（10 项 VBA 自测 + 3 项基线探针全 PASS）

## 一、采纳并已修复

### 1. 删除两处 `IsDate` 文本分支（裁定 ①③④⑧⑨⑪ 的共同根因）

`modEmissionReportCore.bas`：

- `CalibrationExpiryCellHasDateSemantic`：删除「`IsDate(valueText)` → `CDate` → 年份 2000–2099 窗」整段（原 ~L6338-6350）。
- `TryParseCalibrationExpiryValue`：删除同构分支（原 ~L6445-6458）。

理由（裁定实测结论）：文本「2023-01-01」本就被既有 ISO 正则（`ExtractDatesFromText`）解析，两段分支在整个仓库零覆盖、零必要性；删除后「2-3」「1/2」「2/29」等无年份、区域敏感文本重新被排除，消除三套年份上限口径并存（`PROOF_MIN_YEAR = 2000`、`>1 And <100000`、2000–2099），且使台账复判与记录单检查的解析规则重新归一。

### 2. 按裁定 ⑥ 补 E8D2 测试缺口

`modDeviceExpiryRefreshSelfTest.bas` 新增 E8D2（位于 E8D 与 E9 之间）：**普通格式（General）单元格以撇号前缀手工输入文本日期**（非 `NumberFormat="@"`），覆盖扫描与台账读取的 vbString 分支：

1. 首轮：识别过期 → 恰好查询一次 → 写回；
2. 换设备：走同日期换设备流程——新设备不能沿用旧设备依据，须**自证查询一次**（返回同日不写回、不阻断；与 `Round3SameDateReplaceProbe` step2 `queries=1` 同口径）；
3. 存盘重开：台账保留，查询次数为 0，不阻断。

### 3. 按裁定 ⑦ 建立本轮独立记录

本目录新增 `fix-report.md`（本文）、`fix-results-2026-09-17.json`（本轮全量回归原始结果），不再把结果覆盖写入旧轮次目录。

## 二、诊断记录（E8D2 首次运行失败 → 修正）

E8D2 首跑失败于「换设备后查询次数须为 0，当前=1」。诊断探针（`modE8D2Probe.bas` + `run-e8d2-probe.ps1`，保留在本目录作证据）转储确认：

- 首轮写回后单元格变为真实日期序列（`V2=46647`），重录撇号文本后扫描解析 `2027-09-17` 正常；
- 第二轮的 1 次查询来自 `IsCellHoldingReplacedDeviceOldDate`（modDeviceExpiryRefresh.bas L2582-2587）设计的换设备分支：单元格现值等于旧台账写回日期且设备身份改变时，即使日期有效也进入查询流程，由新设备自证（查询返回同日 → 「日期相同，未更新」→ 通过并绑定新设备）；
- 对照 `Round3SameDateReplaceProbe` 记录（`step2_queries=1`，其后轮次与重开 `queries=0`）及 E8D 原版（换设备步**无**查询计数断言，仅重开步断言 0），确认「换设备轮查询一次」是既有设计口径，首版 E8D2 的 `=0` 断言写错了预期。

处置：修正 E8D2 该断言为 `=1` 并注明口径来源；重开步 `=0` 断言保留（这才是台账跨重开保留的 P1 验证点）。

## 三、保留不变（按裁定明确不做）

- 未新增 M/d/yyyy 显式正则：修复后写入侧统一 `yyyy-mm-dd`（走既有正则），仅当确认存在历史 en-US 机器写出的文本日期时另行处理；
- `TryParseCalibrationExpiryValue` 保持 Public（裁定 ⑩：机械前提，不算蔓延）；
- 年月兜底（`TryParseYearMonth`）与其余解析分支一律未动；
- 「同日期换设备须自证查询一次」的既有设计行为未改。

## 四、验证结果（2026-09-17 本轮实测）

| 测试 | 结果 |
|---|---|
| RunDeviceExpiryRefreshSelfTests（含新增 E8D2） | PASS |
| RunDeviceRefreshWorkflowSelfTests | PASS |
| RunReportProofreadingCacheSelfTests | PASS |
| RunQueryCredentialSecuritySelfTests | PASS |
| RunAdapterControlledTests | PASS |
| RunBudgetControlledTests | PASS |
| RunAdapterInfoTests | PASS |
| RunEmbeddedBridgeScriptSelfTests | PASS |
| RunCalibrationBridgeProcessSelfTests | PASS |
| RunReportPackageSeamSelfTests | PASS |
| FixCrossRoundExpiry | nextRoundQueries=0;afterManualEditIssues=0 |
| FixLargeScopeCache | normalScopeCacheable=True;normalScopeReused=True |
| FixReopenExpiry | writtenCell=reopenedCell=2027-09-17;reopenedQueries=0 |

- `python tools/build_bridge_script_module.py --check`：一致（SHA-1 b4f99633…，与修复前相同）。
- `git diff --check`：无空白/语法告警；三个 `.bas` 文件保持纯 CRLF。
- 说明：首轮回归因 C:/D: 盘满报「内存或磁盘空间不足」，属环境问题；磁盘恢复后重跑通过，与代码无关。
