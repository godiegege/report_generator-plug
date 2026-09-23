# 第四轮审查：第三轮修复复核

日期：2026-09-22。对象：工作区未提交改动 vs HEAD `8e4b151`（`git diff HEAD`，6 文件）。
方法：双轴并行（标准轴子代理 + 规格轴主代理逐条核实），独立复跑验证，不合并、不重排两轴发现。

## 逐条结论（针对送审四条发现）

| 发现 | 结论 | 依据 |
| --- | --- | --- |
| (c) P2 残留：守卫弱谓词——多行表头真表被拒判 | **已修复，验证充分** | 见下 1 |
| (c) P2 残留：附注行左侧恰有名称字样文本时误通过 | **论证成立，维持不改可接受** | 见下 2 |
| (a) P3：自动更新诊断串仍无实际值 | **已修复，运行时探针证实** | 见下 3 |
| (b) P3：RunReportProofreading 注释块未声明 | **已按声明处理，可接受** | 见下 4 |
| (c) P3：CONTEXT.md 行号引用 | **代码两处已修；议题新增段仍引 L22（残留）** | 见下 5 |

### 1. 多行表头真表被拒判——已修复

`FindEquipmentNameHeaderColumn` 读表头文本前先归位到合并区左上角
（modEmissionReportCore.bas:7663-7665）；`CalibrationHeaderHasNameColumn` 对表头自身
同样归位（:7685-7686）；`CalibrationExpiryRowHasEquipmentName` 归位（:7708-7709）。
边界守卫生效于两条路径（自动更新 modDeviceExpiryRefresh.bas:2599、校验路径经共用
`ResolveCalibrationScanWindow`，modEmissionReportCore.bas:6812）。

夹具（:6680-6690）B86:B87 纵向合并「仪器名称」、有效期表头 C87、设备第 88 行，
断言 0 截断警告、2 阻断。本轮独立验证：

- 隔离 Excel COM 复跑 `RunCalibrationScanBoundarySelfTests` + `RunAllDeviceExpiryTests`
  全 PASS（`verify.json`，退出码 0）。
- 变异复核：把合并归位改回直接读表头行后，边界自测立即
  `FAIL: 自动更新扫描截断警告数错误：1`（`mutant-merged-header.json`）——
  夹具确为有效回归测试，非恒真断言。

### 2. 附注左侧含名称字样文本——round3 的「不成立」论证核实成立

守卫确实会误通过（`IsEquipmentNameHeaderText` 子串匹配），但该文本同时命中外层
`CalibrationHeaderHasEquipmentContext` 的「设备」关键词（±2 行/±8 列窗口，
:6600），外层弱分支（:6560-6566）会把这处认成自己的表头并独立扫描；其下方行经
同一套名称列定位取设备名、照常参与校准判断。截断与认领一致，不产生静默漏检。
改严守卫会重新造出「能当表头、其下却取不到设备名」的表。维持不改成立。
残留：该形状仍无夹具覆盖（记录性，非代码缺陷）。

### 3. 诊断串实际值——已修复

`CollectExpiredFromHeader` 第一处截断时记
`HEADER=<表头地址>; DOWN_ROWS=<n>; SCAN_LAST_ROW=<实际窗口末行>`
（modDeviceExpiryRefresh.bas:2651-2660），经 `CollectExpiredDevicesInSection`
透传 `BuildScanWindowWarningIssue`（:331-332、:3716）。校验路径 :6833-6834 同口径。
运行时探针（`modRound4DiagProbe.bas`，C3 表头 + 第 50 行设备触发截断）实测
Actual 含 `HEADER=C3` 与 `SCAN_LAST_ROW=43`（=3+40），不再是裸常量串
（`diag-probe.json` PASS）。议题 02 L53「输出实际边界值」两条路径均满足。

### 4. RunReportProofreading 注释块——声明处理可接受

注释（:5494-5495）确在本 diff 且不在第二轮声明 1–7 内；round3 报告「声明」节补记，
并逐句核对过程体。本轮抽查扫描过程体（5496-5672）：`MsgBox`/`.Save`/
`ScreenUpdating`/`Calculate` 均 0 处，注释与实现一致，纯文档性、无行为影响。

### 5. CONTEXT.md 行号引用——部分修复

- 已修：:7650 引 L28（名称列口径确在 L28）；:6296 引 L28-36（L36「自动更新与
  有效期校验共用这一边界」已核对）。
- **残留**：议题 02 本 diff 新增段（L57）仍写「依据 CONTEXT.md L22」——L22 是
  「车辆型号」，规则在 L28。round3 的「未处理」豁免只覆盖 14 处旧引用，不含这条
  本轮新写文本；且 round3 报告 L42 声称「把注释里的 L22 改为 L28」实际只改了代码，
  议题未改、声明未提。低危（仅 .scratch 记录），建议改引 L28 或术语名。

## Standards（子代理独立报告，摘要）

硬违规 1：议题新增段 L22 引用失准（与发现 5 重合）。判断题（均疑似）：
合并归位一行式三处重复；`scanWindowDiagnostic` ByRef 三层透传、
`CollectExpiredFromHeader` 13 参（round2 已声明不改签名）；诊断串分号拼接
（与既有 `issue("Actual")` 惯例一致）；`run-head-probes.ps1` 基线钉死 `6cfd64c`
名不副实（assessment.md L5-7 已声明，属可复现性权衡）。
符合项：自测走公开入口只断言结果行、名称列定位单一来源、两处 Public 均有调用方、
CONTEXT.md 口径与代码一致。

## 验证记录（本轮独立执行，隔离 Excel COM，导入工作区源码）

- `run-verify.ps1` / `verify.json`：边界自测 + 聚合入口，全 PASS，退出码 0。
- `run-diag-probe.ps1` / `diag-probe.json`：诊断串探针 PASS。
- `run-mutant-merged-header.ps1`（复用 round3 运行器）/ `mutant-merged-header.json`：
  变异后 FAIL「自动更新扫描截断警告数错误：1」，夹具有效。
- 未运行业务工作簿，未改生产源码与附件；本轮只新增本目录记录与探针。

## 汇总

Spec 轴：4 条发现，3 条修复属实并经独立验证，1 条部分修复
（议题新增段 L22 引用残留，低危）；无新 P2。
Standards 轴：1 硬违规（同上残留）+ 4 判断题；轴内最重即该引用残留。
