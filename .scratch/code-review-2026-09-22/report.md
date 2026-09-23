# 代码审查（第三轮）：附注回归修复

日期：2026-09-22。对象：工作区未提交改动 vs HEAD `8e4b151`（`git diff HEAD`，6 文件，+140/−77）。
本轮改动是上一轮审查确认的 P2 回归（"有效期见附页"类附注被当作新表头、提前截断设备表致漏检）的修复轮。
方法：双轴并行子代理审查（标准轴 + 规格轴），主代理核实证据，不合并、不重排两轴发现。

## Standards

硬违规：未发现。

事实错误（低危）：

- 三处新增引用 "CONTEXT.md L22" 均错行：`modEmissionReportCore.bas:7637` 注释、议题 02 L57、`review-findings-fixes/report.md:36`。L22 是"车辆型号"条目；"名称/设备名称/仪器名称列"规则实际在 L28。另 `:6296` 注释写 "L28-35"，本 diff 把段落延至 L36，行号已漂移。建议改引术语名而非行号。
- 主代理核实：`CONTEXT.md L22` 式引用在核心模块共 18 处，绝大多数早于本 diff——术语段在旧版位于 L22，文件增长后整体漂移（HEAD 版该术语已在 L28）。本轮三处是沿用失效惯例，属既有技术债，不算本轮新错，但强化了"改引术语名"的必要性。

判断题（Fowler 嗅探，均"可能"）：

1. **Duplicated Code**：同一问题码 `CALIBRATION_SCAN_WINDOW_TRUNCATED` 的 Actual 诊断串两处手拼且已分叉——自动更新路径仅 `DOWN_ROWS=40`（`modDeviceExpiryRefresh.bas:3702`，仍无实际边界值，原 P3 只修了校验路径），校验路径 `DOWN_ROWS=…; SCAN_LAST_ROW=…`（`modEmissionReportCore.bas:6820`）。宜提取共享构造、统一格式。
2. **Mysterious Name**：`run-head-probes.ps1` 基准已固定 `6cfd64c`、不再对比 HEAD，文件名与默认输出 `head-results.json` 名不副实（assessment.md 已声明系有意固定，属已知权衡）。
3. **Duplicated Code 残留**：合并区归一化（`MergeCells`→`MergeArea.Cells(1,1)`）在 `:7668` 与 `:7691` 重复（fix report 已声明仅部分修复、旧调用方未动）。

合规确认：自测改走公开入口（`ExecuteDeviceExpiryRefresh` / `ScanCalibrationValidityInRecordSection`）、删除私有计数与日期数断言，符合技术设计 §14 L161；`ScanCalibrationValidityInRecordSection` 转 Public 有真实调用方（`:6180` 既有 + `:6730` 自测），非 Speculative Generality；与 ADR-0001 无冲突；CONTEXT.md 新增边界口径用词符合术语表、未用"避免"同义词；议题更新追加在 `## Comments` 下、Status 未动，符合 issue-tracker.md；ps1 补 UTF-8 BOM 利于 PS5.1 读中文注释，非违规。

## Spec

修复声明 1–7 与 diff 逐条相符，未见断言弱化：期望值改动均有依据（dateCount=0 时校验兜底"未识别到日期"按错误阻断补位；末例 (0,2)→(0,1) 反而强化"第二表自身过期须阻断"）；附注用例在变异下必失败（兜底 1 ≠ 期望 2），`run-mutant-boundary.ps1` 守卫串与源码逐字一致；`selftests.json` 13 项、`boundary-probes.json` note=9 与"验证"节自洽；`run-head-probes.ps1` 固定 `6cfd64c` 基准已由 assessment.md L7 声明，非 scope creep。

发现（按严重度）：

1. **（实现可能不对，P2 残留）** 守卫实现为"同行左侧存在名称表头文本"（`FindEquipmentNameHeaderColumn`，`modEmissionReportCore.bas:7640-7653`），弱于 CONTEXT.md L32"同一行左侧有设备名称列"的结构含义：附注行左侧若恰有含"设备名称"字样的文本（如标签行"设备名称：XX"），守卫误通过、截断回归复现；名称表头与有效期表头不同行（多行表头）的真表也会被拒判。夹具未覆盖这两种形状。主代理核实：守卫确为同行文本匹配，两种形状确实未覆盖。
2. **（缺失，P3）** 议题 02 L53 要求诊断串输出"实际边界值"，但自动更新路径 `BuildScanWindowWarningIssue`（`modDeviceExpiryRefresh.bas:3700-3702`）现仅剩常量 `DOWN_ROWS=40`，仍无实际值；仅校验路径有 `SCAN_LAST_ROW`（report 声明 3 已自认部分修复）。
3. **（scope creep，P3，仅文档性）** `RunReportProofreading` 新增注释块（`:5494-5495`）不在"修复内容"1–7 内（声明 6 只提撤销 Public）。
4. **（实现可能不对，P3）** 新增注释引用"CONTEXT.md L22"（`:7637`、议题 02 L57、report 声明 1），L22 实为"车辆型号"，名称列口径在 L28；`:6296` 引"L28-35"漏掉 L36"自动更新与有效期校验共用这一边界"句。与标准轴独立重合。

## 主代理独立核对

- 验证产物与修复报告声称一致：`selftests.json` 13 项全 PASS（含边界自测与聚合入口）；`boundary-probes.json` baseline=9 / note=9 / sideTable=10；变异验证去掉守卫后校验路径 9→6、自测报"自动更新阻断数错误：0"（`validation-path-mutant.json`），新增用例确为有效回归测试。
- 上一轮 P2 主回归（纯附注截断致漏检）确已修复，两条路径均有探针与自测守住。

## 汇总

Standards 4 项（0 硬违规；1 事实错误 + 3 判断题），轴内最重：CONTEXT.md L22 引用错行（低危，多为既有技术债沿用）；Spec 4 项（1 × P2 残留 + 3 × P3），轴内最重：边界守卫按同行文本而非结构判"名称列"，"附注行左侧恰有名称字样文本"与"多行表头"两种形状未覆盖（发现 1）。两轴独立重合：CONTEXT.md 行号引用失效，建议统一改引术语名。
