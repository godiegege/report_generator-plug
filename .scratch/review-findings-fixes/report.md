# 第二轮审查发现：逐条复核与修复

日期：2026-09-22。基准：`8e4b151`。
复核记录见 `../review-findings-assessment/assessment.md`，本文件只记本轮修复与验证。

## 逐条结论

| 原发现 | 复核 | 处理 |
| --- | --- | --- |
| Spec 1（P2）列向截断提示被移除 | 不成立 | 不修。`RIGHT_COLS` 只控表头行的横向遍历，向下遍历只用表头自身覆盖的列；隔开的设备表由外层按自己的表头单独识别（探针 `sideTable` 10 项阻断）。删除旧打印区误报符合 CONTEXT.md L31。 |
| Spec 2（P3）伪表头边界比规格宽 | **成立，实为 P2 回归** | 已修。边界表头新增“同行左侧须有名称列”守卫。 |
| Spec 3（P3）截断诊断串 | 部分成立 | 已修。行截断与右侧列预算无关，`RIGHT_COLS` 是陈旧信息，删除；校验路径改输出实际窗口末行 `SCAN_LAST_ROW`。 |
| Standards 硬违规：自测直调私有过程并断言内部计数 | 成立 | 已修。校验路径改走区段级公开入口，只断言报告校对表的结果行。 |
| CONTEXT 格式不一致 | 不成立 | 不修。同文件已有独立补充段与硬换行。 |
| 合并列范围重复 | 部分成立 | 已修其中的名称列左查重复；两个旧调用方手算合并范围未动。 |
| 8 参 / 4 个 ByRef | 属实但非缺陷 | 不改签名。诊断串改用调用方已有的 `scanLastRow`，不再增加出参。 |
| 边界查找重复解析 | 属实 | 不改。无性能测量支持“预算约翻倍”，且 CONTEXT.md L28 未禁止。 |
| 自测未接聚合器 | 成立 | 已修。`RunCalibrationScanBoundarySelfTests` 接入 `RunAllDeviceExpiryTests`。 |

## 回归的实际范围（两条路径都受影响）

原报告只有自动更新路径的探针证据。本轮用只驱动区段级校验入口的探针
`modNoteFixtureProbe.bas` 补了校验路径，夹具为 B 列设备名齐全、C4:C9 与 C11:C13
共九个过期日期、C10 为“有效期见附页”：

| 路径 | 去掉边界守卫 | 工作区（已修） |
| --- | ---: | ---: |
| 自动更新 `ExecuteDeviceExpiryRefresh` | 6 阻断（漏 C11–C13） | 9 阻断 |
| 有效期校验 `ScanCalibrationValidityInRecordSection` | 6 阻断（漏 C11–C13） | 9 阻断 |

结论：回归同时命中两条出具门槛，不止自动更新。

## 修复内容

1. `modDeviceExpiryRefresh.ResolveCalibrationScanWindow`：只有同一行左侧带名称列的
   有效期表头才开新表。依据是 CONTEXT.md L22——设备名取有效期列前方同行的名称列，
   没有名称列的表头下方任何填写都取不到设备名、本就不参与校准判断，把它当成新表
   只会把上一张表提前截断。
2. `modEmissionReportCore`：抽出 `FindEquipmentNameHeaderColumn`，边界判定
   （`CalibrationHeaderHasNameColumn`）与设备名判定（`CalibrationExpiryRowHasEquipmentName`）
   共用同一套列定位；后者保留“多个名称列时逐列向左找非空值”的原口径。
3. 截断诊断串去掉 `RIGHT_COLS`；校验路径改输出 `SCAN_LAST_ROW=<实际窗口末行>`。
4. `RunCalibrationScanBoundarySelfTests`：校验路径改走公开入口
   `ScanCalibrationValidityInRecordSection`，断言只看报告校对表的截断警告数、
   超时行数与阻断数；夹具新增“有效期见附页”附注用例（两台过期设备）。
5. `RunAllDeviceExpiryTests` 接入边界自测。
6. 撤销 `RunReportProofreading` 的 Public 改动——没有调用方需要它；
   `verify-workbook.ps1` 的包装函数是追加进同一模块的，Private 即可调用。
7. CONTEXT.md L31 补记“表头须有名称列”这条边界口径，避免代码与领域模型脱节。

## 验证（隔离 Excel COM，导入工作区源码）

- 离线自测门禁 13 项全 PASS，退出码 0（`run-selftests.ps1` / `selftests.json`）：
  原有 11 项 + `RunCalibrationScanBoundarySelfTests` + `RunAllDeviceExpiryTests`。
- 边界探针全 PASS（`boundary-probes.json`）：`RunBoundaryBugProbes3`、
  `RunBoundaryBugProbes`、`RunCalibrationScanBoundarySelfTests`；
  `RunReviewFindingProbe` 的 note 场景由 6 阻断恢复为 9，与 baseline 一致。
- 变异验证（`run-mutant-boundary.ps1`）：去掉边界守卫后
  `RunCalibrationScanBoundarySelfTests` 报 `自动更新阻断数错误：0`，
  校验路径探针由 9 降为 6——新增用例确为有效回归测试。
- `git diff --check` 无错误；两个 PowerShell 运行器语法检查通过。
- 未运行业务工作簿，未改附件；本轮只改源码与 CONTEXT.md。

按仓库约定，实现完成后视为待 Codex Review，不声称已通过审查。
