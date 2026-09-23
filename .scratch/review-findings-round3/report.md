# 第三轮审查发现：逐条复核与修复

日期：2026-09-22。基准：工作区（`8e4b151` + 第二轮修复的未提交改动）。
本轮只复核四条新发现，并只修其中的代码问题。

## 逐条结论

| 原发现 | 复核 | 处理 |
| --- | --- | --- |
| 1（P2）边界守卫是弱谓词，弱于 CONTEXT.md L32 的结构含义 | **半条成立** | 已修根因：名称列定位补合并归位，并补自测夹具。 |
| 2（P3）自动更新路径的截断诊断串仍只有常量 DOWN_ROWS | 成立 | 已修。诊断串改带表头地址与实际窗口末行。 |
| 3（P3）`RunReportProofreading` 注释块未在第二轮声明 1–7 内 | 成立，但非代码缺陷 | 不改代码，见下方「声明」。 |
| 4（P3）新增注释的 CONTEXT.md 行号引用有误 | 成立 | 已修两处新增引用。 |

## 发现 1 的两半

**不成立的一半：附注行左侧恰有含「设备名称」字样文本时误通过。**
守卫确实会通过（`IsEquipmentNameHeaderText` 对「设备名称/仪器名称」是子串匹配）。
但同一段文本会让 `CalibrationHeaderHasEquipmentContext`（外层
`IsCalibrationValidityHeaderCell` 弱分支所依赖的 ±2 行 / ±8 列上下文扫描）命中
「设备」关键词，外层因此也把这处认成自己的表头并独立扫描；其下方的行再按同一套
名称列定位取设备名，照常参与校准判断。截断与认领一致，不产生第二轮那种静默漏检。
要把守卫改得比名称列定位更严，反而会重新造出「能当表头、其下却永远取不到设备名」
的表——那正是当前注释明确要避免的情形。故不改。

**成立且后果更重的一半：多行表头真表被拒判。**
根因不在守卫，在 `FindEquipmentNameHeaderColumn` 直接读 `ws.Cells(headerRow, c)`，
不做合并归位。多行表头常把名称列纵向合并（「设备名称」占两行、「有效期」写在下半行），
表头行上取到的是合并区的非左上角格，`.Text` 与 `.Value2` 都是空串，名称列因此不可见。

后果不止边界判定：`CalibrationExpiryRowHasEquipmentName` 是两条路径共同的校准门槛
（`TryGetCalibrationExpiryDateForValidation` → 自动更新的 `CollectExpiredFromCell`、
校验路径的候选判定都过它），这类真表里每一行都取不到设备名，**整张表静默跳出校准判断**。
这是第二轮改动之前就存在的缺陷；边界判定共用同一套定位之后把它一并暴露了出来。

修复按单源原则落在定位函数上：先归位到合并区左上角再读文本，边界判定与设备名判定
同时恢复。该改动对结果单调——只会让更多列被认成名称列，不会让原来认出的列消失。

## 修复内容

1. `modEmissionReportCore.FindEquipmentNameHeaderColumn`：读表头文本前先把单元格
   归位到合并区左上角。同时把注释里的 `CONTEXT.md L22` 改为 L28。
2. `modEmissionReportCore.RunCalibrationScanBoundarySelfTests`：新增「名称列纵向合并的
   多行表头」用例（B86:B87 合并「仪器名称」，有效期表头在 C87，设备在第 88 行，
   编号留空不触发查询），断言 0 条截断警告、2 条阻断。
3. `modDeviceExpiryRefresh`：`CollectExpiredFromHeader` 在第一处截断时记下
   `HEADER=<表头地址>; DOWN_ROWS=<n>; SCAN_LAST_ROW=<实际窗口末行>`，经
   `CollectExpiredDevicesInSection` 透传给 `BuildScanWindowWarningIssue`。
   区段级警告的 Location 只到区段，没有这条就定位不到是哪张表被截断。
4. `modEmissionReportCore` 第 6296 行注释：`CONTEXT.md L28-35` 改为 L28-36
   （「自动更新与有效期校验共用这一边界」在 L36）。

## 声明（发现 3）

`RunReportProofreading` 上方的两行注释（modEmissionReportCore.bas:5494-5495）确实
不在第二轮报告的声明 1–7 内。逐句核对过程体（5496-5672）：无 `MsgBox`、无 `.Save`、
无重算与界面状态改动，注释与实现一致，不是代码缺陷，本轮不动它，在此补声明。

## 未处理（超出本次发现范围）

`modEmissionReportCore.bas` 里另有 14 处 `CONTEXT.md L22` 属同一类陈旧引用：
CONTEXT.md 早期版本第 22 行确为「记录单设备校准有效期检查」，段落增补后该定义
已移到 L28。这些引用写下时是对的，随文档漂移失效，与本轮四条发现无关，未改。

## 验证（隔离 Excel COM，导入工作区源码）

- 离线自测门禁 13 项全 PASS，退出码 0（`../review-findings-fixes/run-selftests.ps1`）：
  含 `RunCalibrationScanBoundarySelfTests` 与聚合入口 `RunAllDeviceExpiryTests`。
- 变异验证（`run-mutant-merged-header.ps1` / `mutant-merged-header.json`）：把合并归位
  改回直接读表头行后，`RunCalibrationScanBoundarySelfTests` 报
  `自动更新扫描截断警告数错误：1`——上一张表的窗口一路延到第 88 行、凭空多出一条
  截断警告，新增用例确为有效回归测试。
- `git diff --check` 无错误。
- 未运行业务工作簿，未改附件；本轮只改源码与本目录记录。

按仓库约定，实现完成后视为待 Codex Review，不声称已通过审查。
