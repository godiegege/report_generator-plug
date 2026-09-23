# Bug 审查报告：设备有效期扫描（工作区未提交改动 vs HEAD `6cfd64c`）

日期：2026-09-21。审查对象：`modDeviceExpiryRefresh.bas`、`modEmissionReportCore.bas`
的未提交改动（附件工作簿 VBA 已核验与工作区语义一致，见 `report.md`）。
方法：隔离 Excel 探针 + 变异测试（HEAD 基线）+ 修复验证，全部证据可复现。

## 结论速览

| # | 结论 | 严重度 | 证据 |
|---|------|--------|------|
| 1 | **确认 Bug（P0，漏检方向）**：`ResolveCalibrationScanWindow` 先判表头后判候选，含"有效期"字样的数据单元格被误判为下一表头，扫描在该行截断，其后过期设备静默丢失 | 错误（合规门禁失效） | 探针2 红/绿 + 变异基线 + 修复验证 |
| 2 | **非 Bug（防御性加固建议）**：`BoundaryFound` 不把 `scanLastRow` 夹到 `sectionEndRow`，数学上安全但依赖隐含前提 | 建议 | 探针1 `HeaderAtSectionEnd` PASS + 数学论证 |
| 3 | **非 Bug（同根因家族）**：Refresh 宽松表头谓词 vs Core 严格表头谓词的强度不匹配，是 Bug #1 的结构性土壤 | 建议 | 代码对照 |

---

## Bug #1（确认）：数据单元格误判为"下一表头"导致静默漏检

### 位置

`modDeviceExpiryRefresh.bas` `ResolveCalibrationScanWindow` L2586-2595（新代码）：

```vb
If valueCell.Row > headerCell.Row And _
   Not AreaHasHiddenRowsOrColumns(valueCell) Then
    If IsCalibrationHeaderText( _
        NormalizeRecordTitleText(SafeReadCellText(valueCell))) Then
        GoTo BoundaryFound          ' ← 先判表头：宽松子串匹配
    End If
    If modEmissionReportCore.IsCalibrationExpiryScanCandidate( _
        ws, headerCell, valueCell) Then
        lastEquipmentRow = valueCell.Row
    End If
End If
```

`IsCalibrationHeaderText`（L2526-2549）是**纯子串匹配**：文本含"有效期/有效日期/
校准有效期/到期日期/有效到期"任一即判表头。而数据单元格完全可能含这些字样：

- 文本格式的过期日期：`有效期至2024-01-01`（`ClassifyCalibrationExpiryText` →
  `ExtractDatesFromText` 接受中文/ISO 日期前后带汉字，取最后一个日期）
- 现实批注：`已校准，有效期至2025-06-30`
- 自定义数字格式如 `"有效期"yyyy-mm-dd` 的日期格（`SafeReadCellText` 读 Value2，
  但文本格场景足够普遍）

### 触发链条（全部经隔离 Excel 实测）

1. R3 表头（设备编号/设备名称/有效期），R10 数据格文本 `有效期至2024-01-01`
   （一台真实过期设备，B10 有设备名）。
2. 边界查找扫到 R10：先命中宽松表头谓词 → `GoTo BoundaryFound` →
   `scanLastRow = min(header+40, lastEquipmentRow=9) = 9` → R10 及以下不再扫描。
3. **伪表头无法自愈**：外层 `CollectExpiredDevicesInSection` 用同一宽松谓词把 R10
   也枚举成表头，但其下行收集全部失败——
   `CalibrationExpiryRowHasEquipmentName`（Core L7595-7631）从伪表头行向左找
   "设备名称"表头文本，R10 行只有"设备编号/设备名称"的**数据值**（DEV-FAKE/
   电子天平），不是表头文本 → 设备名判定拒绝 → 收集不到任何行。
4. 结果：`DEV-FAKE` 自身 + 其后所有过期设备**零问题、零警告**——过期设备本应
   产生 Severity=2 的阻断（`设备有效期自动更新`），合规门禁在漏检方向失效。

### 与 HEAD 对比（本次 diff 引入的回归）

HEAD 旧版 `CollectExpiredFromHeader`（old-modules L2600-2602）：向下扫描固定
`min(header+40, sectionEndRow)`，**没有表头中断逻辑**，扫过伪表头继续收集。
该单元格在 HEAD 下被正确识别为过期设备。

### 实测证据（红/绿/修复三重验证）

探针（`.scratch/calibration-boundary-review/modBoundaryBugProbe2.bas`，受控查询
模式，断言"设备有效期自动更新"问题数 = 被收集的过期设备数）：

| 探针 | 夹具 | 工作区新代码 | HEAD 变异 | 修复副本 |
|------|------|------------|----------|---------|
| FakeHeaderIsolatedDevice | R10 单台伪表头设备 | **0（漏检）** | 1 | 1 ✓ |
| FakeHeaderSplitsTable | R4-R9 六台 + R10 伪表头 + R11-R13 三台 | **6（丢 4 台）** | 10 | 10 ✓ |
| LegitSecondHeaderControl | R10 是真第二表头 | 9 | 9 | 9 ✓ |
| AnnotatedExpiryText | 现实批注文本 | **6（丢 4 台）** | 10 | 10 ✓ |

- 工作区探针（`run-probes2.ps1` → `probe2-results.json`）：**PASS**——新代码行为
  与预测完全一致（0/6/9/6），漏检实锤。
- 变异基线（`run-mutant2.ps1` → `mutant2-results.json`）：**FAIL 如期**
  （1/10/9/10）——HEAD 收集全部设备，证明这是本次 diff 引入的回归，且探针
  能捕获该 Bug（红/绿有效性）。
- 修复验证（`run-fixed.ps1` → `fixed-results.json`）：交换两段判定顺序
  （候选先于表头，`fixed-modules/modDeviceExpiryRefresh.bas` L2588-2597）后
  探针3（正确期望 1/10/9/10）+ 第一批 8 个边界探针**全部 PASS**——最小修复
  有效且无回归。

注：Splits/Annotated 的正确值是 10 而非 9——伪表头行 `DEV-FAKE` 在 R3 表头锚定下
本身就是一台合法过期设备（B10 设备名有效），正确行为 = 6+1+3 全部收集，无重复
（伪表头自身扫描被行守卫 + 共享 `seenDateCells` 排除）。

### 影响面

- 两条路径同源受害：`CollectExpiredFromHeader`（自动更新，L2641）与
  `ScanCalibrationDatesFromHeader`（有效期校验，Core L6757）都调用同一个
  `ResolveCalibrationScanWindow`。
- 漏检方向失效：不崩溃、无警告、无问题行，过期设备直接放行。
- 真实工作簿触发条件：记录单有效期列存在含"有效期/到期"字样的文本值或
  批注（探针 `AnnotatedExpiryText` 证明"已校准，有效期至2025-06-30"这种
  真实写法即可触发）。

### 建议修复（已验证）

交换判定顺序——先判 `IsCalibrationExpiryScanCandidate`（候选/数据语义），
再判 `IsCalibrationHeaderText`（表头边界），用 `ElseIf` 连接：

```vb
If modEmissionReportCore.IsCalibrationExpiryScanCandidate( _
    ws, headerCell, valueCell) Then
    lastEquipmentRow = valueCell.Row
ElseIf IsCalibrationHeaderText( _
    NormalizeRecordTitleText(SafeReadCellText(valueCell))) Then
    GoTo BoundaryFound
End If
```

语义：一个单元格若能解析为有效期数据（或带设备名的非法日期/越窗年份），
它就是数据行，绝不能同时充当表头边界。修复副本已通过全部 12 个探针。
建议同时把 `modBoundaryBugProbe2/3` 的四个夹具收编进
`RunCalibrationScanBoundarySelfTests` 作为回归自测。

---

## 非 Bug #2（防御性加固建议）：`BoundaryFound` 未夹 `sectionEndRow`

`BoundaryFound:` 块（L2600-2603）：

```vb
scanLastRow = headerCell.Row + RECORD_CALIBRATION_SCAN_DOWN_ROWS
windowTruncated = (lastEquipmentRow > scanLastRow)
If lastEquipmentRow < scanLastRow Then scanLastRow = lastEquipmentRow
```

HEAD 有 `If scanLastRow > sectionEndRow Then scanLastRow = sectionEndRow`，
新代码删掉了。**数学上安全**：`lastEquipmentRow` 只能来自扫描范围内的候选行
（≤ `sectionEndRow`），而 `scanLastRow` 最终 = `min(header+40, lastEquipmentRow)`
（`lastEquipmentRow ≥ header+40` 时截断警告已触发，多扫的部分被
`CollectExpiredFromCell` 的行外语义拒绝，不产生问题行）。探针
`HeaderAtSectionEnd`（表头在区段末行 R90）PASS 佐证。

但安全性依赖"扫描范围受限于 sectionEndRow"这一隐含前提，若日后有人把
`RECORD_CALIBRATION_SCAN_DOWN_ROWS` 语义改为"从边界行重新起算"或调整扫描
循环范围，这里会静默越界。**建议恢复一行防御性夹取**（成本≈0）：

```vb
If scanLastRow > sectionEndRow Then scanLastRow = sectionEndRow
```

---

## 非 Bug #3（同根因家族）：表头谓词强度不匹配

- Refresh `IsCalibrationHeaderText`（L2526-2549）：纯子串匹配，宽松。
- Core `IsCalibrationValidityHeaderCell`（L6530-6563）：组合规则 + 裸标签需要
  `CalibrationHeaderHasEquipmentContext`（±2 行/±8 列含设备/仪器/计量器具等
  上下文），严格。

Bug #1 的直接诱因是宽松谓词被用于**数据区扫描中的边界判定**。即使按建议修复
了顺序，宽松谓词仍会在"下一张表表头列错位"等场景承担超出其强度的职责。
长期建议：边界判定改用 Core 的严格谓词（或为边界判定单独定义"表头行必须
无设备名/无日期语义"的否定条件），使两条路径的表头口径一致。

---

## 复现材料（`.scratch/calibration-boundary-review/`）

| 文件 | 用途 |
|------|------|
| `modBoundaryBugProbe2.bas` | 第二批探针（漏检断言，受控查询模式） |
| `modBoundaryBugProbe3.bas` | 第三批探针（正确行为断言，验证修复用） |
| `run-probes2.ps1` → `probe2-results.json` | 工作区探针：PASS（0/6/9/6） |
| `run-mutant2.ps1` → `mutant2-results.json` | HEAD 变异：FAIL 如期（1/10/9/10） |
| `fixed-modules/modDeviceExpiryRefresh.bas` | 最小修复副本（交换判定顺序） |
| `run-fixed.ps1` → `fixed-results.json` | 修复验证：探针3 + 探针1 全 PASS |
| `modBoundaryBugProbe.bas` / `run-probes.ps1` / `run-mutant.ps1` | 第一批边界语义探针（8 项，PASS） |
| `old-modules/` | HEAD 旧版两模块（变异基线） |

探针运行方式：隔离 Excel 实例 + 对话框看门狗 + 桥接注册表兜底还原
（复用 `.scratch/scan-budget-decoupling/run-one.ps1` 安全模式），离线可跑、
不触网、不写正式路径。审查结束后探针模块可整体删除或保留在 `.scratch`。
