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

## 五、2026-09-17 复审复核修正（第二轮）

复审裁定：首轮「整段删除 IsDate 文本解析分支」矫枉过正——`ExtractDatesFromText`
的 ISO 正则要求四位年在前、`TryParseYearMonth` 只认中文「年/月」，`9/17/2020`、
`2020-09` 这类带四位年、语义明确的文本日期一并被排除：扫描侧过期设备被静默跳过，
台账侧重开工作簿时写回记录被判失效并永久删除，正是 7565b3d 要修的 P1 换了一种
文本写法复发。审查要挡的是 `1-2`、`1/2` 这类无年份串，收紧条件应是「必须含四位年」，
而不是整段删除。另指出 E8D2 用例两处缺陷、探针类型错误与证据链缺口。

### 1. 恢复文本日期解析，收紧为「必须含四位年」（modEmissionReportCore.bas）

- 新增共享谓词 `TryParseFourDigitYearTextDate`：文本必须含独立四位年数字段
  （正则 `(^|[^0-9])[0-9]{4}([^0-9]|$)`）才允许走系统区域解析（`CDate`），
  年份窗沿用 `PROOF_MIN_YEAR..2099`；`1-2`、`1/2`、`01-02`、`3` 这类无年份串
  即使区域可解析也不获得日期语义。
- `CalibrationExpiryCellHasDateSemantic` 与 `TryParseCalibrationExpiryValue`
  在既有正则与年月解析之后恢复该文本日期兜底，扫描侧与台账复判
  （`TryReadCellDateSerial` vbString 分支）口径重新一致。
- `TryParseYearMonth` 补数字年月分支（`^[0-9]{4}[-/.][0-9]{1,2}$`，整串锚定）：
  `2020-09`、`2020/9` 与 `2020年9月` 同义，按年月语义当月 1 日返回，有效期
  路径照旧取月末日；锚定避免把 `2020-09-17` 或设备编号数字段误读成年月。
- 实测（探针 1，zh-CN 本机）：`1-2`/`1/2`/`01-02`/`3` 全部不可解析且无日期语义；
  `9/17/2020` → 2020-09-17，有日期语义；`2020-09` → 2020-09-30（月末），
  有日期语义；`2023-01-01` 照常解析。

### 2. E8D2 用例两处缺陷（modDeviceExpiryRefreshSelfTest.bas）

- 新增独立期望变量 `e8d2ExpectedDate`，E8D2 不再覆写整个自测函数共用的
  `expectedNewDate`；其后 F/G/H 四处断言（写回值比对）恢复独立判据，
  不再以 E8D2 夹具读回值为基准。
- 两个手输点先显式复位 `NumberFormat = "General"`：夹具 `AppendDeviceRow`
  把 C 列设成了 `yyyy-mm-dd` 且从未复位，首轮按注释口径的「普通格式（General）
  单元格」并未真正覆盖；复位后撇号前缀手输文本与注释一致。

### 3. 探针证据链（core-probes.bas / review-probes.bas）

- `ReviewDateSemanticPrivate` 形参由 `String` 改为 `Range`：原实现把 String
  传给 `ByVal candidateCell As Range` 形参，轻则探针 1 语义结论取不到值，
  重则整个工程编译失败、12 项全 HARNESS_ERROR。
- 语义探针把文本落到临时工作表文本单元格（`NumberFormat="@"`），按真实
  Range 读取路径转调；并新增 `9/17/2020`、`2020-09` 两个恢复用例。
- 探针 2 基线（实测）：本机 Excel 构建下，`@` 与 General 混用后合并，
  合并区域 `NumberFormat` 返回左上角格式 `"@"`，不产生 Null / Error 94；
  生产代码对 `NumberFormat` 的读取均为单格（`MergeArea.Cells(1,1)`），
  无该暴露。基线按实测登记 `isNull=False;cstrThrowsError94=False`。

### 4. 退出码与结果落盘（run-review.ps1 / run-review-fix-checks.ps1）

- 两个脚本逐项登记期望结论，任何一项不满足（FAIL / HARNESS_ERROR / 空结果 /
  FATAL）以 `exit 1` 结束，成功 `exit 0`，杜绝「脚本失败时退出码仍为 0」。
  首轮实跑曾按笔误的探针 2 期望判失败并正确退出 1，退出码修复得到实测演示。
- `review-results.json`（13 项：10 项 VBA 自测 + 探针 1/2 + 凭据模块探针）
  本轮起随修复提交；`fix-results-2026-09-17.json` 重跑刷新。

### 5. 低风险项

- `.gitignore` 补 `dialogs.log` / `probe-dialogs.log`（三个脚本经弹窗看门狗都会写）。
- `run-review-fix-checks.ps1`、`run-e8d2-probe.ps1` 补 UTF-8 BOM；
  `run-review.ps1` 原有 BOM 在编辑中丢失，连同两个探针 `.bas` 一并恢复。

### 6. 验证（2026-09-17 第二轮实测）

| 项 | 结果 |
|---|---|
| run-review.ps1（13 项期望） | 全满足，退出码 0 |
| run-review-fix-checks.ps1（13 项期望） | 全满足，退出码 0 |
| `python tools/build_bridge_script_module.py --check` | 一致（SHA-1 b4f99633…） |
| `git diff --check` | 无告警；改动文件保持纯 CRLF |
