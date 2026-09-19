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

## 七、2026-09-17 第三轮审查修复（本次）

复审裁定：E8D2 期望覆写、探针形参类型、退出码登记三项修得对；但「恢复文本日期解析」
的主改动留下真实缺口，根因是核心模块存在三套并行的文本日期判定，彼此对「什么算日期、
日期取哪一天」给出不同答案。本轮按裁定逐项修复，不改动其他功能。

### 1. 扫描侧与台账侧统一为同一个文本日期入口（裁定 ①）

`modEmissionReportCore.bas` 新增 `TryParseCalibrationExpiryText`，成为核心模块
**唯一**的文本日期判定入口：

- `CalibrationExpiryCellHasDateSemantic`（扫描侧）删掉自带的「正则 + 中文年月 +
  四位年兜底」，改为调用该入口；
- `TryParseCalibrationExpiryValue`（台账侧经 `TryReadCellDateSerial` 的 vbString
  分支转发）的文本分支同样调用该入口。

入口第一步用 `IsNumeric(sourceText)` 挡下纯数字文本。**措辞勘误（2026-09-18 审查修复）**：
原文称此处与扫描侧 `IsNumeric(Value2)` 闸门「是同一表达式、同一口径」，字面不成立——
两处闸门语义对齐，但作用在不同类型上，不是同一表达式：扫描侧吃 `Variant`
（`Value2`，对 Double 恒为 True），入口吃 `String`（区域相关的字符串解析，
`IsNumeric("2020.09")` 只在「.」为小数点分隔符的区域为 True）。修复前 `2020.09` 这类文本
在台账侧被放宽成 2020-09-30、在扫描侧仍被数值闸门挡下，同一格两条路径结论相反；
现在两侧一致判为「无日期语义」。两处闸门因此继续并存（追遍输入未找到行为分歧：
文本 `2020.09` 配 `yyyy-mm-dd` 格式时，扫描侧虽过第一道闸门，`:6295-6296` 的解析
二次闸门仍会挡下，两侧结论一致），本轮不动代码，只修正本段措辞。

### 2. 消除区域歧义：确定性解析 + 拒绝月日不唯一（裁定 ②）

原 `TryParseFourDigitYearTextDate` 的「必须含四位年 + `CDate` 按系统区域解析」并没有
消除区域歧义：`3/4/2020` 在 en-US 是 3 月 4 日、在 en-GB 是 4 月 3 日，门禁写死的
`date9_17_2020=2020-09-17` 换机器必然判失败。现改为 `TryParseUnambiguousTextDate`：

- 只接受「日/月/四位年」或「月/日/四位年」且**位置唯一可判定**的写法：两段中必须有一段
  > 12。`9/17/2020`、`17/9/2020` 照常解析；`3/4/2020`、`12/12/2020` 两段都 ≤ 12，
  语义不明确，一律拒绝；
- `TryParseUnambiguousTextDate` 全程只用正则 + `DateSerial`，不再调用 `CDate`/`IsDate`，
  同一文本在任何区域设置下结果一致，门禁期望因此不再依赖运行机器的区域。
  **作用域勘误（2026-09-18 审查修复）**：原文「全程只用正则 + `DateSerial`，不再调用
  `CDate`/`IsDate`」未写明作用域，读起来像对整个入口成立，实际只对该函数成立——
  入口 `TryParseCalibrationExpiryText:7955` 的 `IsNumeric` 闸门仍区域相关，
  `:7959` 仍有一次 `CDate`（作用于集合内的真 `Date`，是恒等转换、无风险）；
- 年份窗沿用 `PROOF_MIN_YEAR..2099`；`2020-09` 这类数字年月由 `TryParseNumericYearMonth`
  处理，不经过本函数。
- 由此收窄的口径（有意为之，符合 `CONTEXT.md` L22「仅解析具有明确日期语义的有效期值」）：
  `17-Sep-2020`、`Sep 17, 2020` 这类含英文月份名的写法不再被接受——它们同样依赖区域，
  且仓库写入侧统一 `yyyy-mm-dd`，人工录入场景由 ISO、中文、数字三种明确写法覆盖。

### 3. 数字年月分支从共用 `TryParseYearMonth` 拆出（裁定 ③）

`TryParseYearMonth` 逐字还原为改动前（`fe0cfb9^`）的纯中文「年月」实现；新增
`TryParseNumericYearMonth`（`^[ ]*([0-9]{4})[-/]([0-9]{1,2})[ ]*$`，整串锚定），
只由 `TryParseCalibrationExpiryText` 调用。`TryParseDateValue` → `ReadDateFromAddress`
→ `TryGetReportTestEndForCalibration` 这条取校准基准日的链路因此完全不受本次改动影响。

数字年月不收「2020.09」：那是纯数字（小数）文本，由第 1 项的 `IsNumeric` 闸门挡下，
与扫描侧口径一致（原实现把它当成年月放宽，正是两条路径结论相反的例子）。

### 4. 新分支入库自测覆盖与 E8D2 期望断言（裁定 ④）

- `modDeviceExpiryRefreshSelfTest.bas` E8D2：首轮手输文本由 `yyyy-mm-dd` 改为非 ISO 的
  `1/31/2023`（31 > 12，月日位置唯一），真正走到新增的无歧义文本日期分支；取到
  `e8d2ExpectedDate` 后立即断言它等于受控查询返回的未来有效期
  （`DateAdd("yyyy", 1, Date)`），不再「取值后从不断言」。重录点保留 ISO 写法并注明
  理由：写回值是「今天 + 1 年」，月日可能都 ≤ 12，非 ISO 写法在那种情况下按无歧义
  口径必须被拒绝，用例不能随运行日期漂移。
- `modReportPackageSelfTest.bas`：`CreateCalibrationExpiryFixture` 增补 R5–R8 四个文本
  单元格（`9/17/2020`、`3/4/2020`、`2020-09`、`2020.09`，均先设 `NumberFormat = "@"`
  以免被 Excel 自动转成日期序列），经 `TryGetCalibrationExpiryDateForValidation` 走真实
  单元格读取路径断言扫描侧结论；并对台账侧转发的同一入口
  `TryParseCalibrationExpiryValue` 用固定文本锁定「什么算日期、取哪一天」
  （含 `1-2`、`2020`、`2020.09` 拒绝，中文年月与 ISO 回归）。

### 5. 门禁与整洁项（裁定 ⑤⑥⑦⑧）

- 新增 `assert-expectations.ps1`，把两个脚本里整段重复的期望校验抽成
  `Test-ReviewExpectations`，并补两项此前漏判：**期望项缺席**（登记了期望却没有结果）
  算失败、**结果未登记期望**算失败；
- 汇总行不再硬编码「13」，改为 `$expectedFragments.Count`；
- `dialogs.log` 非空即判失败（`Test-NoUnexpectedDialogs`），不再只打印；
- 结果 JSON 不再写入 `elapsedMs`（耗时只打屏），入库文件不再必然脏树。

### 6. 验证（2026-09-17 第三轮实测）

| 项 | 结果 |
|---|---|
| run-review.ps1（13 项期望） | 全满足，退出码 0 |
| run-review-fix-checks.ps1（13 项期望） | 全满足，退出码 0 |
| 探针 1 新增判据 | `parsed3_4_2020=False;semantic3_4_2020=False`；`parsed2020_09dot=False;semantic2020_09dot=False`；`date9_17_2020=2020-09-17`（确定性解析，不再依赖区域） |
| 门禁自测（脚本内直调共用校验） | 期望缺席/未登记期望/片段不符/弹窗日志非空 4 种情况均判失败；全满足时返回真 |
| `python tools/build_bridge_script_module.py --check` | 一致（SHA-1 b4f99633…） |
| `git diff --check` | 无告警；改动文件保持纯 CRLF，脚本与探针 .bas 保持 UTF-8 BOM |

### 7. 2026-09-18 第二轮审查的准确性修正（指向 09-18 目录 fix-report.md）

本节记录第二轮审查 `plan-round2.md` §四 要求的三处准确性修正。三处**已就地写入被修正的
文档**——即 `.scratch/code-review-2026-09-18/fix-report.md` 的 §一（`writtenSerial` 理由）、
§二（设备名闸门重叠披露）与 §七（行尾/BOM 行补记）；本文只留同一批事实的交叉索引。

1. **§七 行尾/BOM 行补 `fix-probes.bas` 的 BOM 事实**：上表「脚本与探针 .bas 保持
   UTF-8 BOM」准确但不完整——同段点名计数的 `fix-probes.bas`（本轮被改）首字节为
   `41 74 74`（无 BOM），与计数其 153 个 CRLF 的口径不一致；同目录
   `review-probes.bas` 为 `ef bb bf`。该文件 HEAD 即无 BOM、非本轮回归，属有效 UTF-8；
   第一轮 `plan.md:305` 的「探针 `.bas` 保持 UTF-8 BOM」在该文件上未满足，此处如实补记。
2. **§一 `writtenSerial` 理由改述**（见本轮 09-18 目录 `fix-report.md` §一）：
   `fields(2) = WrittenDate`（`modDeviceExpiryRefresh.bas:1498`）源自
   `result("NewDate")`（`:504`，计量系统查询结果），受 `CONTEXT.md`「更新后有效性判断」
   约束；`modDeviceExpiryRefresh.bas` 全文不含 2000/2099 年份闸门。
   「台账侧不加年份闸门」的结论仍由 `:1247` 的 `Int(cellSerial) = Int(writtenSerial)`
   成立，只改理由表述。
3. **§二补披露**设备名闸门重叠：第一轮修复把「行内无设备名」的跳过也登记为
   「疑似日期未能解析」，提示文案对完全可解析的日期为假（2026-09-18 第二轮审查
   两轴共同最重项），本轮已按拒绝原因分流修复——详见 09-18 目录 `fix-report.md` §二。
