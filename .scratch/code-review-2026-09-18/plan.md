# 2026-09-18 审查修复计划

- 对应审查：`.scratch/code-review-2026-09-18/review.md`（提交 `12c94e5` 双轴审查）
- 核实基线：本计划所列行号均已在 `12c94e5` 工作树逐行核对
- 修复原则：沿用上一轮口径——**仅按裁定执行最小修复，既有功能行为不改**
- 审查报告有 3 处结论需按下述领域约束重判（见第六节）

## 零、领域约束（用户 2026-09-18 确认，本计划的前提）

1. **计量系统不出现英文日期**，其日期格式统一为紧凑数字，如 `20260819`。
2. **记录单的日期格式统一为 `xxxx-xx-xx`**（ISO 全日期），
   不出现紧凑格式、英文月份名、中文年月，也不出现年月精度写法。

### 由此确定的既有实现无需改动

- **紧凑格式 `20260819` 已在桥接层归一**：`calibration_bridge/bridge.vbs:1369-1387`
  的 `ParseExpiryDate` 同时接受 `yyyy-mm-dd` 与 `yyyymmdd`，经 `IsoDate()`
  （`:1389-1390`）统一转成 ISO 才返回 VBA。查询结果这条路径完整覆盖。
- **`TryParseCalibrationExpiryText:7955` 的 `IsNumeric` 闸门继续拒绝纯数字文本是正确的**：
  `fix-report.md` §七.1 中「`46647`、`2020.09`、`20200917` 没有日期语义」的裁定成立。
- **英文月份写法不需要解析分支**：`fix-report.md` §七.2 的收窄决策成立。
- **年月分支与无歧义文本分支转为纯防御性代码**：按约束 2，
  `TryParseNumericYearMonth:8051`、`TryParseYearMonth:8078`、
  `TryParseUnambiguousTextDate:7992` 在真实数据上都不会触发。
  **本轮不删除**——它们有用例锁定、无害，删除属无收益的行为变更。

### 关键：真实数据的主路径是 `vbDate`，不是文本

约束 2 的「格式为 `xxxx-xx-xx`」在 Excel 里通常意味着**单元格存的是真实日期序列**
（`NumberFormat = "yyyy-mm-dd"`），而非文本。这类单元格在核心模块里**两次短路**，
根本走不到文本解析入口：

- `CalibrationExpiryCellHasDateSemantic:6313-6316`：`VarType(Value) = vbDate` → 直接返回 True
- `TryParseCalibrationExpiryValue:6404-6409`：非 `vbString` 且 `IsDate` → `CDate` → 直接返回 True

文本路径（`NumberFormat = "@"` 或撇号前缀）只是少数情形。
**任何只落在 `TryParseCalibrationExpiryText` 内部的改动，都覆盖不到主路径**——
这一点直接决定第一节的修法位置。

### 由此被证伪的两条审查结论

**其一：审查 §Spec「P1 仍可复现」定级过高，实际不可达。**

P1 举的两类写法——`10/5/2027`（两段都 ≤ 12）与 `17-Sep-2020`（英文月份）——
按约束 2 都不会出现在记录单里。且写回侧 `modDeviceExpiryRefresh.bas:3120-3124`
已按格式分流：

```vba
If CStr(targetCell.NumberFormat) = "@" Then
    targetCell.Value = Format$(newExpiryDate, "yyyy-mm-dd")   ' 文本格式：写 ISO 字符串
Else
    targetCell.Value = newExpiryDate                          ' 其余：写真实日期序列
End If
```

自动写回产生的内容恒为 ISO 文本或真 `Date`，二者都能解析回读，
`TryBuildLedgerEntry:1246` 不会因解析失败进入 `staleKeys`。**台账误删无可达路径，本轮不处置。**

**其二：审查 §Spec (a)「接缝未覆盖」部分不成立。**

E8D（`modDeviceExpiryRefreshSelfTest.bas:1255-1292`）设 `NumberFormat = "@"` 后写入
`"2023-01-01"`，写回、存盘、重开，重开时单元格仍是文本，
`TryBuildLedgerEntry` → `TryReadCellDateSerial:1849-1853` 的 vbString 分支**确实被驱动**，
并以 `GetControlledQueryCount() = 0` 断言。真实接缝对 ISO 文本已有覆盖；
未覆盖的只是按约束 2 不会出现的非 ISO 写法。**不新增用例，本轮不处置。**

## 一、P0：校准有效期缺少年份上限（本轮唯一的实际缺陷）

### 依据

全仓年份上限 `> 2099` 只出现在一处——`modEmissionReportCore.bas:8019`，
位于 `TryParseUnambiguousTextDate` 内，而该分支按约束 2 永不触发。

扫描侧唯一的年份闸门在 `modEmissionReportCore.bas:6299`，**只有下限**：

```vba
If Year(expiryDate) < PROOF_MIN_YEAR Then Exit Function
```

`:6622` 的另一处同样只查下限。两条真实路径的年份窗现状：

| 单元格形态 | 判定路径 | 年份下限 | 年份上限 |
|---|---|---|---|
| **真实日期序列**（主路径） | `:6313` vbDate 短路 → `:6405` `IsDate` 短路 → `:6299` | 2000 | **无** |
| ISO 文本（`@` 格式） | `ExtractDatesFromText:7867` ISO 正则 → `:6299` | 2000 | **无** |
| 年月 / 无歧义文本（不出现） | `:8051` / `:8078` 无窗；`:8019` 有窗 | — | — |

`AddValidDateToCollection:7912` 用 `DateSerial` + 回环校验能挡下 `2026-13-45`
这类非法月日，但 `9999-08-19` 是合法日期，两条路径都会原样接受。

### 后果

有效期列录入 `9999-08-19`、`2226-08-19` 等年份越界值时，解析成功且远在未来
→ 设备判为「在有效期内」→ **该设备的校准有效期检查被静默绕过**。
这是漏检方向的失效：合规门禁本身失去作用，且无任何痕迹。
按约束 2 这类值只能来自人工录入笔误，而笔误恰恰是门禁应当拦住的。

### 改动点（位置是本项的要害）

**主改动落在 `:6299`**——这是 `vbDate` 主路径与文本路径唯一的汇合点：

```vba
If Year(expiryDate) < PROOF_MIN_YEAR Or Year(expiryDate) > PROOF_MAX_YEAR Then Exit Function
```

新增 `Private Const PROOF_MAX_YEAR As Long = 2099`，与 `:137` 的 `PROOF_MIN_YEAR` 并列，
取代 `:8019` 里的字面量 `2099`。

**次改动：文本入口内部归一**。把年份窗从 `TryParseUnambiguousTextDate:8019` 上移到
`TryParseCalibrationExpiryText:7945`，在四条分支全部返回后统一校验，
使解析器对外契约一致（台账侧 `TryReadCellDateSerial` 经
`TryParseCalibrationExpiryValue` 转发，由此继承同一年份窗）。

**不得下沉到 `ExtractDatesFromText`**——该函数同时服务
`TryParseDateValue` → `ReadDateFromAddress` → `TryGetReportTestEndForCalibration`
的取校准基准日链路，改动会越出本次范围（理由同 `fix-report.md` §七.3）。

台账侧 `TryReadCellDateSerial` 的 `vbDate` / 数值分支不加年份闸门：
`TryBuildLedgerEntry:1247` 要求 `Int(cellSerial) = Int(writtenSerial)`，
而 `writtenSerial` 来自已通过 `:6299` 校验的写回，保护是传递过来的。

### 验收

先补用例再改实现，两条路径都要覆盖（**这是上一版计划遗漏的**）：

`modReportPackageSelfTest.bas` 的 `CreateCalibrationExpiryFixture` 增补：

- **真实日期序列路径**：`R9.Value = DateSerial(9999, 8, 19)`（`NumberFormat = "yyyy-mm-dd"`），
  断言 `TryGetCalibrationExpiryDateForValidation` 返回 False（当前为 True，用例先红）
- **ISO 文本路径**：`R10.NumberFormat = "@"` + `R10.Value2 = "9999-08-19"`，同样断言 False
- 解析器直调：`TryParseCalibrationExpiryValue("9999-08-19", d)` 必须 False
- 防御性分支回归：`TryParseCalibrationExpiryValue("1900-05", d)` 必须 False
- **回归不变**：`"2026-08-19"`、`"2023-01-01"` 及既有 R2–R8 全部用例结论不变

## 二、P1：疑似日期但解析失败时消除静默跳过

### 依据

`modEmissionReportCore.bas:5868-5869`：

```vba
If Not TryGetCalibrationExpiryDateForValidation( _
    ws, expiryHeaderCell, valueCell, expiryDate) Then Exit Sub
```

`Exit Sub` 不计数、不记录、不提示。

范围必须收窄：按 `CONTEXT.md` L22「普通数字、称重次数和其他非日期值不得参与校准判断」，
有效期列中大量非日期值**本就应当静默跳过**，全量记录只会变成噪声。
需要暴露的只有「看起来是在写 `xxxx-xx-xx`、但没能解析成功」的那一类。
按约束 2 格式统一，这条判别可以写得很紧。

### 改动点

仅加可观测性，**不改阻断语义、不改 `TryGetCalibrationExpiryDateForValidation` 返回值**：

- 在跳过点增加一道判别：文本能匹配宽松的 `[0-9]{4}[-/.][0-9]{1,2}` 前缀
  （即「起手就是四位年 + 分隔符」），但整体解析未成功
  → 计入新增的「疑似日期未能解析」计数并记录单元格地址；
- 其余情形（空值、纯数字、无四位年起手的文本）维持现状静默；
- 汇总按既有 `AddProofResult` 通道输出一条提示级结果（**非阻断**），
  文案口径参照 `:6622-6625` 既有的年份越界提示。

第一节落地后，`9999-08-19` 会被年份窗挡下并同时进入本提示，形成闭环：
拦得住，且看得见。

### 验收

新增自测：有效期列放 `2026-13-45`（同行 D 列有设备名），断言
（a）不阻断、（b）该单元格出现在结果表提示行中；
再放 `3`（称重次数）断言不产生提示行。

## 三、P2：取日期首/末不一致显式化

### 依据

同一辅助函数两种取法，已核实精确：

- `TryParseCalibrationExpiryText:7959`：`CDate(datesFound(datesFound.Count))` —— 取**最后**
- `TryParseDateValue:7851`：`CDate(datesFound(1))` —— 取**第一**

按约束 2，单格内出现多个日期（区间写法）本不应发生，因此这不是现行缺陷，
纯属解析器契约层面的不一致。`CONTEXT.md` L22 未规定此项。

### 改动点

**不统一行为**（统一会动到取校准基准日链路，越界），改为把差异锁死：

- 两处各加一行注释，写明取法与理由；
- 各补一条自测：多日期文本 `2026-08-19 2029-08-18` 分别断言
  有效期入口取 `2029-08-18`、`TryParseDateValue` 取 `2026-08-19`。

## 四、P2：`isYearMonthOnly` 归并到既有 `datePrecision`

### 依据

`TryParseCalibrationExpiryText:7948` 的 `isYearMonthOnly As Boolean` 重新发明了本模块
`TryParseDateValue:7821` 已有的 `datePrecision As Long`（2=月、3=日）；
且 `CalibrationExpiryCellHasDateSemantic:6306-6309` 声明的两个出参**全部丢弃**。

按约束 2，`isYearMonthOnly` 在真实数据上恒为 False，本项纯属整洁性收益，
排在最后做；若本轮时间不足可整项推迟。

### 改动点

- 入口出参改为 `datePrecision As Long`，取值沿用 2/3；
- `TryParseCalibrationExpiryValue:6432` 的 `If isYearMonthOnly Then` 改为
  `If datePrecision = 2 Then`，月末换算逻辑不变；
- `CalibrationExpiryCellHasDateSemantic` 侧丢弃的出参改用 `Dim ignoredPrecision As Long`
  并注明「本函数只关心有无日期语义，不关心精度」。

纯重构，改完既有用例必须原样通过。

## 五、P2：门禁与入库文件整洁项

### 5.1 恢复结果 JSON 结尾换行（本次提交引入）

已逐字节复核：`fe0cfb9` 两个 JSON 尾字节为 `0a`，HEAD 为 `5d`（`}`）。
在 `run-review.ps1:100` 与 `run-review-fix-checks.ps1:104` 的
`[IO.File]::WriteAllText($jsonPath, $jsonText, ...)` 中补写结尾 LF
（显式用 `"\n"`，不要用 `[Environment]::NewLine`，避免再引入 CRLF）。

### 5.2 入库 JSON 不再随运行日漂移

`fix-report.md` §七.5 称「入库文件不再必然脏树」，实测只达成一半：`elapsedMs` 已去除，
但 `fix-results-2026-09-17.json` 记 `writtenCell=2027-09-18;reopenedCell=2027-09-18`，
而 `fix-report.md:63` 前一日记的是 `2027-09-17`。

改动：`FixReopenExpiry` 一项的结果字段改为相对断言形式
（`writtenCell==reopenedCell;reopenedQueries=0`，不记绝对日期），绝对值只打屏。
`assert-expectations.ps1` 的期望片段同步改为相对形式。

### 5.3 数值闸门重复：不改代码，只改文档

`:6319` 的 `IsNumeric(candidateCell.Value2)` 与 `:7955` 的 `IsNumeric(sourceText)`
确实并存，但**追遍输入未找到行为分歧**：文本 `2020.09` 配 `yyyy-mm-dd` 格式时，
扫描侧虽过第一道闸门，`:6295-6296` 的解析二次闸门仍会挡下，两侧结论一致。

因此不动代码，只修正 `fix-report.md` §七.1 的措辞——「同一表达式、同一口径」字面不成立
（一个吃 `Variant`/`Value2`，另一个吃 `String`；前者对 Double 恒为 True，后者是区域相关的
字符串解析）。改为「两处闸门语义对齐，但作用在不同类型上，不是同一表达式」。

### 5.4 补齐区域无关声明的作用域

`fix-report.md` §七.2「全程只用正则 + `DateSerial`，不再调用 `CDate`/`IsDate`」应显式
限定作用域为 `TryParseUnambiguousTextDate`（该函数确实 CDate-free），并补注：
入口 `TryParseCalibrationExpiryText:7955` 的 `IsNumeric` 闸门仍区域相关，
`:7959` 仍有一次 `CDate`（作用于集合内的真 `Date`，是恒等转换，无风险）。

## 六、审查报告勘误

`review.md` 需修正三处：

1. **§Spec「P1 仍可复现」**：按约束 2，所举两类写法都不会出现在记录单里；
   叠加写回侧 `:3120-3124` 的格式分流，台账误删无可达路径。
   应从「最重」降为「不可达」，不列为待修项。

2. **§Spec (a)「接缝未覆盖」**：部分不成立。E8D 已通过 `NumberFormat = "@"` +
   存盘重开驱动 `TryReadCellDateSerial` 的 vbString 分支，ISO 文本已有真实接缝覆盖。
   应改判为「非 ISO 写法未覆盖」，并注明按约束 2 无需补。

3. **§「本轮独立核实」第 1 条（年份窗）**：结论「当前无实际分歧，不是现行缺陷」**有误**。
   该条只看了文本分支之间的差异，未检查 `vbDate` 主路径，也未注意到
   `:6299` / `:6622` 全仓**没有年份上限**。实际是本轮唯一的可达缺陷，
   应从「非现行缺陷」升为 P0，处置见第一节。

4. **§Standards「细节」条**：称「`.scratch/code-review-2026-09-17/` 下的 `.md`/`.json`
   为纯 LF，而其余已跟踪的 `.md`/`.json` 为 CRLF」——实测不成立。所有 `.md` 的
   blob 均为纯 LF（`core.autocrlf=true` 入库归一）；工作区里 `CONTEXT.md` 为 CRLF，
   但 `AGENTS.md`、`docs/agents/domain.md` 同样是 LF。该条已自行标注
   「不归因于本次提交」，结论方向无误，仅描述需收紧。
   （同条中「结尾换行丢失」部分完全成立，归本次提交，已列入 5.1。）

另：§Spec (c)「声明有误」定性偏重。`:7959` 调用 `CDate` 属实，但 §七.2 该条写在
`TryParseUnambiguousTextDate` 的说明里，作用域就是该函数，而它确实 CDate-free。
站得住的是另一半（入口 `IsNumeric` 闸门区域敏感）。建议改判为「声明作用域不清」，
处置见 5.4。

## 七、执行顺序与验证

| 序 | 项 | 文件 | 类型 |
|---|---|---|---|
| 1 | 年份窗用例（双路径，先红） | `modReportPackageSelfTest.bas` | 测试 |
| 2 | `:6299` 加年份上限 + `PROOF_MAX_YEAR` | `modEmissionReportCore.bas` | **行为（收紧）** |
| 3 | 文本入口年份窗归一 | `modEmissionReportCore.bas` | 行为（收紧） |
| 4 | 疑似日期解析失败可观测 | `modEmissionReportCore.bas` | 行为（仅增提示） |
| 5 | 首/末取法注释 + 用例 | `modEmissionReportCore.bas` + 自测 | 无行为变更 |
| 6 | `datePrecision` 归并 | `modEmissionReportCore.bas` | 无行为变更 |
| 7 | JSON 结尾换行 + 去运行日 | 两个 `.ps1` + `assert-expectations.ps1` | 门禁 |
| 8 | `fix-report.md` 措辞勘误 | `.scratch/code-review-2026-09-17/fix-report.md` | 文档 |
| 9 | `review.md` 勘误 | `.scratch/code-review-2026-09-18/review.md` | 文档 |

第 2、3、4 项改变行为，须先红后绿；第 5、6 项为纯重构，改完既有用例必须原样通过。
第 6 项收益最低，时间不足时可整项推迟。

相比前两版计划，已删除的项：英文月份解析分支、`yyyymmdd` 解析分支、
E8D3 接缝用例、台账删除逻辑改造——依据均为第零节的领域约束。
**修正的项**：年份窗从「文本入口内部归一」改为「`:6299` 为主、文本入口为辅」，
原因是 `vbDate` 主路径根本不经过文本入口。

### 交付前须实测并如实记录

- `RunDeviceExpiryRefreshSelfTests`、`RunReportPackageSelfTests` 全 PASS
- `run-review.ps1`、`run-review-fix-checks.ps1` 退出码 0，弹窗日志为空
- `python tools/build_bridge_script_module.py --check` 一致
- `git diff --check` 无告警；`.bas` 保持纯 CRLF，`.ps1` 与探针 `.bas` 保持 UTF-8 BOM
- 结果 JSON 以 LF 结尾，且**连跑两日内容一致**（验证 5.2 生效）

实现完成后视为待 Codex Review，不声称已通过。
