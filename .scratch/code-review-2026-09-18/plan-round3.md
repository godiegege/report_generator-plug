# 2026-09-19 修复计划（第三轮：回应 `review-round2-fixes.md`）

- 审查对象：`.scratch/code-review-2026-09-18/review-round2-fixes.md`（对第二轮修复的双轴再审）
- 基准：工作树未提交改动（HEAD = `12c94e5`），与第二轮同一棵树，本轮不新增提交点
- 规格：`.scratch/code-review-2026-09-18/plan-round2.md`（第二轮修复计划）；背景规格
  `plan.md`（第一轮）
- 约束：`CONTEXT.md`（术语表，具约束力）、`docs/agents/domain.md`、
  `docs/adr/0001-report-package-execution-seam.md`
- 主审已对 `review-round2-fixes.md` 全部 9 项发现（Standards 5 + Spec 4）逐条做代码级核验：
  **9 项全部成立**；另核出**报告自身 3 处不准确**，其中 1 处是「主审独立验证」栏里站不住的
  验证声明（见二节）。本计划按核验后的事实编写。
- 本轮未复核范围：无 Excel 运行期证据（13 项门禁期望、10 项 VBA 自测、连跑 SHA-256）——
  只核了静态与字节级事实，运行期结论按「交付前须实测」重跑取证。

## 裁定分级

| 级 | 项 | 依据 |
|---|---|---|
| P1 | 「12 个既有调用点」计数错误（规格、交付记录、审查报告三处） | 交付记录不实，且错数已在三份文档间传了两轮 |
| P1 | C5「整体无法解析为日期」文案无绿态断言 | `plan-round2.md:193` 夹具表明文要求，缺失即该文案回归无人守 |
| P2 | 结果表读取器重复（`:5306`/`:5372`）；门禁绝对日期断言块重复 | Fowler 基线；两处都是本轮新增的形状，且共享缝已存在 |
| P2 | `LooksLikeIsoPrefixedDateText` 名不副实；`PROOF_MAX_YEAR` 注释错引 L22 | 同上；后者是对标准的假陈述 |
| P2 | fix-report §10.5 漏记 `modReportPackageSelfTest.bas` 的 CRLF 复核 | `plan-round2.md:274` 交付前清单的要求未记全 |
| P3 | 两项蔓延（09-17 §7、静态断言例外名单）的处置 | 均已披露且必要，只需补规格追认 |
| — | 登记簿基本类型偏执（Standards 3） | 本轮不做，见「本轮不做」 |
| — | 审查报告另两处不准确（行号、失效机理错挂） | 随二节一并勘误，不单列 |

## 一、P1：补 C5 文案绿态断言（Spec (a)1）

### 依据

`plan-round2.md:193` 夹具表对 C5 的期望是「警告，**文案为「无法解析」**」，`:199` 点名用
`ProofreadingResultLevelAtLocation` + 新增的 `ProofreadingResultDetailAtLocation` 两个读取器。
实现只落了级别断言：

| 格 | 级别断言 | 文案断言 |
|---|---|---|
| C5 | `:4646-4650` 有 | **无** |
| C7 | `:4660-4664` 有 | `:4665-4672` 有 |

后果：「解析失败类」文案（`:5905`，「…起手是四位年、但整体无法解析为日期；这些设备未参与
校准有效期判断，请人工确认。」）在绿态无任何断言钉住。该文案若被改回与年份越窗合并的旧写法，
C7 的断言只挡得住年份那条，C5 这条无人守——而「两条分流各自为真」正是第二轮 P0 的全部意义。

路径可达性已核验：C5 = `2026-13-45` 命中前缀闸门（`:6295` 的正则），落进 `ceRejectNoDateSemantic`
桶（`:6224-6230`），由 `:5903-5906` 出「解析失败类」提示行；文案在结果表 H 列
（表头 `:5449-5451`：E 位置 / F 当前内容 / G 级别 / H 校对结果与建议）。

### 改动点

紧随 `:4650` 的 C5 级别断言之后插入（`modEmissionReportCore.bas`）：

```vba
    ' 2026-09-19 第三轮审查修复（Spec (a)1）：plan-round2.md:193 夹具表要求 C5 的文案
    ' 为「无法解析」，此前只断言级别——该文案在绿态无任何断言钉住。C7 钉的是年份越窗
    ' 那条，两条分流必须各自为真，少任何一条都留出「合并回一句」的回归口子。
    AssertProofreadingCacheCondition _
        InStr(1, ProofreadingResultDetailAtLocation( _
            fixture, recordWs.Name, "C5"), _
            U("6574,4F53,65E0,6CD5,89E3,6790,4E3A,65E5,671F"), _
            vbTextCompare) > 0, _
        U("89E3,6790,5931,8D25,7C7B,7684,63D0,793A,5FC5,987B,9648,8FF0,6574,4F53,65E0,6CD5,89E3,6790,4E3A,65E5,671F,FF0C,4E0D,5F97,9648,8FF0,5E74,4EFD,8D85,7A97,FF08,5BF9,8BE5,683C,4E3A,5047,FF09,FF0C,5F53,524D,5185,5BB9,FF1A") & _
        ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C5")
```

断言片段取「整体无法解析为日期」（`U()` 编码如上），不取整句：整句含 `COUNT` 口径与标点，
过度耦合文案排版。失败消息为「解析失败类的提示必须陈述整体无法解析为日期，不得陈述年份超窗
（对该格为假），当前内容：」+ 实际文案，与 C7 那条的消息口径对称。

该断言钉的是**既有正确行为**，因此不存在红态；它「能失败」由变异探针证明（见「先红后绿」变异 1）。

## 二、P1：「12 个既有调用点」计数错误 —— 三处就地更正

### 依据（本轮新发现；`review-round2-fixes.md` 的「主审独立验证」第 6 条复述了该错数）

`TryGetCalibrationExpiryDateForValidation` 在 HEAD = `12c94e5` 上的非扫描侧调用点实为 **10 个**：

| 文件 | 行 | 类别 |
|---|---|---|
| `modDeviceExpiryRefresh.bas` | `:700`、`:2577`、`:3059` | 生产（3） |
| `modReportPackageSelfTest.bas` | `:406/414/420/429/437/443/451` | 断言（7） |

`plan-round2.md:81-84` 写的「12 个」把 `modReportPackageSelfTest.bas:461`、`:467` 计入，
但在 HEAD 上这两行是 **`TryParseCalibrationExpiryValue`**（另一个函数，签名本轮未改）的调用；
在**当前树**上这两行则是本轮**新增**的 R9/R10 断言（`:458-472` 整块为新增）。
因此 `fix-report.md:321` 的「`:406/414/420/429/437/443/451/461/467` 九处断言调用点逐字未改」
在两种读法下都不成立：按 HEAD 读是「另一个函数的调用点」，按当前树读是「本轮新增的行」。

实质结论不受影响，已逐字节复核：`modDeviceExpiryRefresh.bas` 在 `git diff --stat` 中无差异；
`modReportPackageSelfTest.bas` 的 `400-457` 行 HEAD 与当前树整段比对**无差异**（7 处断言调用点在内），
该文件差异只有新增断言（R9/R10 在 `:461`/`:467`，`"2026-08-19"` 一对在 `:512-516`）。
扫描侧第 11 个调用点（`modEmissionReportCore.bas:6200`）按设计改传 `rejectReason`。

### 改动点（三处）

**1. `plan-round2.md:81-84` 就地更正**（它是规格，错数留着会继续往下一轮传）：

```markdown
用 `Optional` 而不是必填：该函数另有 **10 个调用点**全部不关心原因——
`modDeviceExpiryRefresh.bas:700`、`:2577`、`:3059`（生产）与
`modReportPackageSelfTest.bas:406/414/420/429/437/443/451`（断言）。
`Optional` 使这 10 处一字不改、结论不变，本轮行为变更被限制在扫描侧一个调用点。
（**2026-09-19 第三轮勘误**：原文写「12 个」并把 `:461`/`:467` 计入，那两行在 HEAD=`12c94e5`
上是 `TryParseCalibrationExpiryValue` 的调用，属另一个函数。两函数对既有调用点均无改动，
结论不变，只改计数。）
```

**2. `fix-report.md:321` 就地更正该表格行**：

```markdown
| 10 个既有调用点未变 | `git diff --stat` / 逐点复核 | `modDeviceExpiryRefresh.bas` **无差异**（`:700`/`:2577`/`:3059` 三处生产调用点逐字未改）；`modReportPackageSelfTest.bas` 的 `:406/414/420/429/437/443/451` 七处断言调用点与 HEAD 逐字节一致（`400-457` 行整段比对无差异），该文件差异只有新增断言（R9/R10 落在 `:461`/`:467`，`"2026-08-19"` 一对落在 `:512-516`）。（**2026-09-19 勘误**：原文写「12 个…`:461/:467` 九处断言调用点逐字未改」——这两行在 HEAD 上是 `TryParseCalibrationExpiryValue` 的调用，在当前树上则是本轮**新增**的断言，两种读法下都不成立；实质结论不变。） |
```

**3. `review-round2-fixes.md` 追加「勘误」节**（按仓库惯例保留原文，见 09-17 `fix-report.md` §7
的先例），一并收本轮核出的三处不准确：

```markdown
## 勘误（2026-09-19 第三轮核验）

1. **「主审独立验证」第 6 条与 Spec 轴「另核对」的「12 个既有调用点（3 生产 + 9 断言）逐点在位」
   不成立。** HEAD 上非扫描侧调用点实为 10 个（3 生产 + 7 断言）；`:461`/`:467` 在 HEAD 上属
   `TryParseCalibrationExpiryValue`，在当前树上是本轮新增的断言。错数源自 `plan-round2.md:81-84`，
   本报告复述而未独立核出。实质结论（既有调用点冻结）仍成立，证据见 `plan-round3.md` 二节。
2. **Standards 5 的行号 `:144-148` 应为 `:138-142`**（常量在 `:143`；`:144` 起是
   `PROOF_SUSPECTED_DATE_MAX_LOCATIONS` 的注释）。该项实质成立：L22 确无「人工录入笔误」表述。
3. **Standards 3 的失效机理错挂。** 登记簿地址来自 `valueCell.Address(False, False)`，
   永不含表名与逗号，`CollectCalibrationExpirySuspects`（`:5974`）不可能因表名误切；
   表名在 `:5943` 拼 `recordWs.Name & "!" & locationText` 时才出现，真实误切面只有
   `ProofreadingLocationCoversCell`（`:5331`）。定级「仅自测辅助路径、影响小」不变。
```

## 三、P2：两处重复形状

### 3.1 结果表读取器合并（Standards 1）

`ProofreadingResultLevelAtLocation`（`:5306`）与 `ProofreadingResultDetailAtLocation`（`:5372`）
循环体逐行同构，唯一差别是 `Cells(rowIndex, "G")` / `"H"`。提取带列参数的单一实现，
两个既有名保留为**薄包装**——既有 10 个断言调用点
（`:4647/4650/4652/4655/4661/4664/4666/4672/4676/4679`，加一节新增的两处共 12 处）一字不改，
断言消息里仍读得出读的是「级别」还是「文案」：

```vba
' 自测用：返回结果表中「位置」列覆盖指定单元格的结果行在指定列上的文本，
' 没有任何匹配行时返回空串。列口径见表头（:5449-5451）：G = 级别（通过/警告/错误），
' H = 校对结果与建议（分流文案）。两个读取器此前各写一份同构循环，现只留这一份。
Private Function ProofreadingResultFieldAtLocation( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String, _
    ByVal columnLetter As String) As String

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        If ProofreadingLocationCoversCell( _
            Trim$(CStr(ws.Cells(rowIndex, "E").Value2)), sheetName, cellAddress) Then

            ProofreadingResultFieldAtLocation = _
                Trim$(CStr(ws.Cells(rowIndex, columnLetter).Value2))
            Exit Function
        End If
    Next rowIndex
End Function

Private Function ProofreadingResultLevelAtLocation( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As String

    ProofreadingResultLevelAtLocation = _
        ProofreadingResultFieldAtLocation(wb, sheetName, cellAddress, "G")
End Function

Private Function ProofreadingResultDetailAtLocation( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As String

    ProofreadingResultDetailAtLocation = _
        ProofreadingResultFieldAtLocation(wb, sheetName, cellAddress, "H")
End Function
```

两个原函数头上的注释（`:5300-5305`、`:5368-5371`）：列口径与「整段相等而非子串包含」的教训
归到新函数，包装函数各留一行说明自己读哪一列。行为中性。

### 3.2 门禁绝对日期断言下沉（Standards 2）

`run-review.ps1:144-153` 与 `run-review-fix-checks.ps1:144-153` 逐字节相同（仅上方注释措辞已经
各自漂移）。两脚本第 8 行都已 `. (Join-Path $PSScriptRoot 'assert-expectations.ps1')`——
共享缝已经存在且已在用（`Test-ReviewExpectations`/`Test-NoUnexpectedDialogs` 就在里面），
这段却各写一份。移入 `assert-expectations.ps1`：

```powershell
# 入库 JSON 全文不得出现「四位年 + 两位月 + 两位日」的绝对日期形态（如 2027-09-18）。
# 写回值恒为「今天 + 1 年」，一旦有绝对日期漏进 JSON，入库文件必然随运行日漂移——
# 本断言直接证明「不随运行日漂移」这个被验证的性质（两日连跑只是它的必要条件，
# 且不改系统日期即可复现，见 plan-round2.md:218-222），与「同日连跑 SHA-256 一致」并列。
# 例外只放两条解析器自测的固定夹具：date9_17_2020=2020-09-17（输入 "9/17/2020"）与
# date2020_09=2020-09-30（输入 "2020-09" 的月末）——常量输入的确定性输出，不随运行日变化；
# 「写回值恒为今天+1年」那类漂移风险字段不在例外之内。名单与 JSON 失配时断言照常命中并
# 判失败（fail-closed），不会静默放行。
function Test-JsonHasNoAbsoluteDate {
    param(
        [Parameter(Mandatory = $true)] [string] $JsonPath,
        [string[]] $AllowedFixtures = @('date9_17_2020=2020-09-17', 'date2020_09=2020-09-30')
    )

    $absoluteDatePattern = '(?<![0-9-])[0-9]{4}-[0-9]{2}-[0-9]{2}(?![0-9-])'
    $scrubbed = [IO.File]::ReadAllText($JsonPath)
    foreach ($fixture in $AllowedFixtures) { $scrubbed = $scrubbed.Replace($fixture, '') }

    if ($scrubbed -match $absoluteDatePattern) {
        Write-Host ("EXPECT FAIL json-no-absolute-date: committed JSON contains an absolute date ({0})" -f $Matches[0])
        return $false
    }

    return $true
}
```

两个脚本的 `:136-153` 整段各自改为两行（口径说明留在 helper，脚本侧只留指引，
避免两份注释再各自漂移）：

```powershell
# 入库 JSON 不得含绝对日期（等价于「两日连跑不漂移」，口径见 assert-expectations.ps1）。
if (-not (Test-JsonHasNoAbsoluteDate -JsonPath $jsonPath)) { $failed = $true }
```

`$jsonPath` 两脚本都已有（`run-review.ps1:101`、`run-review-fix-checks.ps1:107`），显式传参、
不依赖作用域可见性。行为中性：失败消息文本与退出码路径保持原样。

## 四、P2：命名与注释

### 4.1 `LooksLikeIsoPrefixedDateText` 改名（Standards 4）

`:6295` 的正则 `^[ ]*[0-9]{4}[-/.][0-9]{1,2}` 在字符类里同时接受 `-`、`/`、`.`，"Iso" 名不副实
（真按 ISO 只收 `-`，则 `2026/13/45`、`2026.13.45` 都不该进疑似路径，而现在会进——
这是有意的，错的是名字）。改为 `LooksLikeYearPrefixedDateText`，代码引用共 3 处：
`:6225`（调用）、`:6280`（定义）、`:6298`（赋值）。

历史文档里的旧名（`fix-report.md:63/238/281`、`plan-round2.md:119/131`）是既成记录，**不追改**；
在本轮 fix-report 里留一行「旧名 → 新名」对照，保证按旧名 grep 的人找得到。

### 4.2 `PROOF_MAX_YEAR` 注释去掉对 L22 的假引用（Standards 5）

注释在 `:138-142`、常量在 `:143`（`review-round2-fixes.md` 写的 `:144-148` 是下一条常量的注释，
随二节一并勘误）。`:140` 称「按 `CONTEXT.md` L22 这类值只能来自人工录入笔误」——
L22（「记录单设备校准有效期检查」词条）只写「仅解析具有明确日期语义的有效期值…普通数字、
称重次数和其他非日期值不得参与校准判断」，**无此表述**。改为陈述真实依据：

```vba
' 年份窗上界，与 PROOF_MIN_YEAR 配对。越界年份（如 9999-08-19）是合法日期且远在
' 未来，解析成功就会让设备被判为「在有效期内」，该设备的校准有效期检查被静默绕过：
' CONTEXT.md L31「校准日期 ≤ 试验结束日期 ≤ 有效期」对这类远期值恒成立，闸门形同虚设。
' 上界正是为堵住这条绕过路径而设，与 L22「仅解析具有明确日期语义的有效期值」不冲突——
' 它挡的是「有日期语义但年份不可信」这一类。
' 两条真实路径（真实日期序列与 ISO 文本）在 TryGetCalibrationExpiryDateForValidation
' 的年份闸门汇合；文本入口 TryParseCalibrationExpiryText 另在内部统一收口。
```

`fix-report.md` §10.6 已把「疑似日期未能解析」「有效期年份超窗」两个术语补录列入
`/domain-modeling` 待办，方向不变；本节只删假引用，不新造术语。

## 五、P2：fix-report §10.5 补 CRLF 复核行（Spec (a)2）

`plan-round2.md:274` 要求「`.bas` 保持纯 CRLF（0 裸 LF）」，§10.5（`:317`）只逐字节记了
`modEmissionReportCore.bas`。本轮同样被改的 `modReportPackageSelfTest.bas` 实测
**863 CRLF、0 裸 LF、无 BOM**，性质成立，补记一行即可（不是缺陷，是记录不全）。
本轮新改的 `assert-expectations.ps1`（三节）同样进这一行的复核范围——
现状 UTF-8 BOM `ef bb bf`、63 CRLF、0 裸 LF，改完必须保持。

## 六、P3：两项蔓延的处置（Spec (b)）

1. **09-17 `fix-report.md` 新增 §7 交叉索引**：超出 `plan-round2.md:171-182` 字面（该节三处修正的
   目标都在 09-18 那份），但与仓库「勘误节保留原文」惯例一致、内容属实（`fix-probes.bas` 在 HEAD
   与当前树首字节均为 `41 74 74`，确无 BOM）。**保留**，在本轮 fix-report 里追认为
   「计划外但必要的额外改动」，不再补第二份。
2. **静态断言的两条夹具例外名单**：超出 `plan-round2.md:219-220` 字面，但 `review-results.json`
   实测确含 `date9_17_2020=2020-09-17` 与 `date2020_09=2020-09-30`，不开例外门禁恒红。
   **保留**，三节下沉时把「为什么只放这两条、为什么 fail-closed」写进 helper 注释，
   规格侧在本轮 fix-report 追认。

## 本轮不做（如实记录理由）

**登记簿的基本类型偏执（Standards 3）。** `Dictionary("Count"/"Locations")` 字符串键 + 地址逗号
拼串（`:6320-6335`）、下游 `Split`（`:5974`）属实，但**失效面比报告写的窄**：登记簿里的地址来自
`valueCell.Address(False, False)`，永不含表名、永不含逗号，`CollectCalibrationExpirySuspects`
不可能因表名误切；表名是在 `:5943` 拼 `recordWs.Name & "!" & locationText` 时才出现的，
真实误切只可能发生在自测辅助 `ProofreadingLocationCoversCell`（`:5331`）。
修它的正确做法是「按**首个** `!` 切出表名、其余整段再按逗号切」，但那要先枚举结果表「位置」列的
全部产出格式（`AddProofResult` 的调用点远不止校准这一条链路），越出本轮范围；
收拢为小类型同样横跨登记/汇总/自测三处。**两件都留给独立重构轮**，本轮只在二节的勘误里
把失效机理更正到位。

**结果表「位置」列的格式不动。** 同上理由：它是产品输出，改格式会动既有门禁期望片段。

**`EvaluateCalibrationExpiryCell` 余下的数据泥团。** 沿用 `plan-round2.md:244-249` 的判断，本轮不碰。

## 先红后绿 / 可失败性验证（须实测并如实记录）

本轮无行为变更——一节补断言、三/四节为重构与文案、二/五/六节为文档。因此没有真实红态，
但**每条新增或搬动的断言都必须证明能失败**，否则等于空断言：

| 轮次 | 做法 | 期望实测结论 |
|---|---|---|
| 变异 1 | 临时把 `:5905` 的「解析失败类」文案换成年份越窗那条（只改这一处，C7 不动） | `FAIL`：一节新增的 C5 文案断言报出，消息里带实际文案；复原后 `PASS` |
| 变异 2 | 把 `Test-JsonHasNoAbsoluteDate` 指向一份注入了 `2027-09-18` 的 JSON **临时副本**（不碰入库文件） | 打印 `EXPECT FAIL json-no-absolute-date`，返回 `$false` |
| 变异 3 | 临时从 `$AllowedFixtures` 去掉一条夹具 | 断言命中 `2020-09-17`/`2020-09-30` 并判失败——证明例外名单 fail-closed；复原后 `PASS` |
| 绿 | 一至六节落地 | 10 项自测全 PASS、13 项门禁期望全满足、退出码 0 |

三节两处重构另须给出**重构前后结论一致**的证据：同一棵树上重构前后各跑一次，逐项结论相同。

## 交付前须实测并如实记录

- `RunReportProofreadingCacheSelfTests`（C5–C8 所在）、`RunReportPackageSeamSelfTests`、
  `RunDeviceExpiryRefreshSelfTests`、`RunDeviceRefreshWorkflowSelfTests` 及余下自测全 PASS
  （10 项，不得减少）
- `run-review.ps1`、`run-review-fix-checks.ps1` 各在全新 Excel 实例重跑：13 项期望全满足、
  退出码 0、`dialogs.log` 未生成
- 三条变异探针逐条实测，记录终端原文；复原后重跑取证
- 两个 JSON 同日连跑 SHA-256 一致，且与 §10.5 记录吻合
  （`fix-results-2026-09-17.json` `33a3b6b8f56c23e2…9938b5`、
  `review-results.json` `b452071a66f19e5d…368fec`）
- `python tools/build_bridge_script_module.py --check` 一致（应仍为 74963 字节、
  SHA-1 `b4f99633…`——本轮不碰桥接）
- `git diff --check` 无告警；**逐个文件点名记录**：`modEmissionReportCore.bas` 与
  `modReportPackageSelfTest.bas` 纯 CRLF（0 裸 LF）、无 BOM；三个 `.ps1`（含新改的
  `assert-expectations.ps1`）与 `review-probes.bas` 保持 UTF-8 BOM；`fix-probes.bas` 的
  无 BOM 状态如实记录而非静默
- 两个结果 JSON 尾字节 `0A`、纯 LF、BOM 完好
- 三份 diff 快照（`_core/_selftest/_scratch.diff.utf8.txt`）按原口径重新生成为当前树
- `.bas` 中 `grep LooksLikeIsoPrefixedDateText` 零命中（历史文档中的旧名除外，并已在
  fix-report 留新旧对照）
- **调用点复核口径改为 10 个**：`modDeviceExpiryRefresh.bas:700/2577/3059` +
  `modReportPackageSelfTest.bas:406/414/420/429/437/443/451` 逐字未改；
  `:461`/`:467`/`:512-516` 明确标注为本轮新增，不得再计入「既有」

实现完成后视为待 Codex Review，不声称已通过。
