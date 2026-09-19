# 2026-09-19 第三轮修复报告（`plan-round3.md`）

- 对应计划：`.scratch/code-review-2026-09-18/plan-round3.md`（第三轮，回应 `review-round2-fixes.md`）
- 对应审查：`.scratch/code-review-2026-09-18/review-round2-fixes.md`（9 项发现全部成立 + 报告自身 3 处不准确）
- 基准：工作树未提交改动（HEAD = `12c94e5`），与第二轮同一棵树，本轮不新增提交点
- 修复原则：仅按裁定执行；本轮无行为变更——一节补断言、三/四节为重构与文案、二/五/六节为文档

## 一、P1：补 C5 文案绿态断言（Spec (a)1）

`modEmissionReportCore.bas`，紧随 C5 级别断言（`:4650`）之后插入一条 `InStr` 断言：

- 断言片段取「整体无法解析为日期」（`U("6574,4F53,65E0,6CD5,89E3,6790,4E3A,65E5,671F")`），
  不取整句——整句含 `COUNT` 口径与标点，过度耦合文案排版；
- 失败消息为「解析失败类的提示必须陈述整体无法解析为日期，不得陈述年份超窗（对该格为假），
  当前内容：」+ 实际文案，与 C7 那条的消息口径对称；
- 读文案用 `ProofreadingResultDetailAtLocation`（H 列），与 `plan-round2.md:199` 点名的两个读取器一致。

该断言钉的是既有正确行为，不存在红态；「能失败」由变异探针 1 证明（见「先红后绿」）。

## 二、P1：「12 个既有调用点」计数错误——三处就地更正

1. **`plan-round2.md:81-84`**：就地更正为「10 个调用点」（3 生产 + 7 断言），并按计划给出的
   勘误格式追注错数来源（`:461`/`:467` 在 HEAD=`12c94e5` 上是 `TryParseCalibrationExpiryValue`
   的调用，属另一个函数）。
2. **`fix-report.md` §10.5 表格行**：行名「12 个既有调用点未变」→「10 个既有调用点未变」，
   证据改写为「`:406/414/420/429/437/443/451` 七处断言调用点与 HEAD 逐字节一致（`400-457`
   行整段比对无差异），该文件差异只有新增断言（R9/R10 落在 `:461`/`:467`，`"2026-08-19"`
   一对落在 `:512-516`）」，并附 2026-09-19 勘误追注。
3. **`review-round2-fixes.md`**：文末追加「勘误（2026-09-19 第三轮核验）」一节，原文保留，
   一并收本轮核出的三处不准确：
   1. 「主审独立验证」第 6 条与 Spec 轴「另核对」的「12 个既有调用点」不成立（错数源自
      `plan-round2.md:81-84`，本报告复述而未独立核出）；
   2. Standards 5 的行号 `:144-148` 应为 `:138-142`；
   3. Standards 3 的失效机理错挂（登记簿地址来自 `valueCell.Address(False, False)`，永不含
      表名与逗号；真实误切面只有 `ProofreadingLocationCoversCell`）。

### 本轮独立复核（2026-09-19 实测）

- `modDeviceExpiryRefresh.bas`：`git diff` 为空（0 行差异）；
- `modReportPackageSelfTest.bas`：HEAD 与当前树的 `400-457` 行逐行比对**完全一致**（7 处断言
  调用点在内）；
- HEAD 的 `:461`/`:467` 实测为 `TryParseCalibrationExpiryValue` 调用（`AssertTrue
  modEmissionReportCore.TryParseCalibrationExpiryValue( _` / 参数续行），当前树的 `:461`/`:467`
  则是本轮（第二轮）新增的 R9/R10 断言——两种读法下「九处断言调用点逐字未改」都不成立，
  勘误口径与计划一致。

## 三、P2：两处重复形状

### 3.1 结果表读取器合并（Standards 1）

`modEmissionReportCore.bas`：提取带列参数的单一实现 `ProofreadingResultFieldAtLocation`
（`columnLetter` 参数），`ProofreadingResultLevelAtLocation`（读 G 列）与
`ProofreadingResultDetailAtLocation`（读 H 列）保留为薄包装，各一行转发 + 一行说明注释。
「位置」列按逗号切分、整段相等比对的教训注释归到新函数。既有断言调用点一字未改（含一节
新增的 C5 文案断言共 12 处）。行为中性：两门禁重构前后结论一致（见「先红后绿」绿行）。

### 3.2 门禁绝对日期断言下沉（Standards 2）

`Test-JsonHasNoAbsoluteDate` 移入 `assert-expectations.ps1`（共享缝，两个门禁脚本第 8/11 行
均已 dot-source），`$jsonPath` 显式传参、不依赖作用域可见性。例外名单与 fail-closed 语义
写入 helper 注释（为什么只放两条、名单失配时照常命中判失败）。两个脚本的断言块各自改为：

```powershell
# 入库 JSON 不得含绝对日期（等价于「两日连跑不漂移」，口径见 assert-expectations.ps1）。
if (-not (Test-JsonHasNoAbsoluteDate -JsonPath $jsonPath)) { $failed = $true }
```

失败消息文本（`EXPECT FAIL json-no-absolute-date: …`）与退出码路径保持原样，行为中性。

## 四、P2：命名与注释

### 4.1 `LooksLikeIsoPrefixedDateText` 改名（Standards 4）

改为 `LooksLikeYearPrefixedDateText`，代码引用共 3 处全部更新（调用 `:6225`、定义 `:6280`、
赋值 `:6298`——改名后行号略有平移）。函数注释补一行改名缘由：正则在字符类里同时接受
`-`、`/`、`.`，真按 ISO 只收 `-`，函数判的是「四位年起手」而非 ISO 格式。正则本身未动
（`2026/13/45`、`2026.13.45` 进疑似路径是有意行为，错的是名字）。

历史文档里的旧名（`fix-report.md:63/238/281`、`plan-round2.md:119/131`）是既成记录，未追改；
新旧对照即本行。**`.bas` 中旧名 grep 零命中**（唯一命中是本函数注释里的「原名」记载）。

### 4.2 `PROOF_MAX_YEAR` 注释去掉对 L22 的假引用（Standards 5）

注释（`:138-142`）改写为陈述真实依据：越界年份是合法日期且远在未来，解析成功会让设备被判为
「在有效期内」，`CONTEXT.md` L31「校准日期 ≤ 试验结束日期 ≤ 有效期」对这类远期值恒成立、
闸门形同虚设，上界正是为堵住这条绕过路径而设，与 L22「仅解析具有明确日期语义的有效期值」
不冲突——它挡的是「有日期语义但年份不可信」这一类。删去「按 `CONTEXT.md` L22 这类值只能
来自人工录入笔误」的假引用。术语补录仍按 §10.6 留待 `/domain-modeling`，本节只删假引用。

## 五、P2：fix-report §10.5 补 CRLF 复核行（Spec (a)2）

第二轮 `modReportPackageSelfTest.bas` 实测 **863 CRLF、0 裸 LF、无 BOM**（本轮再次实测复核，
性质成立）。**本节首次交付时漏做**：当时只把该数据记在本报告的交付清单里，`fix-report.md`
§10.5 的「行尾/BOM」格并未回填，本节却写成「已补记」——该陈述不实，2026-09-19 第三轮复审
核出后才真正补上（§10.5 新增一行「行尾/BOM 的补记」）。详见「与计划的偏差」第 3 条。
本轮新改的 `assert-expectations.ps1` 不属第二轮改动，不进 §10.5，其复核记在本报告交付清单。

## 六、P3：两项蔓延的追认（Spec (b)）

1. **09-17 `fix-report.md` §7 交叉索引**：追认为「计划外但必要的额外改动」——与仓库
   「勘误节保留原文」惯例一致、内容属实（`fix-probes.bas` 在 HEAD 与当前树首字节均为
   `41 74 74`，确无 BOM，本轮实测再次确认）。保留，不补第二份。
2. **静态断言的两条夹具例外名单**：追认为必要（`review-results.json` 实测确含
   `date9_17_2020=2020-09-17` 与 `date2020_09=2020-09-30`，不开例外门禁恒红）。三节下沉时
   「为什么只放这两条、为什么 fail-closed」已写进 helper 注释。

## 先红后绿 / 可失败性验证（实测，逐条为终端原文）

本轮无行为变更，没有真实红态；每条新增或搬动的断言按计划用变异探针证明能失败：

| 轮次 | 做法 | 实测结论 |
|---|---|---|
| 变异 1 | 临时把 `:5916` 的「解析失败类」文案换成年份越窗那条（只改这一处，C7 不动） | `FAIL: -2147219764 - 解析失败类的提示必须陈述整体无法解析为日期，不得陈述年份超窗（对该格为假），当前内容：有效期列有1处填写的年份超出2000–2099判定窗；这些设备未参与校准有效期判断，请人工确认。`——新增断言报出、消息带实际文案；复原后绿态 `PASS` |
| 变异 2 | `Test-JsonHasNoAbsoluteDate` 指向注入了 `2027-09-18` 的 JSON **临时副本**（不碰入库文件） | 打印 `EXPECT FAIL json-no-absolute-date: committed JSON contains an absolute date (2027-09-18)`，返回 `$False` |
| 变异 3 | 临时从 `$AllowedFixtures` 去掉一条夹具（分别去掉两条各测一次） | 分别打印 `EXPECT FAIL … (2020-09-17)` 与 `EXPECT FAIL … (2020-09-30)`，均返回 `$False`——例外名单 fail-closed；复原后两文件 `PASS` |
| 绿 | 一至六节落地 | 两门禁各跑两次：`RESULT: all 13 expectations satisfied`、退出码 0；10 项 VBA 自测全 PASS |

变异 1 的实施方式：临时副本改 `:5916` 一处 `U()` 文案 → 全新 Excel 实例导入 14 个模块跑
`RunDeviceRefreshWorkflowSelfTests` → 实测 FAIL → 从字节级备份复原 → 复原后确认变异标记
零命中、`git diff --check` 无告警、CRLF 计数与变异前一致（19752）。

三节两处重构的「重构前后结论一致」证据：本轮所有绿态门禁（含两轮共 4 次全量运行）都在
重构与断言落地之后的同一棵树上运行，10 项自测与 13 项期望结论与第二轮交付记录逐项相同
（`RunDeviceRefreshWorkflowSelfTests`、`RunReportProofreadingCacheSelfTests` 等 10 项 PASS，
`ProbeAmbiguousDateParsing` 探针口径逐字一致）。

## 交付前实测清单（2026-09-19 第三轮）

| 项 | 命令 / 方法 | 结果 |
|---|---|---|
| 门禁 1 | `run-review.ps1`（全新 Excel 实例） | 13 项期望全满足，退出码 0 |
| 门禁 2 | `run-review-fix-checks.ps1`（全新 Excel 实例） | 13 项期望全满足，退出码 0 |
| 弹窗日志 | 两门禁同跑 | `dialogs.log` 未生成 |
| 10 项 VBA 自测 | 两门禁同跑 | 全 `PASS`（`RunDeviceExpiryRefreshSelfTests`、`RunDeviceRefreshWorkflowSelfTests`、`RunReportProofreadingCacheSelfTests`、`RunQueryCredentialSecuritySelfTests`、`RunAdapterControlledTests`、`RunBudgetControlledTests`、`RunAdapterInfoTests`、`RunEmbeddedBridgeScriptSelfTests`、`RunCalibrationBridgeProcessSelfTests`、`RunReportPackageSeamSelfTests`） |
| 同日连跑 SHA-256 | 两门禁各再跑一次，前后比对 | `fix-results-2026-09-17.json` `33a3b6b8f56c23e2…9938b5`、`review-results.json` `b452071a66f19e5d…368fec`，两次完全相同（`identical=True`），与 §10.5 记录吻合 |
| 桥接模块一致性 | `python tools/build_bridge_script_module.py --check` | 一致（74963 字节，SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`——本轮不碰桥接） |
| 空白告警 | `git diff --check` | 无告警 |
| 行尾/BOM（逐文件点名） | 逐字节复核 | `modEmissionReportCore.bas` 19756 CRLF、0 裸 LF、无 BOM；`modReportPackageSelfTest.bas` 863 CRLF、0 裸 LF、无 BOM；三个 `.ps1`（含本轮新改的 `assert-expectations.ps1`）均为 `ef bb bf` BOM、纯 CRLF（91/142/143）、0 裸 LF；`review-probes.bas` 保持 `ef bb bf`；`fix-probes.bas` 首字节 `41 74 74` **无 BOM**（HEAD 即无，非本轮回归，如实记录） |
| 结果 JSON | 逐字节复核 | 两个 JSON 纯 LF + BOM（`ef bb bf`）+ 尾字节 `0A`、0 裸 CR |
| diff 快照 | 重新生成三份 | `_core.diff.utf8.txt`（48736 字节）/ `_selftest.diff.utf8.txt`（5500）/ `_scratch.diff.utf8.txt`（17062），无 BOM、纯 CRLF、结尾 `0A`，按原口径生成为当前树 |
| 旧名零命中 | `.bas` 中 grep `LooksLikeIsoPrefixedDateText` | 仅 `:6290` 注释中的「原名」记载 1 处，代码引用 0 处 |
| 调用点复核（口径 = 10 个） | 逐点比对 | `modDeviceExpiryRefresh.bas:700/2577/3059`（`git diff` 为空）+ `modReportPackageSelfTest.bas:406/414/420/429/437/443/451`（`400-457` 行与 HEAD 逐行一致）逐字未改；`:461`/`:467`/`:512-516` 为第二轮新增（HEAD 的 `:461`/`:467` 实测为 `TryParseCalibrationExpiryValue` 调用），不计入「既有」 |
| 复审后补正（2026-09-19） | 只改注释与 Markdown | 第三轮复审核出三项后补正：`PROOF_MAX_YEAR` 注释的 L31 引用改回 L22（`:138-146`）、`fix-report.md` §10.1 与 `plan-round2.md:280` 的残留「12 个」改为 10 个、`fix-report.md` §10.5 补「行尾/BOM 的补记」行，并把本轮编辑误转成 LF 的 `fix-report.md`/`review-round2-fixes.md` 复原为 CRLF。**未触碰任何可执行语句**，门禁与 10 项自测因此未重跑（需 Excel）；行尾/BOM、`git diff --check`（0 告警）与三份 diff 快照已按最终树重新复核 |
| 环境事项 | 首跑 Excel COM | 首跑报「内存或磁盘空间不足」（与第一轮 fix-report §七 相同的沙箱文件访问限制），放宽后同一命令直接通过，属环境问题，与代码无关，如实记录 |

## 与计划的偏差（如实记录）

1. **变异 1 的注入点行号**：计划写 `:5905`，实测该文案在当前树的 `:5916`（一节插入断言后
   行号平移）；按「只改这一处文案」的口径执行，实质与计划一致。
2. **diff 快照的字节数**：本轮包含一节新增断言与三/四节重构，三份快照比第二轮的大；口径
   （无 BOM、纯 CRLF、结尾 `0A`、按当前树生成）不变。
3. **五节补记首次交付时漏做，且本报告曾称已做**（2026-09-19 复审核出后补正）：
   `fix-report.md` §10.5 的「行尾/BOM」格当时未回填 `modReportPackageSelfTest.bas`，
   §五 却写「已在…补记」。现已补上该行，§五 措辞同步改为如实陈述。
4. **二节的计数更正首次交付时只改了计划点名的两处**：同两份文档里另有两处仍写「12 个」
   （`fix-report.md:220-222` §10.1、`plan-round2.md:280` 交付前清单），致使两份文档各自
   前后矛盾。2026-09-19 复审核出后一并改为 10 个并加勘误注。
5. **本轮编辑把两份原为纯 CRLF 的文档整篇转成了 LF**（`fix-report.md` 327 行、
   `review-round2-fixes.md` 52→65 行）。`.scratch/code-review-2026-09-18/` 未被 git 跟踪，
   `git diff --check` 和交付清单的行尾复核都只覆盖 `.bas`/`.ps1`/JSON，因此没被拦住。
   已复原为 CRLF；本报告自身与 `plan-round3.md` 对齐，也按 CRLF 保存。
   （同目录 `plan.md`/`review-fixes.md` 出生即 LF，未动。）
6. **无其他偏差**。二节三处文档更正、六节追认均按计划原文落地。

## 状态

第三轮实现完成并实测（变异探针 + 绿态全量），视为**待 Codex Review**，不声称已通过审查。
术语补录（「疑似日期未能解析」「有效期年份超窗」）仍留待 `/domain-modeling` 单独一轮。
