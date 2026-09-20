# 2026-09-19 修复报告（按 plan.md 实施）

- 计划：`.scratch/code-review-2026-09-19/plan.md`
- 基线：`ab43ca4`（审查范围 `ab43ca4..HEAD`，即 `fe0cfb9`、`12c94e5`、`6ca4495`）
- 状态：计划项已实施并通过门禁；**仍视为待 Codex Review，未经过独立审查**

## 一、改动清单

| 计划节 | 结论 |
| --- | --- |
| §3.1 解析器返回结构化原因 | `TryParseCalibrationExpiryText` → `ClassifyCalibrationExpiryText`，返回 `CalibrationExpiryRejectReason` |
| §3.2 收拢单元格分类流程 | 新增 `ClassifyCalibrationExpiryCell`，值只解析一次；年份窗移到设备名判定之后 |
| §3.3 统一公共解析器契约 | 新增 `TryParseCalibrationExpiryRawValue`，三条 Variant 分支共用同一道年份窗 |
| §3.4 删除下游文本猜测 | 删除 `LooksLikeYearPrefixedDateText` 与 `.Text` 前缀判断 |
| §4 拒绝登记按单元格去重 | 登记项增加 `SeenLocations`，按 `Address(False, False)` 唯一 |
| §5 先红测试 | 6 项红态已实测（见第三节） |
| §6.1 结果表表名继承 | `ProofreadingLocationCoversCell` 先整串取表名再切地址 |
| §6.2 门禁保留既有失败状态 | 两个脚本改为 `$failed = $failed -or $expectationsFailed` |
| §6.3 消除重复结果表扫描 | 断言值一次性读入本地变量，条件与失败消息共用 |
| §6.4 清理失真说明 | 枚举注释、汇合点注释、调用点计数已更新 |
| §7.1 行宽 | 审查范围内新增的超宽行已全部拆到 ≤100 列 |
| §7.2 diff 快照与空白检查 | 见第四节「与计划的差异」 |

### 关键行为变化

1. **文本格式的越窗日期**（`NumberFormat="@"` 的 `9999-08-19`）此前被判成
   `ceRejectNoDateSemantic`，提示行输出「整体无法解析为日期」——对该格是假陈述。
   现在与真实日期序列一致地落在 `ceRejectYearOutOfWindow`。
2. **中文写法的非法日期**（`2026年13月45日`）此前整类静默，现在与 ASCII 写法同样
   归入 `ceRejectParseFailed` 并出提示行。仅补「失败原因可见性」，**未扩大正式接受
   的日期集合**。
3. **重叠扫描窗**下同一格只登记一次（此前计数两次、地址列出两次）。
4. **公共解析器对外契约**：`TryParseCalibrationExpiryValue(DateSerial(9999,8,19))`
   此前为真、同义文本为假；现在三类 Variant 入参结论一致。
5. **提示文案口径**：解析失败类由「处填写起手是四位年、但整体无法解析为日期；这些
   设备……」改为「处填写含日期形态、但整体无法解析为日期；这些填写……」。判别依据
   已不是「起手四位年」，且按 §3.2 的步骤顺序，无设备名的行也可能落进本类，主语
   用「这些设备」不再为真。

## 二、门禁结果（实际执行）

| 项目 | 结果 |
| --- | --- |
| `run-review.ps1` | `RESULT: all 13 expectations satisfied`，exit 0，无 `dialogs.log` |
| `run-review-fix-checks.ps1` | `RESULT: all 13 expectations satisfied`，exit 0，无 `dialogs.log` |
| VBA 自测 | 两个门禁各 10 项全部 PASS，测试数量未减少 |
| 两个结果 JSON | 运行后与入库版本逐字节一致（未出现在 `git status`） |
| `build_bridge_script_module.py --check` | 一致：74963 字节，SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7` |
| `git diff --check ab43ca4..HEAD` / 含工作树 | 均 exit 0 |
| 行宽 | 本次新增/修改行与审查范围内新增行均 ≤100 列 |
| 字节 | `.bas` 无 BOM、纯 CRLF；`.ps1` UTF-8 BOM、纯 CRLF；结果 JSON BOM + 纯 LF + 末尾一个 LF |

`ProbeAmbiguousDateParsing` 的输出与修复前基线逐字相同，说明既有日期语义与解析口径
没有漂移。

## 三、红态证据（定点回退实测）

每条都对已修复的代码做定点回退，确认对应断言确实变红，然后还原：

| 回退 | 失败断言 |
| --- | --- |
| 文本越窗改回 `ceRejectNoDateSemantic` | `A text-formatted date beyond the year window must be rejected as out-of-window. Expected=YEAR_OUT_OF_WINDOW; Actual=NO_DATE_SEMANTIC` |
| 年份窗改回只卡文本分支 | `The shared expiry parser must reject a Date beyond the year window.` |
| 取消 `ceRejectParseFailed` 分类 | `An illegal ASCII date must be rejected as a parse failure. Expected=PARSE_FAILED; Actual=NO_DATE_SEMANTIC` |
| 中文形态不再计入「命中形态」 | `中文写法的非法日期必须同样出提示行，当前结果表：`（空）<br>`An illegal Chinese date must be rejected as a parse failure, not silently. Expected=PARSE_FAILED; Actual=NO_DATE_SEMANTIC` |
| 取消拒绝登记去重 | `重叠扫描窗下同一格只得登记一次，当前位置串：新记录单!C5,C12,C13,C12,C13` |
| 取消位置串表名校验 | `其他表的位置串不得命中本表的同名单元格。` |

## 四、与计划的差异（需复核）

1. **§6.4 调用点计数**：计划要求把「12 个调用点」改成 10 个。实测两个数都不对，
   且本轮一度写进注释的「11 个（生产 3 + 自测 8）」同样是错的——那是自测改用
   名字接缝之前的中间态计数，改完没有重算。口径如下：
   - 本轮修改**前**（`6ca4495`）不关心拒绝原因的既有外部调用点共 **12 个**：
     生产 3 个（`modDeviceExpiryRefresh.bas:700/2577/3059`）、自测 9 个。
   - 本轮修改**后**为 **16 个**：生产 3 个不变，自测因新增分类用例增至 13 个。
   结论：注释不再保存任何会随自测漂移的调用点总数，只说明「不关心原因的调用者
   省略该出参即可」。
2. **§7.2 快照位置**：计划要求重新生成 `.scratch/code-review-2026-09-18/` 下的三个
   `_*.diff.utf8.txt`。实际把本轮快照生成在 `.scratch/code-review-2026-09-19/`，
   09-18 的三个文件保持原样——它们是那一轮的证据，覆盖写会让历史证据失真。
3. **§7.2 空白告警的根因**：unified diff 的上下文行本身以一个空格起头，空行的上下文
   行因此只有一个空格，重新生成不可能消除 `git diff --check` 的 trailing whitespace
   告警。改为在 `.gitattributes` 为 `.scratch/**/*.diff.utf8.txt` 关闭空白检查
   （计划未提及此文件）。
4. **枚举类型不跨模块**：自测原本按计划直接断言 `rejectReason`，但实测在门禁的
   `VBComponents.AddFromString` 动态装载方式下，别的模块里出现「以
   `CalibrationExpiryRejectReason` 为类型的局部变量」会让 Excel 进程直接崩溃
   （`Application.Run` 返回 0x800706BE；同一行改成 `As Long` 立即恢复 PASS）。
   因此改为经 `CalibrationExpiryRejectReasonNameForTest` 断言稳定名字，
   枚举类型只在声明它的模块内部当类型用。
5. **无设备名 + 非法日期的行**：按 §3.2 的步骤顺序（先返回解析失败、再判设备名），
   这类行由静默改为出提示行。文案主语已同步改成「这些填写」以保持为真，但这是
   本轮引入的可见行为变化，请复核是否符合 CONTEXT.md L22 的意图。
