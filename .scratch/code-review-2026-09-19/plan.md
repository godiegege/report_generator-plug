# 2026-09-19 修复计划（回应 `ab43ca4..HEAD` 审查）

- 审查范围：`ab43ca4..HEAD`
- 提交：`fe0cfb9`、`12c94e5`、`6ca4495`
- 当前目标：修复已确认的拒绝原因、重复登记和自测基础设施问题
- 领域依据：`CONTEXT.md`、`.scratch/device-expiry-refresh/spec.md`
- 直接依据：2026-09-19 对上述三个提交的代码审查结论
- 状态：计划完成，尚未实施

## 一、结论与范围

本轮处理以下已确认问题：

1. 文本日期在解析器内部提前执行年份窗，导致 `ceRejectYearOutOfWindow`
   对文本单元格不可达，并输出错误提示。
2. 同一拒绝单元格落入多个有效期表头扫描窗时，被重复计数和重复登记地址。
3. 日期解析失败后的可观测性由 ASCII 前缀正则猜测，中文日期形态会静默跳过。
4. 文本拒绝原因没有直接断言；公共解析器只对字符串应用年份窗。
5. 自测位置匹配、门禁状态合并、重复扫描和行宽存在已确认的维护问题。
6. 新增 diff 快照导致 `git diff --check ab43ca4..HEAD` 报告空白告警。

### 本轮边界

- 不改变 `PROOF_MIN_YEAR..PROOF_MAX_YEAR` 的取值。
- 不扩大记录单正式支持的日期输入集合。
- 记录单仍以 `xxxx-xx-xx` 为正式格式。
- 中文日期只对解析器已经识别的形态补充“失败原因可见性”，不新增接受格式。
- 不改变警告与错误的严重级别，不把疑似日期警告改成正式出具阻断。
- 不改变结果表“位置”列的对外格式。
- 不重构无关的设备查询、写回台账或报告包执行流程。

## 二、候选方案

| 优先级 | 方案 | 依据 | 风险 |
| --- | --- | --- | --- |
| 1 | 解析器返回结构化原因，拒绝登记按地址去重 | 直接消除信息丢失和下游猜测 | 中 |
| 2 | 在下游补年份复查、扩展前缀正则并提前写 `seenDateCells` | 改动较小，但继续重复解析，且可能压掉后续有效表头 | 高 |
| 3 | 新建完整日期值对象并重写所有报告日期链路 | 模型更完整，但明显超出本轮范围 | 高 |

采用方案 1。方案 2 不采用，因为把 `seenDateCells.Add` 简单移到拒绝判断前，
可能让同一格先在错误表头下被拒绝后，无法再由后续正确表头识别。方案 3 留给独立重构。

## 三、P0：让解析器拥有拒绝原因

### 3.1 新增文本解析分类

在 `modEmissionReportCore.bas` 中增加单一私有分类入口，例如：

```vba
Private Function ClassifyCalibrationExpiryText( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    ByRef datePrecision As Long) As CalibrationExpiryRejectReason
```

返回口径：

| 返回值 | 含义 |
| --- | --- |
| `ceRejectNone` | 解析成功且年份在窗口内 |
| `ceRejectNoDateSemantic` | 空值、纯数字或没有任何受支持日期形态 |
| `ceRejectParseFailed` | 命中受支持日期形态，但月、日或整体日期非法 |
| `ceRejectYearOutOfWindow` | 日期解析成功，但年份超出窗口 |

要求：

- 日期形态识别与日期合法性校验在同一入口完成。
- `2026-13-45` 和 `2026年13月45日` 均归为 `ceRejectParseFailed`。
- `9999-08-19` 解析为日期后归为 `ceRejectYearOutOfWindow`。
- 普通文本、称重次数和纯数字仍归为 `ceRejectNoDateSemantic`。
- 多日期文本继续保留“有效期取最后一个日期”的既有口径。
- 年月精度继续按月末换算，不改变现有业务结果。

可通过给 `ExtractDatesFromText` 增加“是否命中过日期形态”的出参，区分：

- 没有形态匹配；
- 有形态匹配但 `DateSerial` 往返校验失败；
- 至少存在一个合法日期。

不得继续在扫描下游用 `.Text` 正则反推解析失败原因。

### 3.2 收拢单元格分类流程

重写 `TryGetCalibrationExpiryDateForValidation` 的内部流程：

1. 校验对象、错误值和空值。
2. 对文本调用 `ClassifyCalibrationExpiryText`，只解析一次。
3. 对真实日期或数字序列先解析原始日期，再统一检查年份窗。
4. 对“无日期语义 / 解析失败”立即返回对应原因。
5. 对已解析日期检查设备名称；无名称时返回 `ceRejectNoEquipmentName`。
6. 对已解析但越窗的日期返回 `ceRejectYearOutOfWindow`。
7. 其余情况返回成功和 `ceRejectNone`。

`CalibrationExpiryCellHasDateSemantic` 若已无独立调用价值，应删除；若保留，必须成为
结构化分类入口的薄包装，不得再次解析文本或吞掉年份越窗原因。

### 3.3 统一公共解析器契约

`TryParseCalibrationExpiryValue` 的所有 Variant 分支都必须经过同一年份窗：

- 文本日期；
- `vbDate`；
- Excel/VBA 数值日期序列。

解析原始值和应用业务年份窗应拆开，供 `TryGetCalibrationExpiryDateForValidation`
取得“解析成功但年份越窗”的事实，同时让公共函数保持简单的 Boolean 契约。

### 3.4 删除下游文本猜测

删除以下内容：

- `LooksLikeYearPrefixedDateText`；
- `EvaluateCalibrationExpiryCell` 中基于 `.Text` 的前缀判断；
- 与“只有 ASCII 分隔符才像日期”有关的注释。

扫描侧按解析器返回的原因登记：

- `ceRejectParseFailed`：登记到解析失败类；
- `ceRejectYearOutOfWindow`：登记到年份越窗类；
- `ceRejectNoDateSemantic`：维持普通非日期值静默；
- `ceRejectNoEquipmentName`、`ceRejectInvalidInput`：维持静默。

## 四、P1：拒绝登记按单元格去重

### 4.1 不提前占用成功去重集合

保留 `seenDateCells` 的现有职责：只统计已成功识别的有效期格。

不得把 `seenDateCells.Add` 直接移到验证之前。原因是拒绝结论可能依赖当前表头的
设备名称上下文；过早占用会阻止同一格在后续表头下得到有效结论。

### 4.2 在拒绝登记簿内维护唯一地址

为每个拒绝原因的登记项增加 `SeenLocations` Dictionary：

```text
reason -> {
  Count,
  Locations,
  SeenLocations
}
```

`RegisterCalibrationExpiryReject` 的规则：

1. 以 `valueCell.Address(False, False)` 为唯一键。
2. 地址已存在时直接返回，不增加 `Count`，也不再次拼接地址。
3. 新地址才增加 `Count`。
4. `Locations` 仍只输出前五个唯一地址。

这样既修复重叠扫描窗的重复计数，也不改变成功路径和表头选择行为。

## 五、先红测试

### 5.1 文本年份越窗原因

在 `modReportPackageSelfTest.bas` 的文本格式 R10 用例中增加原因断言：

- `NumberFormat = "@"`；
- `TryGetCalibrationExpiryDateForValidation` 返回 False；
- `rejectReason = ceRejectYearOutOfWindow`；
- 不得为 `ceRejectNoDateSemantic`。

修复前必须因原因不符而失败。

### 5.2 公共解析器的 Variant 契约

补充固定断言：

- 文本 `"9999-08-19"`：False；
- `DateSerial(9999, 8, 19)`：False；
- 对应日期序列 Double：False；
- `DateSerial(2026, 8, 19)`：True，日期保持不变。

修复前非字符串越窗输入必须使测试失败。

### 5.3 解析失败分类

补充文本格式单元格断言：

- `2026-13-45`：`ceRejectParseFailed`；
- `2026年13月45日`：`ceRejectParseFailed`；
- 普通文本：`ceRejectNoDateSemantic`；
- 纯数字文本：`ceRejectNoDateSemantic`。

这只验证拒绝原因，不把中文日期加入正式接受集合。

### 5.4 重叠扫描窗去重

建立一个最小记录单夹具：

- 同列放置两个有效期表头；
- 两个表头相距小于 `RECORD_CALIBRATION_SCAN_DOWN_ROWS`；
- 在两个扫描窗重叠区域放置一处解析失败日期；
- 该行具有设备名称。

断言：

- 解析失败提示的 `COUNT=1`；
- 地址只出现一次；
- 警告级别和文案保持不变。

修复前必须观察到 `COUNT=2` 或重复地址。

## 六、P2：自测和门禁修正

### 6.1 修复结果表表名继承

修改 `ProofreadingLocationCoversCell`：

1. 先从完整位置文本中分离一次表名和地址列表；
2. 校验表名；
3. 再按逗号拆地址；
4. 后续地址全部继承首段表名。

增加两条自测：

- `Other!C5,C8` 不得匹配目标表的 `C8`；
- `Target!C5,C8` 必须匹配目标表的 `C8`。

### 6.2 保留门禁中的既有失败状态

两个 PowerShell 脚本不得覆盖 catch 已设置的 `$failed`：

```powershell
$expectationsFailed = -not (Test-ReviewExpectations ...)
$failed = $failed -or $expectationsFailed
```

保留 `FATAL` 结果登记；它与 `$failed` 状态是两道独立保护，不互相替代。

### 6.3 消除断言的重复结果表扫描

运行校对后一次性读取并缓存：

- C5 level/detail；
- C6 level；
- C7 level/detail；
- C8 level。

断言条件和失败消息复用缓存值。不得在同一断言中为条件和消息重复扫描结果表。

### 6.4 清理不可达和失真说明

- 把 `ceRejectParseFailed` 的注释改为实际可达语义。
- 删除“文本解析成功后再次失败”的旧控制流说明。
- 把 `TryGetCalibrationExpiryDateForValidation` 的“12 个调用点”改为 10 个。
- 更新“真实日期序列与 ISO 文本在下游汇合”的失真注释。

## 七、P3：格式与审查产物

### 7.1 行宽

修复审查范围内新增的 14 条超宽 `.bas` / `.ps1` 代码行：

- `modEmissionReportCore.bas`：10 行；
- `assert-expectations.ps1`：1 行；
- `run-review-fix-checks.ps1`：3 行。

长 `U()` 字符串按语义片段连接；PowerShell 参数和对象构造按现有缩进拆行。
不为满足行宽改变消息文本、正则或断言含义。

### 7.2 diff 快照空白

在最终代码稳定后重新生成：

- `_core.diff.utf8.txt`；
- `_selftest.diff.utf8.txt`；
- `_scratch.diff.utf8.txt`。

生成后执行 `git diff --check ab43ca4..HEAD`。目标为退出码 0；不得仅检查未提交工作树，
因为新增未跟踪或已提交的快照可能被普通 `git diff --check` 漏掉。

## 八、实施顺序与停止条件

每批只处理一个可独立验证的方案：

1. 增加第 5 节的红态断言，记录实际失败信息。
2. 实施第 3 节解析分类；只验证年份原因、解析失败原因和 Variant 契约。
3. 实施第 4 节唯一地址登记；只验证重叠扫描窗用例。
4. 实施第 6 节自测与脚本清理；验证原有门禁结论不变。
5. 实施第 7 节机械格式清理并重新生成快照。
6. 运行完整门禁和静态检查。

任一批次未消除对应红态时，先回退该批修改并重新定位，不继续叠加后续方案。

## 九、交付前验证

### 9.1 针对性验证

- 文本 R10 返回 `ceRejectYearOutOfWindow`。
- R10 提示包含“年份超出判定窗”，不包含“整体无法解析为日期”。
- ASCII 与中文非法日期返回 `ceRejectParseFailed`。
- 重叠扫描窗只登记一个唯一地址，`COUNT=1`。
- 公共解析器拒绝文本、Date 和 Double 三类越窗值。
- 表名继承自测能够先红后绿。

### 9.2 全量门禁

- `run-review.ps1`：全部期望满足，退出码 0，无 `dialogs.log`。
- `run-review-fix-checks.ps1`：全部期望满足，退出码 0，无 `dialogs.log`。
- 10 项 VBA 自测全部 PASS，不得减少测试数量。
- 两个结果 JSON 的确定性断言继续通过。
- `python tools/build_bridge_script_module.py --check` 一致。

### 9.3 静态和字节检查

- `git diff --check ab43ca4..HEAD`：退出码 0。
- 新增或修改的 `.bas` / `.ps1` 代码行不超过 100 字符。
- `.bas` 保持纯 CRLF、无 BOM。
- 既有要求带 BOM 的 `.ps1` 保持 UTF-8 BOM 和纯 CRLF。
- 结果 JSON 保持 UTF-8 BOM、纯 LF、文件末尾一个 LF。
- 清理临时变异、临时工作簿、对话框日志和调试输出。
- 最终 `git status --short` 只包含计划内文件。

## 十、验收标准

以下条件全部满足才可视为实现完成：

1. 文本、真实日期和数字日期的年份窗结论一致。
2. 拒绝原因由解析器产生，扫描下游不再依赖日期前缀正则。
3. 操作员看到的两类提示都是真实陈述。
4. 同一拒绝格在重叠扫描窗中只计数一次、地址只列一次。
5. 正式支持的日期集合没有扩大，普通数字仍不参与有效期判断。
6. 新增红态测试已证明能失败，修复后全部转绿。
7. 全量门禁、格式检查和字节检查实际执行并通过。

实现完成后仍视为待 Codex Review，不在修复报告中声称已经通过独立审查。
