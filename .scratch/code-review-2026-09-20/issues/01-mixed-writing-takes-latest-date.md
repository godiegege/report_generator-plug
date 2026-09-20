# 01：混写中文与 ISO 的有效期格取到最晚那个日期

Status: ready-for-agent

**What to build:** 有效期格里同时出现中文写法和 ISO 写法的日期时，校对必须按最晚那个日期
判定设备是否过期。填 `2026年8月19日-2029-08-18` 的设备实际有效到 2029-08-18，校对不得
把它报成「检测时设备已过期」，不得因此阻断正式出具，也不得按过期设备向计量系统发起
查询与写回。

**Blocked by:** None (can start immediately).

- [x] `2026年8月19日-2029-08-18` 经公共有效期解析入口被接受，且取到 `2029-08-18`。
- [x] 中文与 ISO 两套日期形态都对整串判定，前者的命中数量不再决定后者是否参与。
- [x] 命中按在原文中的起始位置升序交给调用方，取舍不依赖两套形态的判定先后。
- [x] 跨两种形态出现跨度重叠时，保留起始位置靠前者，规则确定、同一输入每次同一结论。
- [x] 形态命中标志的置位时机不变：独立词元即置位，与是否组出合法日期无关；
      因此 `2026-13-45`、`2026年13月45日` 仍归 `PARSE_FAILED` 并出提示行。
- [x] `2026-08-19-2029-08-18` 仍取 `2029-08-18`；`2020年9月` 仍取 `2020-09-30`；
      `有效期至2026-08-19` 仍取 `2026-08-19`。
- [x] 报告日期链路既有的固定文本断言（`2026-08-19 2029-08-18` → 取 `2026-08-19`）继续通过。
- [x] 新增断言落在 `RunReportPackageSeamSelfTests` 的固定文本段，不碰夹具、不新增测试接缝、
      不新增生产测试入口。
- [x] 定点变异（还原「中文命中后跳过 ISO」）时新断言转红，其余断言不受影响；恢复后无残留。
- [x] 年份窗、拒绝原因枚举、警告级别与提示文案保持不变。
- [x] 两个 Excel 门禁均满足全部 13 项期望，10 项 VBA 自测全部 PASS，退出码为 0。
- [x] 无意外对话框日志，两个结果 JSON 无内容漂移。

## Comments

2026-09-20（审查提出，尚未实施）：缺陷出在日期抽取入口——中文形态的循环跑完后，
只有候选集合为空时才跑 ISO 形态的循环。上一轮为两个循环各自加了词元锚定，
但没有动这道门。

实测推演（未在 Excel 中运行）：有效期格填 `2026年8月19日-2029-08-18` 时，中文循环命中
`2026年8月19日` 并组出合法日期，候选集合非空，ISO 循环因此整段跳过，`2029-08-18` 从未
进入候选。文本分类入口取候选集合最后一个，得到 2026-08-19。若关联报告的试验结束日期为
2027 年，该设备被判为过期：结果表出 severity 2 的「设备校准/检定有效期已早于车辆试验
结束日期」，阻断正式出具，并按过期设备发起一次计量系统查询与写回——而设备实际有效到
2029-08-18。

**实现要点**：排序必须发生在把候选交给调用方之前。不要试图在调用方侧「统一」首/末口径
——有效期取最后一个、报告日期取第一个是既有裁定；本票只负责让「第一个」和「最后一个」
在两种写法下都指向原文里真正的第一个和最后一个。候选集合的返回形状（调用方按下标取
首/末）保持不变，避免波及调用点。

**与议题 04 的关系**：同一处排序修复会让报告日期链路的「取最先出现的日期」在混写下也
恢复正确，但本票的接缝观察不到那一侧。该方向由议题 04 单独验证，04 阻塞于本票。

2026-09-20（实施完成，仍待独立审查）：本票已实现，证据如下。

**改动**：`modEmissionReportCore.bas` 的 `ExtractDatesFromText` 取消「中文命中就跳过
ISO」的门控，两套正则都对整串执行；命中不再直接进结果集合，而是由新增私有
`CollectDateCandidates` 收成 `(起始下标, 跨度长度, 日期)` 三元组，经新增私有
`OrderDateCandidates` 按起始下标升序插入排序后，丢掉与已保留命中跨度重叠的后来者，
最后才把日期按下标顺序交给调用方。原 `AddValidDateToCollection` 由新增私有
`TryBuildValidDate` 取代（同样的回读校验，改成返回是否组出合法日期）。
`shapeMatched` 的置位时机一字未动：仍在 `DateShapeIsStandalone` 通过时置位，
与是否组出合法日期无关。调用方按下标取首/末的返回形状不变，报告日期链路的
「取第一个」与有效期入口的「取最后一个」两条既有裁定都未改动。

`modReportPackageSelfTest.bas` 在 `RunReportPackageSeamSelfTests` 的固定文本段
（既有 `"2026-08-19 2029-08-18"` 一对之后）新增两条断言：混写文本被接受、
取到 `2029-08-18`。未碰夹具、未新增测试接缝、未新增生产测试入口。

**红态（修复前实测）**：

```text
RESULT: FAIL: -2147218102 - A cell mixing Chinese and ISO date shapes must take
the latest date. Expected=2029-08-18; Actual=2026-08-19
```

**定点变异**（只还原「中文命中后跳过 ISO」这道门，即
`If candidates.Count = 0 Then CollectDateCandidates ..., regexIso, ...`）：新断言转红，
消息与上面逐字相同；同一变异下 `RunDeviceRefreshWorkflowSelfTests` 仍 `PASS`
（报告日期链路的既有固定文本 `2026-08-19 2029-08-18` → `2026-08-19` 不受影响）。
变异代码已还原，`Select-String 'If candidates.Count = 0 Then'` 在全部 `.bas` 中无命中。

**门禁与静态检查**：`run-review.ps1` 与 `run-review-fix-checks.ps1` 均
`all 13 expectations satisfied`、退出码 0、各 10 项 VBA 自测 PASS、未生成 `dialogs.log`；
两个结果 JSON 与 `HEAD` blob 逐字节相同（1624 B / 1580 B，含 BOM、纯 LF、尾字节 `0A`），
无内容漂移；`tools/build_bridge_script_module.py --check` 一致（74963 字节，
SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`）；`git diff --check` 退出码 0；
新增行均 ≤100 列；两个被改 `.bas` 保持无 BOM、纯 CRLF（0 裸 LF）。

2026-09-20（本轮独立审查处理）：`/code-review` 两轴复审 `3f88e48`，结论与处置如下。

**Spec 轴：忠实且正确，无实质缺口、无越界。** 复审逐条核对本票勾选项与红态/变异证据
（`-2147218102` = `vbObjectError + 3402` 即 `AssertEqual` 的抛错号、变异后消息逐字一致、
纯 ISO 的报告日期断言在变异下仍绿、变异代码无残留），并确认 `shapeMatched` 不可能新增置位
（ISO 循环原先只在 `results.Count = 0` 时跑，而那要求中文已组出合法日期、即已置位），
故「形态命中标志的置位时机不变」成立。两条记录在案、不改代码的观察：

1. 重叠取舍是与「已保留的最后一个跨度」比较，不是两两比较——规格本身把这条写成防御性
   约定（`spec.md:181-183`），当前形态下不可复现，保留现写法。
2. **覆盖面更正**：`ExtractDatesFromText` 还有第三个消费方 `TryGetRecordDateFromCell`
   （`modEmissionReportCore.bas:6930`）也按下标取末位，混写下的结论同样随之改变，而规格
   `spec.md:42` 只点了有效期与报告日期两条链路。该函数是 `Private`，本票又明令「不新增
   生产测试入口」，因此不为它加断言；在此登记为已知且方向正确的附带影响——它取「最后一个」
   的语义现在同样指向原文里真正的最后一个。

**Standards 轴：无既有标准违例。** 中文注释与日期出处、`ChrW$` 拼 CJK 字面量、既有
`AssertTrue`/`AssertEqual`、≤100 列、无 BOM 纯 CRLF、`git diff --check` 均复核通过。
提出 4 条基线异味（都是判断题），处置：

- 「`Set OrderDateCandidates = New Collection` 是死存储」——**证伪**。VBA 函数返回对象时
  返回值初值为 `Nothing`，实测探针（`NoSet.Add "x"` 不先 `Set`）报 `callErr=91`、
  `countErr=91`、`Is Nothing = True`，即 error 91「未设置对象变量」。该 `Set` 是必需的。
- 三元组靠魔数下标读（Primitive Obsession）——**采纳**。VBA 的 `Collection` 只装 `Variant`，
  用户自定义 `Type` 放不进 `Variant`，故保留数组作载体，但把 `candidate(0)/(1)` 按名拆成
  `candidateStart`/`candidateSpan` 再比较。
- `existing` 名字不达意（Mysterious Name）——**采纳**，改名 `orderedItem`。
- 「重叠取舍属投机性抽象」（Speculative Generality）——**不采纳**，它是规格明确要求写进
  实现的（`spec.md:104-105`）。
  另把返回集合改为与 `ExtractDatesFromText` 同形的局部 `result` + `Set` 赋值。

**复审后的复跑**：`run-review.ps1` 与 `run-review-fix-checks.ps1` 均
`all 13 expectations satisfied`、退出码 0、各 10 项 VBA 自测 PASS、未生成 `dialogs.log`；
两个结果 JSON 仍与 `HEAD` blob 逐字节相同（1624 B / 1580 B），无内容漂移；
`tools/build_bridge_script_module.py --check` 仍一致（74963 字节，同一 SHA-1）；
`git diff --check` 退出码 0；`modEmissionReportCore.bas` 保持无 BOM、纯 CRLF。
