# 审查问题修复记录

日期：2026-09-15。对应 `report.md` 的 1 项 P1 与 3 项 P2。

## P1：共享记录单先晚后早漏阻断 — 已修

`modDeviceExpiryRefresh.bas`：轮次状态新增 `mRoundWrittenCells`，写回成功并读回确认后
（`ApplyDeviceRefreshResult`）登记该单元格的原日期、计量系统有效期、最近校准日期、写回报告号等依据。
`ExecuteDeviceExpiryRefresh` 在收集过期设备之后、逐台查询之前调用 `AppendSharedWrittenCellVerdicts`：
本轮已被其他报告写回、对本报告已不显示为过期、且原日期早于本报告试验结束日的单元格，
用同一查询依据按本报告的试验结束日重新过 `EvaluateValidityAtTestDate` 门槛：

- 通过：登记一条不阻断记录（`SHARED_UPDATE_VALID_AT_TEST`），说明"本轮已由报告 X 更新（原 → 新）"；
- 不通过：`EXPIRED_AT_TEST_DATE` / `CALIBRATION_DATE_UNAVAILABLE`，阻断，单元格保留较晚报告写回的值。

同一报告、同一试验结束日自己刚写回的不重复判定；本报告仍判为过期并正常处理的单元格不重复登记。
门槛判定抽成 `EvaluateValidityAtTestDate`，写回路径与共享重判共用同一规则。
自测新增 E（先晚后早：较早报告阻断、记录带 R-LATE 与 EXPIRED_AT_TEST_DATE）、
F（先早后晚：结论一致）、G（本轮更新对较早报告亦有效：不阻断但登记通过记录）。

## P2：出厂编号仍被改写 — 已修

`NormalizeDeviceNumberText` 只保留首尾去空白（空格、制表符、换行、NBSP、全角空格），
删除 PEMS 后缀剥离与前缀截取（`FirstDeviceNumberSegment`、`IsPemsComponentSuffix`）。
新增 `ReadDeviceNumberCellText`：数字单元格若用全零格式（如 `0000000000`）显示前导零，
按该格式 `Format$` 补零后取文本（不用 `.Text`：列宽不够时只会得到 `####`）；其余按 `Value2` 转文本。
自测 20 改为断言 `VMJ9GFUB-GS/…`、`VMJ9GFUB-PN` 原样送查、四个编号各查一次；
新增测试 21：文本 `0045502987` 与数字 45502987 + `0000000000` 格式都解析为 `0045502987`，同轮只查一次。
若 PEMS 部件编号仍需映射到主机编号，须作为明确业务规则另行登记，不并入出厂编号精确匹配。

## P2：更新记录与实际内容不符 — 已修

公式、受保护/只读、写回异常和受控拒绝四个分支不再向 `NewDate` 写候选日期；
`NewDate` 只在写回成功且读回确认后设置，候选日期继续放在 `SystemExpiryDate`。
这四个分支的摘要都补上 `BuildDateContextText`（原有效期、计量系统有效期、最近校准日期、检测结束日期）。
审查探针现在得到 `formulaActual=2023-01-01`、`protectedActual=2023-01-01`，摘要带完整依据。

## P2：自定义外链报告包日志写错位置 — 已修

`modReportPackage.bas` 新增 `AttachReportPackageDeliveryWorkbook` / `DetachReportPackageDeliveryWorkbook`；
`AppendReportPackageLog` 写模板后，若已登记且仍打开的交付副本存在，同步写同一行（副本已关闭时跳过）。
模板继续保留完整批次历史，交付的工作版也带产物登记与终态。
`modEmissionReportCore.ExecuteCustomLinksReportPackageCore`：打开临时副本并清理凭据后登记交付副本；
`MarkReportPackageCompleted` 之后调用 `PersistDeliveryWorkbookLog` 再保存一次工作版并解除登记；
错误处理里若工作版已生成，先把失败终态写进工作版并静默保存（`PersistDeliveryWorkbookLogQuietly`），
再解除登记、关闭副本；取消路径同样先解除登记再关闭。
`modReportPackageSelfTest` 新增交付副本用例：登记后 COMPLETED 同时出现在模板与副本，解除后失败行只写模板。
本项未运行依赖弹窗与业务外链的完整出具流程。

## 验证

| 检查 | 结果 |
| --- | --- |
| VBA 自测 12 组（含新增 21、E、F、G 与交付副本用例） | 全部 PASS |
| 审查探针 `ReviewBoundaryProbe`（scratch 副本重跑，未覆盖原证据） | `formattedNumber=0045502987; pemsNumber=VMJ9GFUB-PN; lateCount=1; earlyCount=1; reverseEarlySeverity=2; formulaActual=2023-01-01; protectedActual=2023-01-01` |
| 桥接脚本 | 本轮未改动，35 项回环测试结果不变 |
| 桌面工作簿副本 `…-20260818-新模块.xlsm` | 已用修复后的模块重新生成 |

未执行真实计量系统联调与完整报告出具验证。
