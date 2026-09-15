# 计量设备查询只按出厂编号匹配

日期：2026-09-15。

## 背景

现场校对（nast-pve 工作站）首次跑通设备有效期自动更新后，两台过期设备都报
`编号未在计量系统中找到`：记录单"编号"列给出的是 `503585`、`0045502987`。
在计量系统客户端按同样的号能查到记录，但两者是不同字段：

| 记录单"编号"列 | 计量系统管理编号（`bzyqb.yqbh`） | 仪器 | 有效日期 |
| --- | --- | --- | --- |
| 503585 | BZ26040019 | 底盘测功机 | 2027-02-03 |
| 0045502987 | BZ26090009 | 电子天平 | 2026-08-26 |

桥接脚本原来执行 `where bzyqb.yqbh = :yqbh`，即拿出厂编号去比管理编号，
永远匹配不上；记录单里根本没有管理编号这一列。

## 决策（用户给定）

1. 设备查询条件统一为 `where bzyqb.ccbh = :deviceNo`，只按出厂编号精确匹配。
2. 删除按管理编号 `yqbh` 匹配的逻辑，不做 `yqbh OR ccbh` 回退。
3. 设备编号全流程按字符串处理，只做首尾去空格，不允许 CLng/CInt/Val，
   `0045502987` 的前导零必须保留。
4. 匹配结果：0 条 `DEVICE_NOT_FOUND`；1 条 `QUERY_SUCCESS`；多条 `DEVICE_MULTIPLE_MATCHES`，不自动选择。
5. 成功时返回输入出厂编号、管理编号 `yqbh`、仪器名称 `yqmc`、检定日期 `jdrq`、有效期 `yxrq`、内部 `sid`。
6. 不改认证、会话、MessagePack 与 MIDAS 解码逻辑。

select 列表只取第 5 条要求的字段（`yqbh, ccbh, yqmc, jdrq, yxrq, jddw2, sid`），
未加入用户示例 SQL 里的 `jdzq`、`jdjg`、`jdsj2`：这三列不在要求之内，且列名尚未在服务端验证，
加进去反而可能让整条查询被拒。

## 代码改动

| 文件 | 改动 |
| --- | --- |
| `calibration_bridge/bridge.vbs` | `DEVICE_SQL` 改为 `where bzyqb.ccbh = :deviceNo`，参数名 `deviceNo`；`QueryDevice` 入口 `device = Trim(CStr(device))`；解码字段增加 `ccbh/yqmc/jdrq/sid`；`DeviceResult` 只校验返回记录的 `ccbh` 与请求一致，多条即 `DEVICE_MULTIPLE_MATCHES`；成功结果新增 `management_number`、`device_name`（UTF-16 Base64）、`calibration_date`、`sid` 四个节点，失败时为空；命令行 `/device:` 只去首尾空格并回显附加信息 |
| `modCalibrationBridgeScript.bas` | 由 `tools/build_bridge_script_module.py` 重新生成，SHA-1 `5999123393…` |
| `modCalibrationBridge.bas` | 新增 `OptionalNodeText`（缺节点返回空串，兼容旧脚本与自测替身）；成功结果附带 `ManagementNumber/DeviceName/CalibrationDate/Sid` |
| `modDeviceExpiryRefresh.bas` | 工作流结果携带管理编号与仪器名称；更新记录文案在"设备：…; 适配器来源：…;"后追加"管理编号：…; 仪器名称：…;"（只有查询命中时出现）；国环编号排除注释改为按出厂编号匹配 |
| `modEmissionReportCore.bas` | 顺带修复"原始记录设备有效期"文案：`已早于` 后误拼了一句备注，改为"已早于车辆试验结束日期" |
| `calibration_bridge/README.md`、`CONTEXT.md` | 生产入口、设备编号口径（出厂编号，保留前导零）、结果字段、错误码含义 |
| `.scratch/login-model-two-layer/test_login_model.py`、`.scratch/code-review-2026-09-12/test_bridge_review.py` | 断言改为 `where bzyqb.ccbh = :deviceNo`，替身响应带 `ccbh` 列；顺带修正自 813779f 起就过期的断言（未确认密码形式在握手前拒绝，不发请求） |
| `tools/import_modules_into_workbook.ps1` | 新增：把仓库全部模块导入工作簿副本并跑来源诊断（同名旧模块先移除） |

## 验证

| 项目 | 结果 |
| --- | --- |
| `test_factory_number_query.py`（本目录，6 项） | PASS：只用 ccbh 条件、不含 `:yqbh`、前导零与空格处理、0/1/多条判定、ccbh 不一致拒绝、附加节点 |
| `test_login_model.py`（17 项）+ `test_bridge_review.py`（12 项） | PASS，合计 35 项通过 |
| `python tools/build_bridge_script_module.py --check` | 一致 |
| VBA 自测 12 项（新 Excel 实例导入全部模块，含 RunEmbeddedBridgeScriptSelfTests、RunCalibrationBridgeProcessSelfTests） | 全部 PASS |
| 桌面工作簿副本 `…-20260818-新模块.xlsm` | 已用新模块重新生成，内嵌脚本目录 `59991233932078a0` |

未做的验证：本机到 192.168.133.24 不通（NETWORK_TIMEOUT），`ccbh` 列名与真实响应
只能在现场确认。预期：`0045502987` → 管理编号 BZ26090009、有效期 2026-08-26；
`503585` → BZ26040019、2027-02-03。若服务端拒绝该列名，会表现为 `QUERY_SERVER_REJECTED`。

## 现场操作

1. 用桌面上重新生成的副本，或在现场工作簿里重新导入
   `modCalibrationBridgeScript`、`modCalibrationBridge`、`modDeviceExpiryRefresh`、`modEmissionReportCore`。
2. 先用命令行验证一台设备（密码在提示处输入）：
   `cscript //NoLogo <bridge.vbs> /interactive /host:192.168.133.24 /bootstrapuser:001 /username:PFSCXZH /device:503585`，
   应输出 `status=QUERY_SUCCESS`、`date=2027-02-03`、`management_number=BZ26040019`。
3. 再跑一次报告校对：电子天平仍应阻断（有效期 2026-08-26 早于试验结束日 2026-09-12），
   但更新记录里应写明"管理编号：BZ26090009; 仪器名称：电子天平"，而不再是"编号未在计量系统中找到"。

## 追加：写回门槛（同日第二项要求）

### 规则

"报告里的日期陈旧"和"设备在检测当日确实已过期"不能同样处理。自动更新改为：

```
按出厂编号查询计量系统 → 取得最近校准日期 jdrq + 最新有效期 yxrq
校准日期 <= 检测结束日期 <= 有效期  → 允许更新报告中的有效期（处理：自动更新）
校准日期 >  检测结束日期            → 不替换，EXPIRED_AT_TEST_DATE（事后校准不能追溯覆盖）
有效期   <  检测结束日期            → 不替换，EXPIRED_AT_TEST_DATE（检测时确实已过期）
计量系统未返回校准日期              → 不替换，CALIBRATION_DATE_UNAVAILABLE（无法确认）
```

不替换的三种情况保留原值并阻断。这推翻了 `CONTEXT.md` 原"更新后有效性判断"（即使最新校准发生在试验之后也按有效期判断）
和 `.scratch/device-expiry-refresh/spec.md` 的"不增加历史校准区间门槛"，两处已同步修订。
"日期相同"分支行为不变（不写回，仍过期则阻断）。

### 更新记录不做无痕覆盖

摘要逐项登记：设备（出厂编号）、管理编号、仪器名称、数据来源、原有效期、计量系统有效期、
最近校准日期（校准晚于检测结束日时标为"下一次校准日期"）、检测结束日期、处理、状态、查询时间。
不替换时"当前内容"列只显示原日期，不再出现"原日期 → 新日期"的误导写法。

### 代码改动

| 文件 | 改动 |
| --- | --- |
| `modDeviceExpiryRefresh.bas` | `CreateQueryResult` 增加 `calibrationDate/calibrationDateAvailable`；`ApplyDeviceRefreshResult` 在"日期不同"分支前加入三段门槛，结果携带 `TestEndDate/SystemExpiryDate/CalibrationDate`；新增写回状态 `EXPIRED_AT_TEST_DATE`、`CALIBRATION_DATE_UNAVAILABLE`；摘要改为 `BuildDateContextText` 逐项登记；受控替身默认校准日期 2000-01-01，新增 `LATE-CAL`、`STILL-EXPIRED`、`NO-CAL-DATE` 场景 |
| `modCalibrationBridge.bas` | 从桥接结果的 `calibration_date` 解析最近校准日期（`TryParseIsoDate`），缺失或不可解析按"不可用"传给工作流 |
| `modDeviceExpiryRefreshSelfTest.bas` | 工作流自测新增 A（校准晚于检测结束日）、B（最新有效期仍早于检测结束日）、C（无校准日期）三个不替换场景和 D（检测当日有效则替换并写明依据） |
| `CONTEXT.md`、`calibration_bridge/README.md`、`.scratch/device-expiry-refresh/spec.md` | 术语与写回规则同步 |

### 验证

VBA 自测 12 项（含新增 A–D）全部 PASS；桥接脚本本身未再改动，35 项回环测试结果不变。
现场仍需用真实数据确认：电子天平 0045502987 在检测结束日 2026-09-12 的记录应为
"计量系统有效期：2026-08-26; 最近校准日期：2025-08-27; 处理：日期相同，未更新。仍过期，阻断。"
