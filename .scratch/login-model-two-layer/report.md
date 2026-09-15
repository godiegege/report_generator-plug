# 登录模型改造：Bootstrap 握手 + 业务用户本地校验

日期：2026-09-14。
依据：桌面文档《计量系统登录模块_编程实现文档_v4.md》（内含接入账号实样，未复制进仓库）。

## 改前模型与问题

改造前 `bridge.vbs` 把业务账号密码直接编成
`Base64(业务用户名:业务密码)` 发给 `/api/dssAuthentication/shake`。
文档第 2 节明确该模型错误，且第 22 节要求"业务密码不得发送到 /shake"。
该路径此前只完成离线验证，未做过内网在线联调，因此切换模型不影响已验证过的行为。

## 改后模型

1. 接入层：接入账号做 `POST /api/dssAuthentication/shake`，取得 `diocp_sid` + `apicode`。
2. 业务层：带协议会话执行固定参数化 `POST /api/db_query` 查询 `rsb` 用户记录，
   在本机按 `stored[i] = password[i] XOR mask[i]` 编码业务密码后与 `rsb.pwd` 比对。
3. 两层都通过才执行设备有效期查询；设备查询的 `__user` 取业务记录里的 `ry_code`。

业务密码不进任何请求。会话只在子进程内存中，业务用户查询或设备查询遇 401/403
都清空会话重做两层认证，单次运行最多认证两次。官方客户端的 `syslogin_Info`、
登录时间与错误次数更新、`GetIsonLine` 一律不复制，也不调用 `db_exec`。

## 代码改动

| 文件 | 改动 |
| --- | --- |
| `calibration_bridge/bridge.vbs` | 拆出 `BootstrapSession` / `AuthenticateBusinessUser` / `EnsureAuthenticatedSession` / `ResetSession`；新增 `USER_SQL`、密码掩码、定长密码比较、`DbQueryEnvelopeHex` 通用信封；请求新增 `bootstrap_user` / `bootstrap_password`；命令行联调分别提示两套账号 |
| `modQueryAdapter.bas` | 新增接入凭据的读取链、缓存、保存、来源描述与自测覆盖；共享凭据文件一次解析两组键值；本地凭据模块按函数名调用 |
| `modCalibrationBridge.bas` | 请求 XML 带两套账号；接入账号缺失时直接返回 `BOOTSTRAP_CREDENTIAL_UNAVAILABLE`，不启动子进程 |
| `modCalibrationBridgeSelfTest.bas` | 替身脚本校验两套账号确实不同；新增缺接入账号的短路用例 |
| `modDeviceExpiryRefreshSelfTest.bas` | 共享凭据文件用例补上接入账号键值、密码首尾空格保留与账号裁剪断言 |
| `modEmissionReportCore.bas` | 设置界面状态行与连接检查对话框同时显示接入账号来源 |
| `modCalibrationBridgeScript.bas` | 按新脚本重新生成的内嵌副本 |
| `credential.ini.example`、`modQueryCredentialLocal.bas.example`、`README.md` | 两套账号的配置位置与新增错误代码 |

## 复审修复（第二轮）

| 问题 | 位置 | 修复 |
| --- | --- | --- |
| 业务用户查询的 401/403 没有触发重认证 | `bridge.vbs` `AuthenticateBusinessUser` | 该步骤改为返回会话是否被拒；`EnsureAuthenticatedSession` 收到拒绝就清空会话重做两层认证。新增 `MAX_AUTH_ATTEMPTS = 2` 全局计数，单次运行最多认证两次，用满返回 `AUTH_SESSION_EXPIRED` |
| 无效 `ry_code` 被替换为登录标识 | `bridge.vbs` `AuthenticateBusinessUser` | 取消回退：`ry_code` 缺失、为空或非字符串一律 `BUSINESS_USER_RECORD_INVALID`，不把登录标识写进服务端审计字段 |
| 共享文件读取删除密码首尾空格 | `modQueryAdapter.bas` `ReadSharedCredentialFile` | 值按等号后原文读取不再裁剪，只有键名和账号裁剪空白 |

认证次数计数只在 `InitClient` 归零，`ResetSession` 不重置，因此"业务用户查询被拒重认证"
与"设备查询被拒重认证"共用同一个上限，两条路径叠加也不会超过两次握手。

上一轮提出的"高优先级来源密码为空时必须回退"经复审确认不是缺陷：
当前按"账号存在即选中该来源"处理，是否允许回退属于配置策略，保持原样。

## 验证结果

| 检查 | 命令 | 结果 |
| --- | --- | --- |
| 两层登录协议用例（17 项） | `python -m pytest .scratch/login-model-two-layer/test_login_model.py` | 全部通过 |
| 解码与失败分支回归（12 项） | `python -m pytest .scratch/code-review-2026-09-12/test_bridge_review.py` | 全部通过 |
| 内嵌模块与源脚本一致性 | `python tools/build_bridge_script_module.py --check` | 一致，70657 字节 |
| VBA 自测九组 | `.scratch/login-model-two-layer/run-selftests.ps1` | 全部 PASS |

协议用例覆盖：握手只带接入凭据、业务密码不出现在任何请求正文、
`rsb` 查询语句与三个参数、`ry_code` 进设备查询审计字段、业务用户不存在／多条／密码不匹配、
非 8 字节与非 ASCII 密码拒绝、握手被拒、业务用户查询被拒、
设备查询 401 后重做两层认证并只重试一次、业务用户查询 401 后重认证一次即成功、
业务用户查询持续 401 时用满两次认证返回 `AUTH_SESSION_EXPIRED`、
`ry_code` 为空时判记录无效、`_result` 与 `__result` 两种写法均接受、
缺接入账号时零请求。

VBA 自测另覆盖：共享凭据文件里的接入账号与业务账号互不串用、
密码首尾空格原样保留、账号按惯例裁剪、来源描述不回显账号和密码。

## 边界与待确认

1. 接入账号不写进源码，必须由部署方配置；三个来源都读不到即失败，不回退业务账号。
   （2026-09-15 更新：在线联调确认官方客户端内置的接入账号各工位相同，
   已作为最低优先级默认值内置到 `modQueryAdapter`，
   见 `.scratch/bootstrap-default-credential/report.md`。）
2. `rsb.pwd` 按精确匹配比较。若生产库该列为定长并补空格，会表现为 `BUSINESS_AUTH_REJECTED`，
   需取得真实样本后再决定是否放宽。
3. 业务用户查询未附带 `__user` / `__usertag` / `__usermodule`（此时业务用户尚未确定）。
   若服务端要求这组元数据，会表现为 `BUSINESS_USER_QUERY_REJECTED`。
   该错误码现在只覆盖非 401/403 的拒绝，401/403 一律按会话失效处理。
4. 握手响应的结果字段，抓包样本为 `_result`、文档为 `__result`，当前两种都接受。
5. 全部验证均在本机回环替身服务上完成，内网在线联调仍未进行。
