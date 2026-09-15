# 计量系统查询桥接（VBScript 版）

本模块依据用户提供的协议验证包第三版实现，只有一个文件 `bridge.vbs`，由 Windows 自带的
脚本宿主 `cscript.exe` 执行，不需要 Python 或任何第三方运行环境。

生产入口只接受设备编号，内部固定执行
`upper(bzyqb.ccbh) like upper(:deviceNo) escape '!'` 参数化只读查询，
即按计量系统的**出厂编号**做不区分大小写的字面包含匹配。
例如 `VMJ9GFUB` 可以命中 `S210198728100001/VMJ9GFUB`；
参数两端自动添加 `%`，输入自身的 `!`、`%`、`_` 转义为普通字符。
保留 `jddw2='3'` 的有效期来源规则。
记录单“编号”列填的就是出厂编号（如 `0045502987`），计量系统的管理编号（`yqbh`，如 `BZ26090009`）
不在记录单里，因此不参与匹配。设备编号全程按文本处理，只做首尾去空格，不转数字，前导零原样保留。
匹配结果：0 条为 `DEVICE_NOT_FOUND`，1 条取该记录，多条为 `DEVICE_MULTIPLE_MATCHES` 不自动选择。不提供任意查询语句接口，不调用写操作接口。
即使多条中有一条完整等于输入，也不自动挑选。唯一命中后仍执行检测当日有效性门槛。
成功结果新增 `matched_factory_number`（XML 中为 UTF-16 Base64，命令行显示原文），
校对更新记录显示计量系统的完整出厂编号，便于核对组合编号实际命中了哪台设备。

## 安装

只需在 VBA 编辑器里导入模块，**不必把 `calibration_bridge` 目录复制到工作簿旁边**：
`bridge.vbs` 已经以 Base64 内嵌在 `modCalibrationBridgeScript.bas` 里，
首次查询时自动释放到本机缓存目录再交给 `cscript` 执行。
业务工作簿需导入当前版本的 `modCalibrationBridgeScript.bas`、`modCalibrationBridge.bas`、
`modQueryAdapter.bas`、`modDeviceExpiryRefresh.bas` 和已接入更新逻辑的核心模块。

脚本路径按三级解析，前者不存在才用后者：

1. `ConfigureCalibrationBridge` 写入当前用户注册表的显式路径（IT 统一部署用）；
2. 工作簿旁的 `calibration_bridge\bridge.vbs`；
3. 内嵌副本，释放到
   `%LOCALAPPDATA%\EmissionReport\bridge\<脚本SHA-1前16位>\bridge.vbs`。

释放目录名带脚本哈希：升级模块后会落到新目录，不会复用旧副本；同一 Excel 会话只释放一次，
写出的字节数与源脚本不一致即判定释放失败，不会执行半截脚本。

服务默认地址 192.168.133.24，端口 8081。脚本装在独立目录或服务地址不同时，
在宏编辑器立即窗口执行以下调用，路径换成实际值：

```vb
modCalibrationBridge.ConfigureCalibrationBridge _
    "D:\报告插件\calibration_bridge\bridge.vbs", "192.168.133.24", 8081
```

路径和地址保存在当前用户注册表中，不随工作簿传播。
`?modCalibrationBridge.GetCalibrationBridgeSourceDescription()` 可确认当前用的是哪一级。

### 改动 bridge.vbs 后必须重新生成内嵌模块

```powershell
python tools/build_bridge_script_module.py          # 重新生成
python tools/build_bridge_script_module.py --check  # 只校验是否一致
```

不重新生成，内嵌副本会停留在旧版本。提交前建议跑一次 `--check`。

## 登录模型

计量系统不是"业务账号密码直接 POST 到登录接口"的普通网页登录，认证分两层，
两层各用一套账号，不能互相替代：

1. **接入层（Bootstrap 握手）**：用接入账号做
   `POST /api/dssAuthentication/shake`，请求体只有
   `authentication = Base64(UTF-8(接入账号:接入密码))`，
   成功后取得协议会话 `diocp_sid` + `apicode`。
   接入账号由官方客户端内置、各工位相同，与操作员的业务账号无关；
   本模块已把同一组凭据内置为默认值（见下文"查询账号"）。
2. **业务层（业务用户本地校验）**：带上协议会话执行固定参数化的
   `POST /api/db_query`，按登录标识查询 `rsb` 用户记录，
   再在本机把业务密码按位异或后与返回的 `rsb.pwd` 比对。

业务密码只参与本机比对：既不进握手请求，也不进任何查询请求。
两层都通过后才用同一个会话执行设备有效期查询，设备查询的审计字段
`__user` 取业务用户记录里的 `ry_code`。

会话保存在桥接子进程内存中，不落盘、不进日志。业务用户查询和设备查询
任何一步收到 401 或 403，都清空会话重做两层认证；单次运行内两层认证最多做两次
（首次加重认证一次），用满即返回 `AUTH_SESSION_EXPIRED`，不会无限重试。
其他服务端错误明确失败，不推测会话规则。

业务密码本地编码当前只对 8 字节 ASCII 密码取得过实样验证，规则为
`stored[i] = password[i] XOR mask[i]`。其他长度或含非 ASCII 字符的密码一律返回
`AUTH_ALGORITHM_UNCONFIRMED`，不做猜测；确认完整算法后只需改
`bridge.vbs` 里的 `EncodeBusinessPassword`。
`rsb.pwd` 按精确匹配比较：若生产库把该列存成定长并补空格，会表现为
`BUSINESS_AUTH_REJECTED`，需要取得真实样本后再决定是否放宽。
设备查询的 `__user` 只取业务用户记录里的 `ry_code`：该字段缺失或为空时按
`BUSINESS_USER_RECORD_INVALID` 结束，不用登录标识顶替，避免写进不一致的审计身份。

登录成功后官方客户端还会写 `syslogin_Info`、更新最近登录时间与错误次数、
调用 `GetIsonLine`。本模块定位只读，这些写操作一律不复制，也不调用 `db_exec`。

## 查询账号

账号分两套，分别读取、分别生效，缺任何一套都不会启动查询。
接入账号已在 `modQueryAdapter` 内置默认值（官方客户端的握手凭据，来源显示为"内置默认"），
**现场通常只需配置业务账号**；下列任一来源配置了接入账号时覆盖内置默认值：

| 用途 | 工作表输入区 | 凭据管理器目标名 | 共享文件键名 |
| --- | --- | --- | --- |
| 接入账号（握手） | 无（不从工作表读） | `QYMIS_BOOTSTRAP` | `BootstrapUserName` / `BootstrapPassword` |
| 业务账号（查询 rsb） | 第 9 行 `B9` / `D9` | `EmissionReport_DeviceQuery` | `UserName` / `Password` |

最简单的配置方式：在工作簿的**自动化设置**工作表第 9 行直接填业务账号和密码，
接入账号不用管，直接用内置默认。工作表上只有这一套账号，
第 10 行整行是凭据与桥接状态行；上一版填在第 10 行的接入账号不再读取，
下次打开设置界面时会连同残留的明文一起清掉。
多个工位共用同一套账号时只需填一次，工作簿发下去就是配好的。
**代价是密码以明文留在这个工作簿里，工作簿本身不得外发。**
出具时会先在内存中清掉这两格，生成工作副本后立即写回本工作簿；
取消和出错路径也会补写回。因此中间的临时副本、
工作版 `.xlsm`、无链接归档版 `.xlsx` 及其派生 PDF 都不带账号密码；
清理同时覆盖上一版留在第 10 行的接入账号密码（这两格不写回），
清理之后还有一道产物检查，任一格有残留就直接让出具失败。
清理只发生在内存和副本里，本工作簿第 9 行配好的账号内容不受影响。
若出具前本工作簿已保存且两格格式未变，清理与写回会保持“已保存”状态；
原有未保存修改仍保持“已修改”。若粘贴改掉了两格的文本格式，
写回字符串时会重新设为文本格式，并保留“已修改”状态供保存；
已在粘贴当下被 Excel 转换成数值、公式或日期的内容需人工重新输入。
不接受明文的场合把密码格留空即可，自动回退下面的其他来源。

同一行的"账号存入凭据管理器"按钮走另一条路：在系统凭据对话框中输入账号和密码，
密码使用掩码显示，按原始文本写入 Windows 凭据管理器，并清空表内密码格，
前导零和等号等字符不会被 Excel 转换。接入账号没有按钮，通常也不需要配置（有内置默认）；
确需覆盖时在宏编辑器立即窗口执行 `modQueryAdapter.ConfigureBootstrapCredentialStore`。
旁边的"检查连接"按钮做一次不需要凭据的连通性检查，并显示当前生效的两套凭据来源
与桥接脚本来源；工作表状态行只显示来源短名，完整路径在弹窗里。

两套账号按同样的顺序取，前者读不到才回退后者，区别只在第 1 级：

1. **自动化设置工作表**第 9 行，**只有业务账号**：账号填 `B9`、密码填 `D9`，
   两格都按文本格式保存。接入账号不从工作表读取，直接从第 2 级开始。
   **账号和密码必须同时填写才算配置**：只填账号会自动回退下一来源，
   这样"账号存入凭据管理器"清空密码格之后，残留的账号不会一直挡住凭据管理器。
2. **共享凭据文件** `calibration_bridge\credential.ini`（与 `bridge.vbs` 同目录）。
   复制 `credential.ini.example` 为 `credential.ini`，填入账号密码，**另存为 UTF-8**：

   ```ini
   BootstrapUserName=接入账号
   BootstrapPassword=接入密码
   UserName=查询账号
   Password=查询密码
   ```

   `Key = value` 写法的等号两侧空格视作分隔格式，已部署文件无需逐项删空格；
   `Password= value` 则保留等号后的前导空格，尾部空格也原样保留，以支持密码本身含空格。
   账号按惯例去掉首尾空格。适合部署到内网共享盘：只配一处，所有工作站免配置；改密也只改这一处。
   注意这一级只在"已部署"的桥接目录里找（注册表配置路径或工作簿旁目录）；
   桥接走内嵌释放时不会去本机缓存目录找凭据，共享盘上配好的账号不会因此失效。
3. **本地凭据模块** `modQueryCredentialLocal`：按 `modQueryCredentialLocal.bas.example`
   填好两套账号后导入工作簿。该模块明文保存密码，已加入 `.gitignore`。
4. **Windows 凭据管理器** 的 `EmissionReport_DeviceQuery`（业务账号）
   和 `QYMIS_BOOTSTRAP`（接入账号）两个通用凭据。
   业务账号用上面"账号存入凭据管理器"按钮保存，或执行
   `modQueryAdapter.ConfigureCredentialStore`；接入账号执行
   `modQueryAdapter.ConfigureBootstrapCredentialStore`。适合不想让密码落地成文件的单机。
5. **内置默认**（仅接入账号）：`modQueryAdapter` 内置的官方客户端握手凭据，
   上面几级都没有配置接入账号时自动使用；业务账号没有内置默认。

`?modQueryAdapter.GetCredentialSourceDescription()` 和
`?modQueryAdapter.GetBootstrapCredentialSourceDescription()`
可分别确认两套账号当前实际用的是哪一个来源（只回显来源，不回显账号和密码）。

**`credential.ini` 是明文文件，必须只留在内网部署目录**：已写进 `.gitignore` 不入库，
也不要随工作簿分发或随报告归档。密码不写进源码，也不进任何日志。

依赖的系统组件均为 Windows 自带：`cscript.exe`、`WinHttp.WinHttpRequest.5.1`、
`MSXML2.DOMDocument.6.0`、`ADODB.Stream`。Windows 11 较新版本中 VBScript 属于
"按需功能"，若 `cscript` 报找不到脚本引擎，需在"可选功能"中启用 VBScript。

## 运行与验证

连接检查不需要凭据；收到预期 DIOCP 服务的响应即视为可达，根路径返回 404 也有效。
可在宏编辑器立即窗口执行 `?modCalibrationBridge.ProbeCalibrationService()`，
或在命令行执行：

```powershell
cscript //NoLogo calibration_bridge\bridge.vbs /probe /host:192.168.133.24 /port:8081
```

单设备联调可在命令行交互输入两套账号密码，密码不出现在命令行参数中
（控制台会回显输入，请注意周围环境）：

```powershell
cscript //NoLogo calibration_bridge\bridge.vbs /interactive /host:192.168.133.24 /device:BZ20110090
```

依次提示 `Bootstrap user` / `Bootstrap password` / `Business user` / `Business password`；
账号可分别用 `/bootstrapuser:` 和 `/username:` 预先给出，密码只能在提示处输入。

正式校对时，VBA 每轮从 Windows 凭据管理器读取一次凭据（运行时缓存，轮次结束清除），
自动启动 `cscript` 桥接进程，通过标准输入传入设备编号、两套账号和密码（均为 UTF-16LE Base64）、
服务地址和剩余预算；命令行上只有脚本宿主与脚本路径。桥接进程完成两层认证并查询，
返回结构化结果：设备编号（出厂编号）、状态、有效期和错误代码，查询成功时另带该记录的
管理编号 `yqbh`、仪器名称 `yqmc`、检定日期 `jdrq` 和内部 `sid`。
会话 Cookie 和 apicode 只保留在子进程内存中，进程退出即释放。

同轮设备查询去重由现有 VBA 模块负责。每个独立设备查询新建子进程并重新完成两层认证，
不跨轮缓存计量结果；遇到查询的 401 或 403 响应时最多重新认证一次。其他服务错误明确失败，不推测会话过期规则。
连接最多三秒、单次响应最多五秒，父进程同时执行整轮三十秒截止控制，
并以 `cscript //T` 作为子进程残留的兜底超时。

日期仅接受明确的日期字符串：`yyyy-mm-dd` 或本系统实际使用的 `yyyymmdd`，
可带 `T` 或空格分隔的时间部分。未知数字日期编码、缺少数据包、解码失败、
设备编号不匹配或返回多条记录均不会触发成功写回。
不同类型的原生日期字段需取得真实样本后再扩展。

## 写回规则

报告里的日期陈旧和设备在检测当日确实已过期是两回事，VBA 侧（`modDeviceExpiryRefresh`）按下面的门槛处理：

```
按出厂编号查询计量系统
    ↓ 取得最近校准日期 jdrq + 最新有效期 yxrq
校准日期 <= 检测结束日期 <= 有效期  → 允许更新报告中的有效期（处理：自动更新）
校准日期 >  检测结束日期            → 不替换，EXPIRED_AT_TEST_DATE（事后校准不能追溯覆盖）
有效期   <  检测结束日期            → 不替换，EXPIRED_AT_TEST_DATE（检测时确实已过期）
计量系统未返回校准日期              → 不替换，CALIBRATION_DATE_UNAVAILABLE（无法确认）
```

不替换的三种情况都保留原值并阻断，“当前内容”列只显示原日期（公式、受保护单元格等未写回的情况同样如此）。
排放类与能耗类报告共用同一记录单区段时，一份报告写回的新有效期不会让另一份报告跳过判定：
本轮已写回的单元格连同原日期和查询依据留在轮次状态里，其他报告仍按各自试验结束日重新判定，
记录会写明“本轮已由报告 X 更新（原日期 → 新日期）”。
工作表读取同样只去首尾空白，数字单元格用全零格式显示的前导零按显示文本读取。
唯一的例外是 RDE 记录单区段的车载排放设备（PEMS）：这套设备在计量系统里登记为一条记录，
出厂编号是主机编号，记录单按部件填 `VMJ9GFUB-GS`、`VMJ9GFUB-PN`、`VMJ9GFUB-FA`
（颗粒物系统一格还以斜杠或换行附带各部件编号）。VBA 侧取第一段 `-` 前的主机前缀 `VMJ9GFUB`
作为查询编号送给桥接，同一区段内相同前缀的各行共用一次查询、写回同一有效期；
部件代码须为 2 到 3 个英文字母，`12100051-2`、`51527065/0221` 不归组。
桥接脚本本身不做任何截取，按收到的编号对 `ccbh` 做字面包含匹配；更新记录里会同时写明
“设备：VMJ9GFUB-PN; 查询编号：VMJ9GFUB（RDE 车载排放设备，按出厂编号前缀归为同一套）”。更新记录不做无痕覆盖，逐项写明：设备（出厂编号）、管理编号、
仪器名称、数据来源、原有效期、计量系统有效期、最近（或下一次）校准日期、检测结束日期、处理、状态和查询时间，例如：

```
设备：0045502987; 管理编号：BZ26090009; 仪器名称：电子天平; 数据来源：真实适配器; 原有效期：2025-08-26;
计量系统有效期：2026-08-26; 最近校准日期：2025-08-27; 检测结束日期：2026-08-20; 处理：自动更新。新日期有效。
查询时间：2026-09-15 15:10:52。
```

## 错误代码

| 错误代码 | 含义 |
| --- | --- |
| CREDENTIAL_UNAVAILABLE | 四个来源都读不到业务账号（由 VBA 判定，不启动子进程） |
| BOOTSTRAP_CREDENTIAL_UNAVAILABLE | 共享凭据文件、本地凭据模块和凭据管理器都读不到接入账号且内置默认不可用（由 VBA 判定，不启动子进程；正常部署下不会出现） |
| CONFIG_INVALID | 请求 XML、服务地址或端口无效 |
| NETWORK_TIMEOUT / NETWORK_ERROR | 当前进程的网络请求超时或失败 |
| AUTH_REJECTED / AUTH_HTTP_REJECTED | 接入层握手被拒绝 |
| AUTH_SESSION_MISSING / AUTH_TOKEN_INVALID | 握手响应缺少有效会话 |
| AUTH_RESPONSE_INVALID | 握手响应不是可解析的结果结构 |
| BUSINESS_USER_QUERY_REJECTED | 业务用户查询被服务端拒绝 |
| BUSINESS_USER_NOT_FOUND / BUSINESS_USER_AMBIGUOUS | 业务用户不存在或返回多条记录 |
| BUSINESS_USER_RECORD_INVALID | 业务用户记录缺少可用的 `pwd` 或 `ry_code` 字段 |
| BUSINESS_AUTH_REJECTED | 业务密码与 `rsb.pwd` 不匹配 |
| AUTH_ALGORITHM_UNCONFIRMED | 业务密码不是已验证过的 8 字节 ASCII 形式 |
| AUTH_SESSION_EXPIRED | 用满两次认证后仍被会话层拒绝 |
| QUERY_HTTP_REJECTED / QUERY_SERVER_REJECTED | 查询被服务端拒绝 |
| ZLIB_INVALID_OR_TOO_LARGE / RESPONSE_PARSE_FAILED | 压缩流、二进制或日期格式无法解析 |
| EXPIRY_DATE_INVALID / EXPIRY_DATE_TYPE_UNSUPPORTED | 有效期字段不是可识别的日期字符串 |
| DEVICE_NUMBER_MISMATCH | 返回记录的出厂编号 `ccbh` 不包含请求编号（忽略大小写） |
| ROUND_TIMEOUT | 整轮时间预算耗尽 |
| BRIDGE_FAILED | 子进程异常退出或输出格式不符（VBA 侧附带 stderr 首行） |

错误代码由查询结果的 `ErrorCode` 字段原样返回，供程序判定；`ErrorMessage` 是给操作员看的展示文案，可以在错误代码之外追加操作提示，两者不得互相替代——判定一律只认 `ErrorCode`。

错误输出不包含服务端原始正文、密码或会话值。

## 测试证据与边界

离线解码回归使用桌面上协议验证包内的真实响应文件，只输出记录数与字段数：

```powershell
cscript //NoLogo calibration_bridge\bridge.vbs /decode:qymis_search_response_19053.zlib.bin
cscript //NoLogo calibration_bridge\bridge.vbs /decode:qymis_search_response.msgpack /encoding:identity
```

两条命令均应输出 `rows=83 fields=60 yqbh_present=83`；纯 VBScript 解压并解析该 19 KB 响应
约需 0.1 秒。原始业务数据没有复制进仓库。

开发期间另用本机回环 HTTP 替身服务验证了以下场景：zlib 与未压缩响应、`yyyymmdd`
与带时间的日期、401 后重新认证一次、GBK 字段回退解码、非 ASCII 及 XML 特殊字符设备编号、
未找到、多条匹配、空日期、非法日期、原生日期类型拒绝、编号不匹配、服务端拒绝、
缺少数据包、损坏数据包、损坏压缩流、HTTP 500、认证失败、缺少会话、缺少凭据、
预算为零、非法地址与端口、端口不可达、连接检查、非法或含 DTD 的请求 XML，
以及失败响应中的服务端内容不会出现在输出里。

VBA 侧执行 `modCalibrationBridgeSelfTest.RunCalibrationBridgeProcessSelfTests` 可验证
真实子进程调用、Base64 编号往返、失败状态保留、缺凭据短路和预算耗尽；
该测试使用临时替身脚本和自测凭据覆盖，不读取真实凭据，不访问网络。

`modCalibrationBridgeSelfTest.RunEmbeddedBridgeScriptSelfTests` 验证内嵌副本：
Base64 解码字节数与声明一致、强制跳过部署副本和缓存重新释放、缓存路径正确、释放后文件完整、释放出的脚本能被 `cscript` 真正执行
（空标准输入走本地 `CONFIG_INVALID` 分支，不联网）、已配置路径优先于内嵌副本，
以及共享凭据文件不会被指到内嵌释放目录。

内网在线的参数化单设备查询仍需在可达环境完成；代码接入与离线验证不等同于生产联调通过。

解码器改编自用户提供的 `qymis_protocol_reference.py`；zlib 解压按 zlib 附带的 `puff.c`
移植；增加元数据边界、字段类型、完整消费、Adler-32 校验和响应大小检查，
避免将错误解码的数据当作有效日期。
