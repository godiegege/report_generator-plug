# 计量系统查询桥接（VBScript 版）

本模块依据用户提供的协议验证包第三版实现，只有一个文件 `bridge.vbs`，由 Windows 自带的
脚本宿主 `cscript.exe` 执行，不需要 Python 或任何第三方运行环境。

生产入口只接受设备编号，内部固定执行 `bzyqb.yqbh = :yqbh` 参数化只读查询，
保留 `jddw2='3'` 的有效期来源规则。不提供任意查询语句接口，不调用写操作接口。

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

## 查询账号

在工作簿的**自动化设置**工作表点击“保存查询账号”，在系统凭据对话框中
输入账号和密码。密码使用掩码显示，按原始文本保存到 Windows 凭据管理器，
不进入工作表；前导零和等号等字符不会被 Excel 转换。B9 可预填账号，D9 不再用于输入密码，
准备设置界面时会清理旧版 D9 的残留内容。
旁边的"检查连接"按钮做一次不需要凭据的连通性检查，并显示当前生效的凭据来源与桥接脚本来源。

底层按顺序取凭据，前者读不到才回退后者：

1. **共享凭据文件** `calibration_bridge\credential.ini`（与 `bridge.vbs` 同目录）。
   复制 `credential.ini.example` 为 `credential.ini`，填入账号密码，**另存为 UTF-8**：

   ```ini
   UserName=查询账号
   Password=查询密码
   ```

   适合部署到内网共享盘：只配一处，所有工作站免配置；改密也只改这一处。
   注意这一级只在"已部署"的桥接目录里找（注册表配置路径或工作簿旁目录）；
   桥接走内嵌释放时不会去本机缓存目录找凭据，共享盘上配好的账号不会因此失效。
2. **Windows 凭据管理器** 的 `EmissionReport_DeviceQuery` 通用凭据。
   用上面"自动化设置"里的按钮保存，或执行 `modQueryAdapter.ConfigureCredentialStore`
   按提示输入。适合不想让密码落地成文件的单机。

`?modQueryAdapter.GetCredentialSourceDescription()` 可确认当前实际用的是哪一个来源
（只回显来源，不回显账号和密码）。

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

单设备联调可在命令行交互输入账号密码，密码不出现在命令行参数中
（控制台会回显输入，请注意周围环境）：

```powershell
cscript //NoLogo calibration_bridge\bridge.vbs /interactive /host:192.168.133.24 /device:BZ20110090
```

正式校对时，VBA 每轮从 Windows 凭据管理器读取一次凭据（运行时缓存，轮次结束清除），
自动启动 `cscript` 桥接进程，通过标准输入传入设备编号、账号、密码（均为 UTF-16LE Base64）、
服务地址和剩余预算；命令行上只有脚本宿主与脚本路径。桥接进程完成登录并查询，
返回仅含设备编号、状态、有效期和错误代码的结构化结果。
会话 Cookie 和 apicode 只保留在子进程内存中，进程退出即释放。

同轮设备查询去重由现有 VBA 模块负责。每个独立设备查询建立新会话，不跨轮缓存计量结果；
遇到查询的 401 或 403 响应时最多重新认证一次。其他服务错误明确失败，不推测会话过期规则。
连接最多三秒、单次响应最多五秒，父进程同时执行整轮三十秒截止控制，
并以 `cscript //T` 作为子进程残留的兜底超时。

日期仅接受明确的日期字符串：`yyyy-mm-dd` 或本系统实际使用的 `yyyymmdd`，
可带 `T` 或空格分隔的时间部分。未知数字日期编码、缺少数据包、解码失败、
设备编号不匹配或返回多条记录均不会触发成功写回。
不同类型的原生日期字段需取得真实样本后再扩展。

## 错误代码

| 错误代码 | 含义 |
| --- | --- |
| CREDENTIAL_UNAVAILABLE | 共享凭据文件和 Windows 凭据管理器都读不到账号（由 VBA 判定，不启动子进程） |
| CONFIG_INVALID | 请求 XML、服务地址或端口无效 |
| NETWORK_TIMEOUT / NETWORK_ERROR | 当前进程的网络请求超时或失败 |
| AUTH_REJECTED / AUTH_HTTP_REJECTED | 登录被拒绝 |
| AUTH_SESSION_MISSING / AUTH_TOKEN_INVALID | 登录响应缺少有效会话 |
| QUERY_HTTP_REJECTED / QUERY_SERVER_REJECTED | 查询被服务端拒绝 |
| ZLIB_INVALID_OR_TOO_LARGE / RESPONSE_PARSE_FAILED | 压缩流、二进制或日期格式无法解析 |
| EXPIRY_DATE_INVALID / EXPIRY_DATE_TYPE_UNSUPPORTED | 有效期字段不是可识别的日期字符串 |
| DEVICE_NUMBER_MISMATCH | 返回设备编号与请求不一致 |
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
