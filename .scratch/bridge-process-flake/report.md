# 桥接子进程偶发 BRIDGE_FAILED 定位与修复

日期：2026-09-14。
起因：`RunCalibrationBridgeProcessSelfTests` 连跑五次失败一次，出错步骤随机，
失败信息是不带任何原因的 `BRIDGE_FAILED`。

## 结论先行

**不是读取重定向临时文件时的共享冲突**，而是**子进程根本没启动起来**：
退出码 `0xC0000142`（`STATUS_DLL_INIT_FAILED`），标准输出和标准错误都是空的，
替身脚本一行都没执行。读取逻辑没有问题，重试读取也读不到任何内容（文件大小为 0）。

原假设不成立的证据：失败时第一次打开临时文件**没有共享冲突**
（`OpenTextFile` 没报错，报的是空文件 `ReadAll` 的 62 号"输入超出文件尾"），
之后每隔 25 毫秒重读 40 次仍是空文件。

## 定位过程

`diagnose.ps1`：把生产 `RunBridgeProcess` 的流程原样复制成带埋点的探针，
记录 Exec 异常、标准输入写入异常、退出码、首次读取的错误号与长度、
重试读取次数与长度、文件系统报告的大小、标准错误内容。两组各 40 次：

| 组 | 替身脚本 | 结果 |
| --- | --- | --- |
| A 最小替身（只读标准输入、写标准输出） | 无 `.calls` 日志 | 40 次失败 1 次 |
| B 自测同款替身（额外追加 `.calls` 日志） | 有 `.calls` 日志 | 40 次失败 1 次 |

两组失败签名一致：

```text
exit=-1073741502 (0xC0000142) firstErr=62/ReadAll:输入超出文件尾
firstLen=0 retries=41 retryLen=0 size=0 stderr=[]
```

A、B 失败率相同，排除了"自测替身脚本自己的 `.calls` 追加写失败"这一可能，
问题在进程启动本身，与替身脚本内容无关。

`0xC0000142` 是 Windows 进程初始化失败的常见状态码，在 Office 自动化里连续
快速创建子进程时会偶发出现。进程没跑起来，因此请求没发出去，也没有任何副作用。

## 修复

`modCalibrationBridge.bas`：

| 改动 | 说明 |
| --- | --- |
| `RunBridgeProcess` 拆成重试壳 + `RunBridgeProcessOnce` | 单次执行逻辑原样保留，外层最多尝试 `BRIDGE_LAUNCH_ATTEMPTS = 3` 次，间隔 150 毫秒 |
| `IsProcessStartupFailure` | 只在"退出码落在 `0xCxxxxxxx` NTSTATUS 失败段（或 Exec 抛错）且标准输出与标准错误都为空"时判定为启动失败并重试；脚本只要输出过任何内容就不重试，避免把已经发出去的查询再发一遍；`BRIDGE_NOT_READY` 和 `BRIDGE_TIMED_OUT` 是确定性结果，同样不重试 |
| 每次重试前检查整轮预算 | 预算用完立即返回，超时判定仍由调用方按 `ROUND_TIMEOUT` 处理 |
| `BridgeFailureMessage` 增加退出码 | 标准错误为空时输出 `BRIDGE_FAILED: exit=0xC0000142`；原来只有一个光秃秃的 `BRIDGE_FAILED`，现场无从判断是脚本报错还是进程没起来 |

重试安全性：判定条件要求两路输出都为空，即脚本没有执行过任何语句，
请求自然也没有发出；桥接本身只做只读查询，重发不会产生副作用。

## 验证结果

`verify-retry.ps1` 同一会话对照实验，各 120 次，替身脚本相同：

| 组 | 结果 |
| --- | --- |
| 重试打开（`BRIDGE_LAUNCH_ATTEMPTS = 3`，即当前实现） | runs=120 failures=0 |
| 重试关闭（同一份代码，仅把常量改成 1） | runs=120 failures=3，全部 `exit=0xC0000142 outLen=0 errLen=0` |

关闭重试时 2.5% 的失败率与最初"五次失败一次"的现象吻合；打开重试后 120 次零失败。

| 其他检查 | 结果 |
| --- | --- |
| `run-bridge-repeat.ps1`（原先偶发失败的自测连跑五次） | 全部 PASS |
| VBA 自测十一项 | 全部 PASS |
| pytest 两层登录与解码回归 29 项 | 全部通过 |
| `python tools/build_bridge_script_module.py --check` | 一致，70657 字节 |
| `git diff --check` | 通过 |

新增常驻自测（`modCalibrationBridgeSelfTest.bas` 第 7 组）覆盖重试触发条件：
无输出的 `0xC0000142` 判为启动失败；有标准输出、有标准错误、整轮超时、
桥接未就绪、脚本正常报错退出五种情况一律不重试。

## 备注

- 生产上这条路径每个设备启动一次子进程，按实测 2.5% 的启动失败率，
  修复前每 40 个设备就可能随机失败一个，且错误信息不带任何原因。
- 本轮没有访问真实内网服务，验证全部基于本地替身脚本。
