# 缓存复用与运行器退出码修复

对应上一轮复审提出的两项优先级二问题。两项均已复现确认，本轮完成修复与验证。

## 问题一：会话缓存未校验文件存在性

`modCalibrationBridge.bas` 的 `MaterializeEmbeddedBridgeScript` 在 `forceWrite = False`
时直接返回会话缓存 `mEmbeddedScriptPath`。仅使用内嵌副本的机器上，
缓存目录被清理后仍返回旧路径，`IsCalibrationBridgeReady` 也据此返回就绪，
后续每次查询都会失败。

修复：

- 新增 `IsEmbeddedScriptFileUsable`，校验文件存在且字节数等于
  `BRIDGE_SCRIPT_BYTES`，自带错误处理，磁盘异常按不可用处理。
- 会话缓存复用前先校验，失效时清空 `mEmbeddedScriptPath` 并重新释放。
- 磁盘副本复用分支改用同一个校验函数，去掉重复判断。
- `GetCalibrationBridgeSourceDescription(materializeIfNeeded:=False)`
  把缓存失效视同"尚未释放"，保持状态行刷新不写盘的既有契约。
- `modCalibrationBridgeSelfTest.bas` 增加第 6 步回归：强制释放后删除缓存文件，
  再走正常缓存分支，断言返回路径非空、文件存在、字节数一致。
  为此在 `modCalibrationBridge.bas` 增加仅供自测的公开包装
  `MaterializeEmbeddedBridgeScriptCachedForSelfTest`。

## 问题二：运行器只收集结果不判断失败

`.scratch/credential-review-fixes/run-checks.ps1` 把自测返回值写入 `results.json`
就结束，任一自测返回 `FAIL: ...` 时退出码仍为零。

修复：

- 新增 `.scratch/credential-review-fixes/assert-results.ps1`，提供
  `Assert-ReviewResults`：逐项比对返回值是否为 `PASS`，同时检查期望的自测
  是否都有结果，任一失败或缺失即打印明细并以退出码 1 结束。
- `run-checks.ps1` 与 `run-baseline.ps1` 均在顶部点源该文件，
  在清理和 `results.json` 写入完成之后调用断言，保证结果照常落盘、失败反映到退出码。

## 验证

- 隔离缓存探针（`run-cache-probes.ps1`，结果见 `cache-results.json`）：
  - 缓存文件被删除：`returnedPath=True; fileExists=True; sizeOk=True`
    （修复前为 `fileExists=False`）。
  - 缓存文件被截断：同样重新释放，字节数正确。
  - 等长内容替换：仍按字节数判定为可用而复用，与上一轮结论一致，未列入本次范围。
- 五项离线自测连续多轮全部通过，运行器退出码 0，结果见
  `.scratch/credential-review-fixes/results.json`。
- 注入失败运行器（`run-injected-failure.ps1`）：断言捕获失败项，退出码 1，
  结果见 `injected-failure-results.json`。
- 基线运行器（HEAD 版本模块）仍通过，退出码 0。
- 全程使用独立隐藏实例和临时工作簿，未导入真实凭据模块，未保存测试工作簿。
  未测试交互凭据窗口、旧版办公软件及真实计量服务。

## 附带观察（未修复，供后续评估）

- `RunCalibrationBridgeProcessSelfTests` 在冷启动的首轮偶发失败（8 轮中 2 轮），
  报 `BRIDGE_FAILED` 且 stderr 为空、耗时约 3.2 秒（正常约 1.1 秒），
  形态符合 `BRIDGE_LAUNCH_FAILED`：刚写出的临时替身脚本被安全软件占用，
  `WScript.Shell.Exec` 启动失败。属自测替身脚本的启动竞态，不涉及生产解析逻辑。
  若要定位，建议把 `RunBridgeProcess` 的退出码带进失败文案，区分启动失败与解析失败。
  值得注意的是，这一偶发失败正是靠问题二的断言才暴露出来，修复前会被静默吞掉。
- 磁盘缓存仍只校验字节数，等长内容替换会被复用。若要防篡改需改为校验 SHA-1，
  代价是每次查询都要读全文件。
