# 缓存复用与运行器退出码修复

Status: ready-for-human

## 范围与验收

- 内嵌脚本会话缓存复用前校验文件存在且字节数一致，失效时重新释放。
- 状态行刷新（不允许释放）仍然不写盘。
- 自测覆盖缓存被删除后的重新释放。
- 离线检查运行器在任一自测未返回 PASS 时以非零状态退出，基线运行器同步处理。

## 修改

- `modCalibrationBridge.bas`：新增 `IsEmbeddedScriptFileUsable`；
  会话缓存与磁盘副本复用均先校验，失效清空会话缓存并重新释放；
  `GetCalibrationBridgeSourceDescription(False)` 把失效缓存视同尚未释放；
  新增仅供自测的 `MaterializeEmbeddedBridgeScriptCachedForSelfTest`。
- `modCalibrationBridgeSelfTest.bas`：`RunEmbeddedBridgeScriptSelfTests`
  增加缓存失效回归（错误码 3538、3539、3542、3543）。
- `.scratch/credential-review-fixes/assert-results.ps1`（新增）、
  `run-checks.ps1`、`run-baseline.ps1`：结果断言与非零退出码。

## 验证

见 `.scratch/cache-and-runner-fixes/report.md`，探针与运行器结果同目录。
