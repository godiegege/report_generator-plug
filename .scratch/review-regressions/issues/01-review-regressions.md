# TICKET-017：修复代码审查确认的四项缺陷

Type: task
Status: resolved
Label: ready-for-agent
Branch: fix/TICKET-017-review-regressions
Spec: ../spec.md

## 范围

仅修改照片替换、Excel 外链回退与确认、校对缓存、报告包日志归属/保存及其回归测试。沿用已接受 ADR-0001 的单一报告包执行边界。

## 验收条件

- [x] 单右图不会删除旧照片后失败，替换失败保护旧对象。
- [x] 同名不同目录 Excel 外链不被回退替换或误确认为新来源。
- [x] 显隐及相关版式变化使校对缓存失效。
- [x] 副本执行日志随产物和终态持久化，失败保留恢复文件。
- [x] 现有 VBA 自测、新增回归、静态检查及改动/秘密检查通过。

## Comments

2026-09-06：用户在代码审查之后明确要求修复四项发现，接受上述既有行为修复范围。上轮现有自测 PASS，但最小样例复现单右图错误 5 且 Shapes.Count=0、同名异目录链接误改、显隐变化后仍复用校对。

## Answer

已完成四项局部修复。照片模式在路径补齐前固定，图片提交前保留旧对象并提供回滚；Excel 外链解析复用完整引用标记，替换、发现、残余检查和终态确认遵循相同来源规则；校对缓存新增可见范围、尺寸、格式和遮挡对象签名；自定义出具在打开副本后切换日志归属，产物和终态立即保存，失败先记录再关闭，无法保存时保留打开的工作簿。

## Test Gate / Review

2026-09-06 执行 `./tests/run-review-regressions.ps1`：

```text
Existing self-tests: PASS
ReviewPhotoRegression: PASS
ReviewLinkRegression: PASS
ReviewCacheRegression: PASS
ReviewPackagePersistenceRegression: PASS
ReviewCustomPackageRegression: PASS
```

完成 git diff 复审、git diff --check、VBA 模块名称/过程重名/行长度检查、测试注入泄漏检查及新增内容凭据模式检查。测试过程中未修改业务工作簿，所有夹具均在唯一临时目录内清理。

实际协调流程测试使用 UI 和归档受控适配器；尝试真实无宏归档转换时当前 Excel 自动化实例出现 0x800A9C68，未取得实际模板归档及 PDF 渲染通过证据。详见 `tests/README.md`，此限制保留在 PR 风险说明中。

实现已完成；合并等待用户指示。
