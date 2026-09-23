# 04：结果识别支持 Excel/Word/PDF/图片，按国六口径提取结果与试验日期

Type: feature

Status: ready-for-human

## 需求

“图片结果识别”页改为“结果识别”：识别 Excel、PDF、Word、图片四类文件，按上传文件的类型
自动处理；按 GB 18352.6-2016 提取 RDE、蒸发、加油的试验结果与试验日期。样例目录中 RDE
均为 PDF（HORIBA OBS-ONE），蒸发、加油为 Excel（SHED SI-Report）或 PDF（VT-SHED）。

## 实现

- `modArkImageResults`：面板改名与就地升级（XFD2 布局版本）、按类型分派、国六提示词、
  试验日期识别项（`IsTestDateMetric`/`IsTestDateText`）、文字来源核对页。模块名不变，
  已部署按钮的宏地址不变；旧宏名 `SelectResultImage`/`ExtractResultImage` 保留转调。
- `modArkFileText`（新）：文件类别判定、Excel 文字、PDF/DOCX 经内嵌 PowerShell 脚本、
  旧 .doc 经 wscript 子进程调 Word。
- `result_extract/result_text.ps1` + `tools/build_result_text_script_module.py` →
  `modArkResultTextScript.bas`（生成文件，勿手改）。
- `modArkImageMapping`：日期行按日期校验并写成真实日期。
- `modArkJson.Quote`：改为整体替换，长文本/大图片 base64 不再平方级耗时。
- `modEmissionReportMenu`：工作表排序占位名改为“结果识别”。

## 验证

2026-09-23，隔离 Excel：

- `tests/verify_result_recognition.ps1 -SampleDir C:\Users\lyb\Desktop\结果`：单元测试 PASS
  （含 docx、doc、PDF 提取与旧面板升级）、日期写入探针 PASS；6 个样例文件全部提取成功
  （SHED xlsx 1.4/4.6 万字，48 h 的 dataLog 按 400 行截断并记说明；VT-SHED PDF 约 2 千字；
  RDE PDF 16 页约 2.5 万字，含窗口法 NTE Result 表）。
- `tests/verify_image_mapping_prompt.ps1`、`tests/verify_link_source_display.ps1`：PASS
  （两脚本为无 BOM 的 UTF-8，Windows PowerShell 5.1 在 GBK 代码页下会读乱中文，
  以带 BOM 的临时副本运行）。
- 未配置 ARK_API_KEY：在线模型识别（提示词效果、JSON 返回）未验证。

## Comments

- 2026-09-23：Word 自动化读取 PDF 实测不可用——只读打开时转换挂起或失败；非只读打开会弹出
  “Word 将把 PDF 转换为可编辑文档”提示并阻塞（DisplayAlerts=0 无效），被终止的实例还在
  结果目录留下 `~$` 锁文件并登记“上次打开时出现严重错误”。改为本机 .NET 解析。
