# 安全策略（SECURITY）

## 工具做什么（以及不做什么）

- 本工具**完全在本机处理文件**：不联网、不上传任何文档、不做遥测。
- 唯一的网络相关行为来自操作系统对程序的分析（如 Windows SmartScreen / 杀毒软件），与工具自身无关。
- 本工具**只读打开原文件**，只向用户指定的「输出文件夹」写入 `原名_partN.原扩展名`。
- 唯一的本地配置文件：`%APPDATA%\PdfSplitTool\config.json`（保存上次使用的上限数值与 Excel 外链勾选状态）。删除该文件即可恢复默认。
- Excel 外链（默认开启）会在分卷里写入指向**原文件绝对路径**的外部链接（本机路径，不含其他数据）。
- 命令行 `--report` 会把日志与自检结果写到用户指定的 JSON 路径。

## 报告漏洞

如果发现安全问题（例如：处理恶意构造的文档时出现非预期行为、路径穿越、任意文件写入等）：

1. **请勿**在公开 Issue 里披露细节；
2. 使用本仓库 **Security → Advisories → Report a vulnerability**（GitHub 私密漏洞报告，仅维护者可见）；
3. 说明：受影响的版本、复现方式、用到的（可脱敏的）文档结构、期望行为与实际行为。

维护者会在确认后尽快回复并发布修复；修复后会在此处与 CHANGELOG 中致谢。

## 支持范围

- 仅支持最新发布版本（Windows 10 / 11 64 位）。
- 第三方依赖（pikepdf、python-docx、python-pptx、openpyxl、lxml、tkinterdnd2）的安全问题，也欢迎告知，我们会评估并升级依赖。

内容由AI生成

---
AIGC:
  Label: "1"
  ContentProducer: 001191340100MA8QP9WJ5400000
  ProduceID: e9cf408e-5386-4c77-8c44-d92d22bc1c6b:40d47d74-0400-4d44-b412-1f19df32f065
  ReservedCode1: ""
  ContentPropagator: 001191340100MA8QP9WJ5400000
  PropagateID: e9cf408e-5386-4c77-8c44-d92d22bc1c6b:40d47d74-0400-4d44-b412-1f19df32f065
  ReservedCode2: ""
---
