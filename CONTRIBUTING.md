# 参与贡献（CONTRIBUTING）

感谢愿意改进这个工具！它是纯 Python + tkinter 的 Windows 桌面小工具，代码量不大，欢迎提 Issue 或 PR。

## 提交 Issue

- 先搜索是否已有相同 Issue，并阅读 README 的「已知限制」。
- 用仓库的 Issue 模板（缺陷报告 / 功能建议）填写：文件类型、软件版本、Windows 版本、复现步骤、日志或 `--report` JSON 的关键内容。
- **不要上传含个人信息的真实文档**；需要说明文档结构时，可用 `make_samples.py` / `make_samples_v13.py` 生成相似结构的样本，或描述结构（如「3 节、每节不同页眉、含表格」）。
- 涉及 Excel 外链 / Word 版面 / Office 修复提示的问题，请尽量附上 `--cli --report` 输出的 JSON 里 `verify` 与 `warnings` 部分。

## 分支与提交规范

- 从 `main` 拉分支：`fix/xxx`、`feat/xxx`、`docs/xxx`。
- 提交信息用「类型(范围): 简述」：
  - `feat(xlsx): 支持 xx`
  - `fix(docx): 修复 xx`
  - `docs: 更新 README`
  - `chore: 打包脚本调整`
- 一个 PR 只做一件事；界面/行为改变请同步更新 README 与 CHANGELOG。
- 不要提交 `dist/`、`build/`、`samples/`、真实文档、截图临时文件（`.gitignore` 已忽略，请勿强制添加）。

## PR 说明

在 PR 描述里写清：

1. 动机与改了什么；
2. 影响哪些格式/流程（PDF 流程要求与 v1.1 的字节级结果保持一致，改动必须有回归证明）；
3. 你怎么验证的（见下）；
4. 是否有新的局限（请如实写进 README / CHANGELOG）。

## 本地自测

环境：Python 3.11+（开发用 3.13，Windows 64 位），`pip install -r requirements-dev.txt`。

```bat
:: 1) 语法编译
python -m py_compile doc_split_tool.py ooxml_split.py build.py make_icon.py make_samples.py make_samples_v13.py

:: 2) 最小冒烟测试（不需要真实桌面窗口，CI 也跑这个）
python tests\smoke_cli.py

:: 3) 生成测试样本（约 12 MB 的 docx/pptx/xlsx 与大图；输出到 samples\，已被 .gitignore 忽略）
python make_samples.py
python make_samples_v13.py

:: 4) 命令行分割 + 报告
python doc_split_tool.py --cli --input samples\xlsx_crosslink.xlsx --output-dir out_test --limit 3 --report out_test\report.json

:: 5) 图形界面自动测试（需要真实桌面窗口）
python doc_split_tool.py --gui-autotest --input samples\xlsx_crosslink.xlsx --output-dir out_gui --limit 3 --config out_gui\cfg.json --report out_gui\report.json
```

- 报告 JSON 的 `result.verify.content_table.rows` 是「内容无损核对表」（`{name, ok, total}` 列表，`ok == total` 才算通过）。
- 验证要点：每卷可被对应库重新打开、单元数合计 = 原件、每卷 ≤ 上限、核对表全一致、`source_unchanged = true`；如有警告会列在 `warnings`。
- 改动分割/核验逻辑时，请同时确认 PDF 回归：同一 PDF、同一上限下，分卷的字节数与切分区间应当与改动前一致。

## 打包

```bat
python build.py
```

产物 `dist\文档无损分割工具.exe`（onefile、窗口程序）。发版时 exe 只作为 Release 附件上传，**不要提交进 git**。

本仓库的 Release 附件由 `.github/workflows/release-exe.yml`（`workflow_dispatch`，输入参数 `tag`）在 windows-latest 上运行 `python build.py` 后通过 `gh release upload` 上传，需要 workflow 具备 `contents: write` 权限。

## 行为准则

友善、就事论事；不提交他人的私有文档或个人信息。

内容由AI生成

---
AIGC:
  Label: "1"
  ContentProducer: 001191340100MA8QP9WJ5400000
  ProduceID: e9cf408e-5386-4c77-8c44-d92d22bc1c6b:d4132225-8e27-49d8-8623-743ece1f8680
  ReservedCode1: ""
  ContentPropagator: 001191340100MA8QP9WJ5400000
  PropagateID: e9cf408e-5386-4c77-8c44-d92d22bc1c6b:d4132225-8e27-49d8-8623-743ece1f8680
  ReservedCode2: ""
---
