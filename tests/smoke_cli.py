# -*- coding: utf-8 -*-
"""最小冒烟测试（CI 用，不需要真实桌面窗口）：

    对 4 种格式各生成一个极小的合成文件 -> 用 `--cli` 模式分割 -> 检查退出码、
    返回报告里的 success 与核对表全部一致。

用法（仓库根目录）：
    python tests/smoke_cli.py
"""
import json
import os
import subprocess
import sys
import tempfile

# Windows CI runner 的默认控制台编码可能是 cp1252，打印中文会 UnicodeEncodeError：
# 统一把本进程输出改为 UTF-8（不可用时忽略），并让子进程用 UTF-8 模式。
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENTRY = os.path.join(ROOT, "doc_split_tool.py")


def make_pdf(path):
    import pikepdf
    pdf = pikepdf.Pdf.new()
    for _ in range(3):
        pdf.add_blank_page(page_size=(612, 792))
    pdf.save(path)
    pdf.close()


def make_docx(path):
    from docx import Document
    doc = Document()
    doc.add_heading("冒烟测试文档", level=1)
    for i in range(4):
        doc.add_paragraph("第 %d 段：用于 CLI 冒烟测试的正文。" % (i + 1))
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "A"
    tbl.cell(0, 1).text = "B"
    tbl.cell(1, 0).text = "1"
    tbl.cell(1, 1).text = "2"
    doc.save(path)


def make_pptx(path):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    for i in range(2):
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白版式
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        box.text_frame.text = "冒烟测试幻灯片 %d" % (i + 1)
    prs.save(path)


def make_xlsx(path):
    from openpyxl import Workbook
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "数据"
    ws1.append(["名称", "数值"])
    for i in range(4):
        ws1.append(["项目%d" % (i + 1), i + 1])
    ws2 = wb.create_sheet("参考")
    ws2["A1"] = 10
    ws1["B6"] = "=SUM(B2:B5)+参考!A1"
    wb.save(path)


BUILDERS = [
    ("test.pdf", make_pdf),
    ("test.docx", make_docx),
    ("test.pptx", make_pptx),
    ("test.xlsx", make_xlsx),
]


def check_report(kind, rep):
    if not rep.get("success"):
        return "success 不为 true：{}".format(rep.get("error"))
    res = rep.get("result") or {}
    v = res.get("verify") or {}
    if v.get("sizes_within_limit") is False:
        return "有分卷超过上限"
    ct = v.get("content_table")
    if ct and ct.get("rows"):
        bad = [r for r in ct["rows"] if r.get("ok") != r.get("total")]
        if bad:
            return "核对表存在不一致：{}".format(bad)
    else:
        if not v.get("pages_match"):
            return "pages_match 不为 True"
        if v.get("lossless_mismatches"):
            return "存在无损校验差异"
    return ""


def main():
    if not os.path.isfile(ENTRY):
        print("找不到入口:", ENTRY)
        return 2
    failures = []
    with tempfile.TemporaryDirectory(prefix="doc_split_smoke_") as tmp:
        for name, builder in BUILDERS:
            src = os.path.join(tmp, name)
            out = os.path.join(tmp, "out_" + name.split(".")[0])
            rep_path = os.path.join(tmp, "report_" + name.split(".")[0] + ".json")
            builder(src)
            cmd = [sys.executable, ENTRY, "--cli", "--input", src, "--output-dir", out,
                   "--limit", "1", "--mode", "overwrite", "--extlink", "on", "--report", rep_path]
            env = dict(os.environ)
            env["PYTHONUTF8"] = "1"
            env["PYTHONIOENCODING"] = "utf-8"
            p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                               errors="replace", env=env)
            if p.returncode != 0:
                failures.append("{}: CLI 退出码 {} / {}".format(name, p.returncode, (p.stderr or "")[-500:]))
                continue
            try:
                with open(rep_path, "r", encoding="utf-8") as f:
                    rep = json.load(f)
            except Exception as exc:
                failures.append("{}: 读不到报告 {}".format(name, exc))
                continue
            msg = check_report(name, rep)
            if msg:
                failures.append("{}: {}".format(name, msg))
                continue
            parts = [x for x in os.listdir(out) if "_part" in x]
            print("PASS {} -> {} 个分卷".format(name, len(parts)))
    if failures:
        print("\nFAIL:")
        for f in failures:
            print(" -", f)
        return 1
    print("\n全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
