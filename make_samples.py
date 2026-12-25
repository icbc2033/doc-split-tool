# -*- coding: utf-8 -*-
"""生成 v1.2.0 测试样本：docx / pptx / xlsx（含大图，体积可触发多卷）。"""
import os
import random
import sys
from PIL import Image

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "samples")
IMG_DIR = os.path.join(OUT, "imgs")
os.makedirs(IMG_DIR, exist_ok=True)


def make_noise_jpeg(path, w, h, quality=90, seed=1):
    rnd = random.Random(seed)
    # 用随机字节保证 JPEG 不可再压缩（体积足够大）
    data = rnd.randbytes(w * h * 3)
    img = Image.frombytes("RGB", (w, h), data)
    img.save(path, "JPEG", quality=quality)
    return path


def make_noise_png(path, w, h, seed=2):
    rnd = random.Random(seed)
    data = rnd.randbytes(w * h * 3)
    img = Image.frombytes("RGB", (w, h), data)
    img.save(path, "PNG", compress_level=1)
    return path


def gen_images():
    paths = []
    sizes = [(1480, 1110), (1520, 1140), (1440, 1080), (1560, 1170),
             (1480, 1110), (1500, 1125), (1540, 1155), (1460, 1095)]
    for i, (w, h) in enumerate(sizes):
        p = os.path.join(IMG_DIR, "big%d.jpg" % (i + 1))
        if not os.path.exists(p):
            make_noise_jpeg(p, w, h, seed=10 + i)
        paths.append(p)
    p = os.path.join(IMG_DIR, "pic1.png")
    if not os.path.exists(p):
        make_noise_png(p, 1200, 900, seed=20)
    return paths


def make_docx(imgs):
    import docx
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = docx.Document()
    sec = doc.sections[0]
    sec.header.paragraphs[0].text = "项目投标文件（测试样本）—— 页眉演示"
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = footer.add_run("第 ")
    run = footer.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = "PAGE"
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "end")
    run._r.append(f1); run._r.append(it); run._r.append(f2)
    footer.add_run(" 页")

    doc.add_heading("测试文档：Word 无损切分样本", level=0)
    p = doc.add_paragraph("本文档用于验证 PDF/Office 文档无损分割工具（v1.2.0）对 Word（.docx）的处理。")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 编号列表（使用内置编号样式）
    for i in range(1, 5):
        doc.add_paragraph("编号条目 %d：本章说明文档的总体要求与验收标准。" % i, style="List Number")
    for i in range(1, 4):
        doc.add_paragraph("项目符号 %d：支持图片、表格、页眉页脚与编号的完整保留。" % i, style="List Bullet")

    tables = 0
    img_idx_doc = 0
    for idx in range(1, 46):
        doc.add_heading("第 %d 节 文档内容" % idx, level=1 if idx % 5 == 1 else 2)
        para = doc.add_paragraph(
            "这是第 %d 段正文：文档按段落与表格等正文块进行无损切分，样式、编号、图片与表格均应完整保留。" % idx)
        para.paragraph_format.first_line_indent = Pt(21)
        if idx % 3 == 0:
            para2 = doc.add_paragraph("第 %d 段补充说明：切分后版面可能重排，但文字内容与样式不会丢失。" % idx)
            para2.runs[0].bold = True
        if idx in (5, 10, 15, 20, 25, 30, 35, 40):
            img = imgs[idx % len(imgs)]
            doc.add_picture(img, width=Inches(5.2))
            doc.add_paragraph("图 %d：随段落插入的高分辨率图片。" % (img_idx_doc + 1))
            img_idx_doc += 1
        if idx in (8, 18, 28, 38):
            tables += 1
            t = doc.add_table(rows=4, cols=4)
            t.style = "Table Grid"
            for rr in range(4):
                for cc in range(4):
                    cell = t.cell(rr, cc)
                    cell.text = "表%d R%dC%d" % (tables, rr + 1, cc + 1)
            doc.add_paragraph("表 %d：跨列/单元格内容随表格整体保留。" % tables)

    doc.add_paragraph("（全文结束）", style="Intense Quote")
    path = os.path.join(OUT, "sample_doc.docx")
    doc.save(path)
    return path


def make_pptx(imgs):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "PowerPoint 无损切分样本"
    slide.placeholders[1].text = "测试幻灯片 · 图片 / 备注 / 图表 / 表格 / 超链接"

    sections = [
        "第一部分：项目背景与目标", "第二部分：技术方案说明", "第三部分：实施计划",
        "第四部分：质量保障措施", "第五部分：售后服务与培训", "第六部分：报价与商务条款",
    ]
    img_idx = 0
    for i in range(1, 14):
        layout = prs.slide_layouts[1]  # Title and Content
        s = prs.slides.add_slide(layout)
        s.shapes.title.text = "第 %d 张幻灯片：%s" % (i, sections[i % len(sections)])
        body = s.placeholders[1].text_frame
        body.text = "要点一：幻灯片按连续区间切分，顺序不变（第 %d 页）" % i
        for j in range(2, 5):
            p = body.add_paragraph()
            p.text = "要点%d：保留母版、版式、主题、备注与超链接关系（示例文本）" % j
            p.level = 0
        if i == 1:
            link_run = p.add_run()
            link_run.text = " 官网链接"
            link_run.hyperlink.address = "https://example.com/ooxml-split-test"
        if i in (2, 3, 4, 5, 6, 8, 9, 10, 11, 12):
            s.shapes.add_picture(imgs[img_idx % len(imgs)], Inches(5.9), Inches(1.6), width=Inches(4.1))
            img_idx += 1
            # 备注
            s.notes_slide.notes_text_frame.text = "第 %d 页备注：本页备注文本也需随幻灯片保留。" % i
        if i == 4:
            rows, cols = 3, 4
            tbl = s.shapes.add_table(rows, cols, Inches(1.0), Inches(4.6), Inches(6.0), Inches(1.5)).table
            for rr in range(rows):
                for cc in range(cols):
                    tbl.cell(rr, cc).text = "T%d-%d" % (rr, cc)
        if i == 5:
            chart_data = CategoryChartData()
            chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
            chart_data.add_series("销售额", (19.2, 21.4, 16.7, 25.1))
            s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.0), Inches(4.6),
                               Inches(7.0), Inches(3.0), chart_data)
        if i in (7, 13):
            s.notes_slide.notes_text_frame.text = "第 %d 页备注：备注内容随幻灯片保留。" % i

    path = os.path.join(OUT, "sample_ppt.pptx")
    prs.save(path)
    return path


def make_xlsx(imgs):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.chart import BarChart, Reference
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "封面"
    ws.merge_cells("A1:F1")
    ws["A1"] = "Excel 无损切分样本（多工作表 / 跨表公式 / 图片）"
    ws["A1"].font = Font(size=18, bold=True, color="1F4E8C")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 28
    ws.row_dimensions[1].height = 32
    ws["A4"] = "说明：按工作表整张切分；跨表公式引用卷外表时可能显示 #REF!。"
    ws["A6"] = "=销售明细!B2+0"
    ws["A7"] = "='销售明细'!B3*2"
    ws["A8"] = "=SUM(库存!B2:B8)"

    ws2 = wb.create_sheet("销售明细")
    headers = ["日期", "商品", "数量", "单价", "金额", "备注"]
    ws2.append(headers)
    for c in range(1, 7):
        cell = ws2.cell(row=1, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
        cell.alignment = Alignment(horizontal="center")
    thin = Side(style="thin", color="999999")
    for r in range(2, 42):
        ws2.cell(row=r, column=1, value="2026-12-%02d" % ((r % 28) + 1))
        ws2.cell(row=r, column=2, value="商品-%d" % (r - 1))
        ws2.cell(row=r, column=3, value=(r * 7) % 50 + 1)
        ws2.cell(row=r, column=4, value=round(10 + (r % 9) * 2.5, 2))
        ws2.cell(row=r, column=5, value="=C%d*D%d" % (r, r))
        ws2.cell(row=r, column=6, value="备注文本-%d" % r)
        ws2.cell(row=r, column=5).number_format = "#,##0.00"
        ws2.cell(row=r, column=5).border = Border(bottom=thin)
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["F"].width = 22
    ws2.row_dimensions[1].height = 24
    ws2.freeze_panes = "A2"
    ws2.merge_cells("F44:F44")
    dv = DataValidation(type="list", formula1='"已完成,进行中,待确认"', allow_blank=True)
    ws2.add_data_validation(dv)
    dv.add("G2:G40")
    for r in range(2, 6):
        ws2.cell(row=r, column=7, value="已完成")
    ws2.conditional_formatting.add(
        "E2:E41", CellIsRule(operator="greaterThan", formula=["500"],
                             fill=PatternFill("solid", fgColor="FFE699")))
    ws2["H2"] = "=库存!B2*2"

    ws3 = wb.create_sheet("库存")
    ws3.append(["仓库", "库存量", "安全库存", "状态"])
    for r in range(2, 16):
        ws3.cell(row=r, column=1, value="仓库-%d" % (r - 1))
        ws3.cell(row=r, column=2, value=r * 11)
        ws3.cell(row=r, column=3, value=20)
        ws3.cell(row=r, column=4, value='=IF(B%d>C%d,"充足","不足")' % (r, r))
    ws3["B20"] = "=销售明细!C2*3"
    img = XLImage(imgs[0])
    img.width, img.height = 640, 480
    ws3.add_image(img, "F2")

    ws4 = wb.create_sheet("汇总")
    ws4["A1"] = "跨表汇总"
    ws4["A1"].font = Font(bold=True, size=14)
    ws4["A3"] = "销售总额"
    ws4["B3"] = "=SUM(销售明细!E2:E41)"
    ws4["A4"] = "库存合计"
    ws4["B4"] = "=SUM(库存!B2:B15)"
    ws4["A5"] = "封面引用"
    ws4["B5"] = "=封面!A6"
    ws4["A6"] = "计数"
    ws4["B6"] = "=COUNTA(销售明细!B2:B41)"
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 18
    for r in range(3, 7):
        ws4.cell(row=r, column=2).number_format = "#,##0.00"

    chart = BarChart()
    chart.title = "库存量前五"
    data = Reference(ws3, min_col=2, min_row=1, max_row=6)
    cats = Reference(ws3, min_col=1, min_row=2, max_row=6)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws4.add_chart(chart, "D3")

    ws5 = wb.create_sheet("隐藏参数")
    ws5["A1"] = "参数"
    ws5["B1"] = 0.13
    ws5["A2"] = "税率"
    ws5.sheet_state = "hidden"

    for i in range(6):
        wsx = wb.create_sheet("附件%d" % (i + 1))
        wsx["A1"] = "高分辨率附件图片 %d" % (i + 1)
        im = XLImage(imgs[(i + 2) % len(imgs)])
        im.width, im.height = 720, 540
        wsx.add_image(im, "A3")
        wsx["A60"] = "附件 %d 结束" % (i + 1)
        wsx["B2"] = "=汇总!B3" if i == 0 else "=销售明细!C2+%d" % i

    path = os.path.join(OUT, "sample_xlsx.xlsx")
    wb.save(path)
    return path


if __name__ == "__main__":
    imgs = gen_images()
    for p in imgs:
        print("img", os.path.basename(p), os.path.getsize(p))
    d = make_docx(imgs); print("docx", d, os.path.getsize(d))
    p = make_pptx(imgs); print("pptx", p, os.path.getsize(p))
    x = make_xlsx(imgs); print("xlsx", x, os.path.getsize(x))