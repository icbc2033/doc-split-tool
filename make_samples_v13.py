# -*- coding: utf-8 -*-
"""生成 v1.3.0 新测试样本：
   - samples/docx_multisection.docx：封面 + 目录 + 多节正文 + 附录，各节不同页眉/页脚/页码，含分页符/分节符/图片/表格/编号
   - samples/xlsx_crosslink.xlsx：多工作表，跨表公式（含空格表名、整列引用、区域引用、三维引用、结构化引用、定义名称）
"""
import os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "samples")
IMG_DIR = os.path.join(OUT, "imgs")


def imgs():
    return [os.path.join(IMG_DIR, "big%d.jpg" % i) for i in range(1, 9)]


def _add_page_field(par, instr):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    r = par.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "end")
    r._r.append(f1); r._r.append(it); r._r.append(f2)
    return r


def make_docx_multisection():
    import docx
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.enum.section import WD_SECTION, WD_ORIENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    IM = imgs()
    doc = docx.Document()

    # ---------- 第 1 节：封面（独立页眉，无页码） ----------
    s1 = doc.sections[0]
    s1.page_width = Inches(8.27); s1.page_height = Inches(11.69)  # A4
    s1.header.paragraphs[0].text = "封面页眉 · 投标文件（多节测试样本）"
    s1.footer.paragraphs[0].text = "封面页脚（本页无页码域）"
    s1.different_first_page_header_footer = False

    doc.add_paragraph("").alignment = WD_ALIGN_PARAGRAPH.CENTER
    t = doc.add_paragraph("多节多页眉文档 —— Word 分节切分样本")
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in t.runs:
        r.font.size = Pt(26); r.bold = True; r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x8C)
    doc.add_paragraph("封面 | 目录 | 正文（3 节） | 附录（横向）", style="Intense Quote")
    doc.add_picture(IM[0], width=Inches(5.0))
    doc.add_paragraph("封面图：高分辨率占位图。")

    # ---------- 第 2 节：目录 ----------
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    s2.header.is_linked_to_previous = False
    s2.footer.is_linked_to_previous = False
    s2.header.paragraphs[0].text = "目录页眉 · 目录"
    fp = s2.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("目录页码：")
    _add_page_field(fp, "PAGE")
    doc.add_paragraph("目 录", style="Heading 1")
    # TOC 域 + 占位文本
    p = doc.add_paragraph()
    r = p.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin"); f1.set(qn("w:dirty"), "true")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = ' TOC \\o "1-3" \\h \\z \\u '
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
    r._r.append(f1); r._r.append(it); r._r.append(f2)
    p.add_run("（目录域：在 Word 中右键「更新域」即可生成目录）")
    r2 = p.add_run()
    f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
    r2._r.append(f3)
    for i in range(1, 9):
        doc.add_paragraph("第 %d 章 目 录 条 目 占 位 行" % i, style="TOC 1" if False else None)

    # ---------- 第 3 节：正文之一 ----------
    s3 = doc.add_section(WD_SECTION.NEW_PAGE)
    s3.header.is_linked_to_previous = False
    s3.footer.is_linked_to_previous = False
    s3.header.paragraphs[0].text = "正文页眉 · 第一部分（第 1–4 章）"
    fp = s3.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("第 "); _add_page_field(fp, "PAGE"); fp.add_run(" 页 / 共 "); _add_page_field(fp, "NUMPAGES"); fp.add_run(" 页")

    for ch in range(1, 5):
        doc.add_heading("第 %d 章 正文第一部分" % ch, level=1)
        for k in range(4):
            para = doc.add_paragraph(
                "第 %d 章第 %d 段：正文内容，用于验证按段落切分后样式、编号、页眉页脚与分节属性是否逐项一致。" % (ch, k + 1))
            if k % 2 == 1:
                para.runs[0].bold = True
        for i in range(1, 4):
            doc.add_paragraph("编号条目 %d-%d：验收标准与说明。" % (ch, i), style="List Number")
        if ch == 1:
            # 直接编号（段落 numPr：numId=1 / ilvl=0），用于核对「编号（numId/ilvl）」逐项一致
            for k in range(3):
                np = doc.add_paragraph("直接编号条目 %d：numPr 编号核对。" % (k + 1))
                ppr = np._p.get_or_add_pPr()
                numpr = OxmlElement("w:numPr")
                ilvl_el = OxmlElement("w:ilvl"); ilvl_el.set(qn("w:val"), "0")
                nid_el = OxmlElement("w:numId"); nid_el.set(qn("w:val"), "1")
                numpr.append(ilvl_el); numpr.append(nid_el)
                ppr.append(numpr)
        if ch in (1, 2, 3, 4):
            doc.add_picture(IM[ch], width=Inches(5.0))
            doc.add_paragraph("正文图 %d：随段落插入的图片。" % ch)
        if ch == 2:
            tb = doc.add_table(rows=3, cols=3); tb.style = "Table Grid"
            for rr in range(3):
                for cc in range(3):
                    tb.cell(rr, cc).text = "正文表 R%dC%d" % (rr + 1, cc + 1)
        if ch == 3:
            # 显式分页符（不应丢失）
            doc.add_paragraph("手动分页符之后的段落（分页符前）。").add_run().add_break(WD_BREAK.PAGE)
            doc.add_paragraph("手动分页符之后的段落（分页符后）。")

    # ---------- 第 4 节：正文之二（连续分节，同一页开始） ----------
    s4 = doc.add_section(WD_SECTION.CONTINUOUS)
    s4.header.is_linked_to_previous = False
    s4.footer.is_linked_to_previous = False
    s4.header.paragraphs[0].text = "正文页眉 · 第二部分（连续分节）"
    fp = s4.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("第二部分页码 ")
    _add_page_field(fp, "PAGE")
    for ch in range(5, 8):
        doc.add_heading("第 %d 章 正文第二部分" % ch, level=2)
        for k in range(5):
            doc.add_paragraph("第 %d 章第 %d 段：连续分节（无换页）的第二部分正文。" % (ch, k + 1))
        if ch in (5, 6, 7):
            doc.add_picture(IM[ch % len(IM)], width=Inches(4.6))
            doc.add_paragraph("正文二图 %d。" % ch)

    # ---------- 第 5 节：附录（横向页面 + 页码从 1 重新开始） ----------
    s5 = doc.add_section(WD_SECTION.NEW_PAGE)
    s5.orientation = WD_ORIENT.LANDSCAPE
    s5.page_width, s5.page_height = s5.page_height, s5.page_width
    s5.left_margin = s5.right_margin = Inches(0.8)
    s5.header.is_linked_to_previous = False
    s5.footer.is_linked_to_previous = False
    s5.header.paragraphs[0].text = "附录页眉 · 横向页面"
    fp = s5.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("附录页码（从 1 起）："); _add_page_field(fp, "PAGE")
    # pgNumType start=1（按 schema 顺序插在 cols 前）
    pgn = OxmlElement("w:pgNumType"); pgn.set(qn("w:start"), "1")
    cols = s5._sectPr.find(qn("w:cols"))
    if cols is not None:
        s5._sectPr.insert(list(s5._sectPr).index(cols), pgn)
    else:
        s5._sectPr.append(pgn)

    doc.add_heading("附 录 A 横向页面与重新编号", level=1)
    for k in range(4):
        doc.add_paragraph("附录段落 %d：横向页面、修改后的页边距与从 1 开始的页码设置保存在 sectPr 中。" % (k + 1))
    doc.add_picture(IM[6], width=Inches(5.6))
    doc.add_paragraph("附录图：横向页面中的图片。")
    doc.add_paragraph("（全文结束）", style="Intense Quote")

    path = os.path.join(OUT, "docx_multisection.docx")
    doc.save(path)
    return path


def make_xlsx_crosslink():
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.worksheet.table import Table, TableStyleInfo

    IM = imgs()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "目录"
    ws["A1"] = "跨表公式样本册（v1.3.0）"
    ws["A1"].font = Font(size=16, bold=True, color="1F4E8C")
    ws["A3"] = "工作表：目录 / 数据 表 / 汇总 / 附件1..5"
    ws["A4"] = "跨表公式：区域引用、整列引用、带空格表名、三维引用（需人工确认）、结构化引用（需人工确认）"
    ws["B3"] = "=SUM('数据 表'!B2:B11)"
    ws["B4"] = "='汇总'!B2"

    ws2 = wb.create_sheet("数据 表")
    ws2.append(["商品", "数量", "单价", "金额"])
    for c in range(1, 5):
        cell = ws2.cell(row=1, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
    for r in range(2, 12):
        ws2.cell(row=r, column=1, value="商品-%d" % r)
        ws2.cell(row=r, column=2, value=r * 3)
        ws2.cell(row=r, column=3, value=round(4.5 + r, 2))
        ws2.cell(row=r, column=4, value="=B%d*C%d" % (r, r))
    ws2["A14"] = "合计"
    ws2["B14"] = "=SUM(B2:B11)"
    ws2.column_dimensions["A"].width = 16
    tab = Table(displayName="销售表", ref="A1:D11")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    ws2.add_table(tab)

    ws3 = wb.create_sheet("汇总")
    ws3["A1"] = "跨表公式汇总"
    ws3["A1"].font = Font(bold=True, size=13)
    rows = [
        ("带空格表名（引号）", "='数据 表'!B2*2"),
        ("区域引用", "=SUM('数据 表'!B2:B11)"),
        ("整列引用", "=SUM('数据 表'!B:B)"),
        ("三维引用（需人工确认）", "=SUM(目录:汇总!A1)"),
        ("结构化引用（需人工确认）", "=SUM('数据 表'!销售表[数量])"),
        ("引用附件1", "=附件1!B2"),
    ]
    for i, (label, f) in enumerate(rows, start=2):
        ws3.cell(row=i, column=1, value=label)
        ws3.cell(row=i, column=2, value=f)
    ws3.column_dimensions["A"].width = 30
    ws3.column_dimensions["B"].width = 32

    for i in range(5):
        wsx = wb.create_sheet("附件%d" % (i + 1))
        wsx["A1"] = "附件工作表 %d（含大图）" % (i + 1)
        im = XLImage(IM[i])
        im.width, im.height = 760, 570
        wsx.add_image(im, "A3")
        wsx["B2"] = "='数据 表'!B%d+%d" % (i + 2, i + 1)
        wsx["C2"] = "=IF('数据 表'!B2>0,\"有\",\"无\")"
        wsx["A60"] = "附件 %d 结束" % (i + 1)
    # 附件4 加一条三维引用；附件5 加汇总引用；附件2/附件3 加结构化引用与三维引用（需人工确认路径）
    wb["附件4"]["D2"] = "=SUM(目录:汇总!B2)"
    wb["附件5"]["D2"] = "=汇总!B2+1"
    wb["附件2"]["E2"] = "=SUM('数据 表'!销售表[数量])"
    wb["附件3"]["E2"] = "=SUM(目录:汇总!B2)+1"

    # 定义名称引用别表（应提示需人工确认）
    from openpyxl.workbook.defined_name import DefinedName
    dn = DefinedName("费率引用", attr_text="'数据 表'!$B$1")
    wb.defined_names.add(dn)

    path = os.path.join(OUT, "xlsx_crosslink.xlsx")
    wb.save(path)
    return path


if __name__ == "__main__":
    print("docx:", make_docx_multisection(), os.path.getsize(os.path.join(OUT, "docx_multisection.docx")))
    print("xlsx:", make_xlsx_crosslink(), os.path.getsize(os.path.join(OUT, "xlsx_crosslink.xlsx")))