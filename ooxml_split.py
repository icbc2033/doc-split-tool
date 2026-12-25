# -*- coding: utf-8 -*-
"""
OOXML（.docx / .pptx / .xlsx）按大小上限拆分的核心实现（v1.3.0）。

思路：不重建文档，而是「包级复制 + 选择性裁剪」：
  - 以原文件的 OPC 包（zip）为基础，整体保留样式表 / 主题 / 母版 / 版式 / 字体 / 编号定义 /
    页眉页脚 / 媒体等全部部件；
  - 只修改主部件（document.xml / presentation.xml / workbook.xml）中的「内容单元」范围
    （Word 正文块 / PPT 幻灯片 / Excel 工作表），并同步裁剪对应的关系（.rels）；
  - 从包根关系出发做可达性遍历，只保留本卷实际可达的部件：未被引用的图片、媒体、
    嵌入对象、共享字符串、cellXfs 样式等会被自动去掉，避免虚占体积；
  - 最后修正 [Content_Types].xml，去掉已不存在部件的 Override。

内容单元定义：
  - DOCX：正文（w:body）下除最终 sectPr 外的每个块级元素（段落 w:p、表格 w:tbl、
          内容控件 w:sdt 等）为一个单元；表格不跨卷拆开；每卷末尾带上原 sectPr。
  - PPTX：演示文稿中的幻灯片（p:sldIdLst 顺序），每卷为连续区间的幻灯片。
  - XLSX：工作簿中的工作表（workbook.xml 的 sheets 顺序），每卷为连续区间的若干张
          完整工作表（含隐藏表/图表表）；按行拆单张巨型表不做。
"""

import copy
import hashlib
import io
import math
import os
import posixpath
import re
import time
import zipfile
from urllib.parse import unquote, quote

from lxml import etree

# ----------------------------------------------------------------------------
# 常量 / 命名空间
# ----------------------------------------------------------------------------

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS_STRICT = "http://purl.oclc.org/ooxml/officeDocument/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
VML_NS = "urn:schemas-microsoft-com:vml"

SUPPORTED_EXTS = (".pdf", ".docx", ".xlsx", ".pptx")

EXT_INFO = {
    ".docx": {"kind": "docx", "name": "Word 文档（.docx）"},
    ".pptx": {"kind": "pptx", "name": "PowerPoint 演示文稿（.pptx）"},
    ".xlsx": {"kind": "xlsx", "name": "Excel 工作簿（.xlsx）"},
}

LEGACY_HINTS = {
    ".doc": ("Word 97-2003 旧格式（.doc）",
             "暂不支持旧格式 .doc。请先用 Microsoft Word 或 WPS 打开该文件，「另存为」选择「.docx」格式后再用本工具分割。"),
    ".xls": ("Excel 97-2003 旧格式（.xls）",
             "暂不支持旧格式 .xls。请先用 Microsoft Excel 或 WPS 表格打开该文件，「另存为」选择「.xlsx」格式后再用本工具分割。"),
    ".ppt": ("PowerPoint 97-2003 旧格式（.ppt）",
             "暂不支持旧格式 .ppt。请先用 Microsoft PowerPoint 或 WPS 演示打开该文件，「另存为」选择「.pptx」格式后再用本工具分割。"),
}

MACRO_HINTS = {
    ".docm": ("启用宏的 Word 文档（.docm）",
              "暂不支持宏格式 .docm。请先用 Word 或 WPS 打开，选择「另存为」普通的「.docx」格式后再用本工具分割。"),
    ".xlsm": ("启用宏的 Excel 工作簿（.xlsm）",
              "暂不支持宏格式 .xlsm。请先用 Excel 或 WPS 表格打开，选择「另存为」普通的「.xlsx」格式后再用本工具分割。"),
    ".pptm": ("启用宏的 PowerPoint 演示文稿（.pptm）",
              "暂不支持宏格式 .pptm。请先用 PowerPoint 或 WPS 演示打开，选择「另存为」普通的「.pptx」格式后再用本工具分割。"),
}

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# Word 主文档部件必须保留的关系类型（后缀）
DOC_STRUCT_REL = {
    "styles", "numbering", "settings", "fontTable", "theme", "webSettings",
    "footnotes", "endnotes", "comments", "commentsExtended", "commentsIds",
    "commentsExtensible", "people", "customXml", "customXmlProps", "glossaryDocument",
}
# PPT 演示文稿部件保留的关系类型（后缀）
PPT_STRUCT_REL = {
    "slideMaster", "notesMaster", "handoutMaster", "presProps", "viewProps",
    "tableStyles", "theme",
}
# Excel 工作簿部件保留的关系类型（后缀；calcChain 会被丢弃）
XLSX_STRUCT_REL = {
    "styles", "theme", "sharedStrings", "externalLink", "pivotCacheDefinition",
    "connections", "customXml", "customXmlProps", "metadata", "person",
}


class OoxmlError(Exception):
    """面向用户的中文错误消息。"""


class OoxmlCancelled(Exception):
    """用户取消了分割。"""


# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------

def _hbytes(n):
    if n < 1_000_000:
        return "{:,} 字节".format(n)
    return "{:.2f} MB（{:,} 字节）".format(n / 1_000_000, n)


def _hbytes_short(n):
    if n < 1_000_000:
        return "{:,} B".format(n)
    return "{:.2f} MB".format(n / 1_000_000)


def ext_kind(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in EXT_INFO:
        return EXT_INFO[ext]["kind"], ext
    return None, ext


def unsupported_message(filename):
    """不支持的扩展名 → 中文说明；支持则返回 None。"""
    ext = os.path.splitext(filename)[1].lower()
    if ext in EXT_INFO or ext == ".pdf":
        return None
    if ext in LEGACY_HINTS:
        title, hint = LEGACY_HINTS[ext]
        return "不支持的文件类型：{}\n{}".format(title, hint)
    if ext in MACRO_HINTS:
        title, hint = MACRO_HINTS[ext]
        return "不支持的文件类型：{}\n{}".format(title, hint)
    if not ext:
        return "无法识别文件类型（没有扩展名）。\n本工具支持：.pdf、.docx、.xlsx、.pptx。"
    return ("不支持的文件类型「{}」。\n本工具仅支持：.pdf、.docx、.xlsx、.pptx。\n"
            "旧版 .doc/.xls/.ppt 或宏格式 .docm/.xlsm/.pptm 请先用 Office / WPS 另存为新格式。").format(ext)


def _xml_bytes(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rels_name(part):
    if part in ("", "/"):
        return "_rels/.rels"
    d, f = posixpath.split(part)
    return (d + "/" if d else "") + "_rels/" + f + ".rels"


def _part_from_rels(name):
    if name == "_rels/.rels":
        return ""
    if "/_rels/" in name:
        d, rest = name.rsplit("/_rels/", 1)
        return (d + "/" if d else "") + rest[:-5]
    if name.startswith("_rels/"):
        return name[len("_rels/"):-5]
    return None


def _resolve_target(part, target):
    t = unquote(target or "")
    if not t:
        return ""
    if t.startswith("/"):
        return t.lstrip("/")
    base = posixpath.dirname(part) if part else ""
    return posixpath.normpath(posixpath.join(base, t)).lstrip("/")


def _rel_suffix(typ):
    return (typ or "").rsplit("/", 1)[-1]


def _parse_rels_bytes(data):
    if not data:
        return []
    root = etree.fromstring(data)
    out = []
    for rel in root:
        if not isinstance(rel.tag, str) or not rel.tag.endswith("}Relationship"):
            continue
        mode = rel.get("TargetMode", "")
        out.append({
            "id": rel.get("Id"),
            "type": rel.get("Type", ""),
            "target": rel.get("Target", ""),
            "external": mode.lower() == "external",
            "orig": rel,
        })
    return out


def _xml_ref_ids(elements):
    """收集 XML 元素中所有关系命名空间属性值（r:id / r:embed / r:link 等）。"""
    refs = set()
    pre = ("{" + REL_NS + "}", "{" + REL_NS_STRICT + "}")
    for el in elements:
        for node in el.iter():
            for k, v in node.attrib.items():
                if k.startswith(pre[0]) or k.startswith(pre[1]):
                    refs.add(v)
    return refs


class Package:
    """一个 OPC（zip）包的只读内存表示。"""

    def __init__(self, path):
        self.path = path
        if not zipfile.is_zipfile(path):
            try:
                with open(path, "rb") as f:
                    head = f.read(8)
            except OSError as exc:
                raise OoxmlError("无法读取文件：{}".format(exc))
            ext = os.path.splitext(path)[1].lower() or ".office"
            if head.startswith(OLE_MAGIC):
                raise OoxmlError(
                    "无法打开该文件：它可能已加密（设置了打开密码），或实际是旧版/其它二进制 Office 格式。\n"
                    "请先用 Microsoft Office 或 WPS 打开该文件，取消密码并「另存为」不加密的新格式（{}）后再试。".format(ext))
            raise OoxmlError("无法打开该文件：它不是有效的 {} 文件（可能已损坏）。".format(ext))
        try:
            with zipfile.ZipFile(path) as z:
                bad = z.testzip()
                if bad is not None:
                    raise OoxmlError("文件已损坏（压缩包内条目校验失败：{}）。".format(bad))
                self.names = [i.filename for i in z.infolist()]
                self.files = {n: z.read(n) for n in self.names}
        except OoxmlError:
            raise
        except Exception as exc:
            raise OoxmlError("无法打开该文件：{}".format(exc))

    def main_part(self):
        if "_rels/.rels" not in self.files:
            raise OoxmlError("文件结构不完整：缺少包关系（_rels/.rels），不是有效的 Office 文档。")
        for rel in _parse_rels_bytes(self.files["_rels/.rels"]):
            if rel["type"].endswith("/officeDocument") and not rel["external"]:
                tgt = _resolve_target("", rel["target"])
                if tgt in self.files:
                    return tgt
                raise OoxmlError("文件结构不完整：找不到主文档部件（{}）。".format(tgt))
        raise OoxmlError("文件结构不完整：没有找到主文档部件。")

    def rels_of(self, part):
        return _parse_rels_bytes(self.files.get(_rels_name(part)))

    def rel_target(self, part, rel):
        if rel is None or rel["external"]:
            return None
        return _resolve_target(part, rel["target"])


def _rewrite_content_types(ct_bytes, final_names):
    root = etree.fromstring(ct_bytes)
    for ov in list(root):
        if not isinstance(ov.tag, str) or not ov.tag.endswith("}Override"):
            continue
        pn = unquote(ov.get("PartName", "")).lstrip("/")
        if pn not in final_names:
            root.remove(ov)
    return _xml_bytes(root)


def _assemble_package(pkg, modified, keep_rel_fn, extra_files=None, extra_rels=None):
    """
    根据 keep_rel_fn(part, rel) 裁剪关系并做可达性遍历，生成最终输出包内容。
    extra_files: {part_name: bytes} 新增部件（可选，例如 Excel 的 externalLink）；
    extra_rels:  {part: rels_bytes} 新增部件自己的 .rels（可选）。
    返回：(files_dict, order_list)
    """
    files_all = dict(pkg.files)
    files_all.update(modified)
    if extra_files:
        files_all.update(extra_files)

    rels_map = {}
    rels_file_of = {}
    for name in pkg.names:
        if not name.endswith(".rels"):
            continue
        part = _part_from_rels(name)
        if part is None:
            continue
        rels_map[part] = _parse_rels_bytes(files_all.get(name))
        rels_file_of[part] = name
    if extra_rels:
        for part, data in extra_rels.items():
            rels_map[part] = _parse_rels_bytes(data)

    kept_rels_cache = {}
    visited = set()

    def kept_rels(part):
        if part in kept_rels_cache:
            return kept_rels_cache[part]
        rels = [r for r in rels_map.get(part, []) if keep_rel_fn(part, r)]
        kept_rels_cache[part] = rels
        return rels

    def walk(part):
        if part in visited:
            return
        visited.add(part)
        for r in kept_rels(part):
            if r["external"]:
                continue
            tgt = _resolve_target(part, r["target"])
            if tgt and tgt in files_all:
                walk(tgt)

    walk("")

    kept_parts = visited - {""}
    out = {}
    for name in pkg.names:
        if name == "[Content_Types].xml" or name.endswith(".rels"):
            continue
        if name in kept_parts:
            out[name] = files_all[name]
    if extra_files:
        for name in extra_files:
            if name in kept_parts and name not in out:
                out[name] = extra_files[name]

    # 写出裁剪后的 rels
    for part in visited:
        rels = kept_rels(part)
        if not rels:
            continue
        rname = _rels_name(part)
        root = etree.Element("{%s}Relationships" % PKG_REL_NS, nsmap={None: PKG_REL_NS})
        for r in rels:
            root.append(copy.deepcopy(r["orig"]))
        out[rname] = _xml_bytes(root)

    final_names = set(out.keys())
    out["[Content_Types].xml"] = _rewrite_content_types(
        files_all["[Content_Types].xml"], final_names)
    final_names.add("[Content_Types].xml")

    order = [n for n in pkg.names if n in out]
    for n in list(out.keys()):
        if n not in order:
            order.append(n)
    return out, order


def _zip_bytes(order, files_map):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as z:
        for name in order:
            z.writestr(name, files_map[name])
    return buf.getvalue()


def validate_package(files_map, label=""):
    """
    包结构一致性校验（不依赖 Office）：
      1) 所有 xml / rels 良构；
      2) [Content_Types].xml 的 Override 均指向存在的部件；
      3) 所有内部关系目标存在（无悬空关系）；
      4) XML 中的 r:id / r:embed / r:link 等关系引用均能在该部件的关系中找到。
    返回问题列表（空列表 = 通过）。
    """
    problems = []
    pre = ("{" + REL_NS + "}", "{" + REL_NS_STRICT + "}")
    names = set(files_map.keys())

    # 1) 良构
    xml_roots = {}
    for name, data in files_map.items():
        low = name.lower()
        if low.endswith(".xml") or low.endswith(".rels"):
            try:
                xml_roots[name] = etree.fromstring(data)
            except Exception as exc:
                problems.append("{}: XML 不可解析（{}）".format(name, exc))
    if problems:
        return problems[:20]

    # 2) Content_Types
    ct = xml_roots.get("[Content_Types].xml")
    if ct is None:
        problems.append("缺少 [Content_Types].xml")
    else:
        for ov in ct:
            if isinstance(ov.tag, str) and ov.tag.endswith("}Override"):
                pn = unquote(ov.get("PartName", "")).lstrip("/")
                if pn not in names:
                    problems.append("Content_Types 引用了不存在的部件：{}".format(pn))

    # 3) 关系目标存在 + 4) rId 引用存在
    rels_by_part = {}
    for name, root in xml_roots.items():
        if not name.endswith(".rels"):
            continue
        part = _part_from_rels(name)
        ids = {}
        for rel in root:
            if not isinstance(rel.tag, str) or not rel.tag.endswith("}Relationship"):
                continue
            rid = rel.get("Id")
            ext = (rel.get("TargetMode", "") or "").lower() == "external"
            ids[rid] = rel
            if not ext:
                tgt = _resolve_target(part if part else "", rel.get("Target", ""))
                if tgt and tgt not in names:
                    problems.append("关系目标不存在：{} → {}（{}: {}）".format(
                        name, tgt, rid, rel.get("Type", "").rsplit("/", 1)[-1]))
        rels_by_part[part if part is not None else ""] = ids

    for name, root in xml_roots.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        refs = set()
        for node in root.iter():
            for k, v in node.attrib.items():
                if k.startswith(pre[0]) or k.startswith(pre[1]):
                    refs.add(v)
        if not refs:
            continue
        ids = rels_by_part.get(name, {})
        missing = sorted(r for r in refs if r not in ids)
        if missing:
            problems.append("{} 引用了不存在的关系 ID：{}".format(name, "、".join(missing[:6])))
    return problems[:30]


# ----------------------------------------------------------------------------
# 通用检查（不打开内容）
# ----------------------------------------------------------------------------

def _rels_index(files, part):
    """部件 part 的关系索引：rid -> {type, target, external, part}（part 为解析后的内部目标）。"""
    out = {}
    for r in _parse_rels_bytes(files.get(_rels_name(part))):
        out[r["id"]] = {
            "type": _rel_suffix(r["type"]),
            "target": r["target"],
            "external": r["external"],
            "part": None if r["external"] else _resolve_target(part, r["target"]),
        }
    return out


def _row(name, ok, total):
    """核对表行：name 项，total 项中 ok 项一致。"""
    return {"name": name, "ok": int(ok), "total": int(total)}


def _docx_inspect_parts(files, main_part):
    root = etree.fromstring(files[main_part])
    body = root.find("{%s}body" % W_NS)
    if body is None:
        raise OoxmlError("不是有效的 Word 文档：缺少正文部件（w:body）。")
    blocks, sect_pr = [], None
    for ch in list(body):
        if not isinstance(ch.tag, str):
            continue
        if ch.tag == "{%s}sectPr" % W_NS:
            sect_pr = ch
        else:
            blocks.append(ch)
    return root, blocks, sect_pr


def _docx_block_kind(el):
    if el.tag == "{%s}p" % W_NS:
        return "p"
    if el.tag == "{%s}tbl" % W_NS:
        return "tbl"
    return "other"


def _docx_block_text(block_el):
    return "".join((t.text or "") for t in block_el.iter("{%s}t" % W_NS))


def _docx_block_images(block_el):
    """该块内的图片引用计数（DrawingML a:blip + VML imagedata）。"""
    n = 0
    for node in block_el.iter():
        if node.tag == "{%s}blip" % A_NS or node.tag == "{%s}imagedata" % VML_NS:
            n += 1
    return n


def _docx_block_sectpr(block_el):
    """若该块是带分节符（pPr/sectPr）的段落，返回其 sectPr；否则 None。"""
    if block_el.tag != "{%s}p" % W_NS:
        return None
    ppr = block_el.find("{%s}pPr" % W_NS)
    if ppr is None:
        return None
    return ppr.find("{%s}sectPr" % W_NS)


def _docx_section_table(blocks, final_sect_pr):
    """分节表：[(该节结束的块下标（不含）, 该节 sectPr)]；最后一节以正文末尾 sectPr 结束。"""
    secs = []
    for i, b in enumerate(blocks):
        sp = _docx_block_sectpr(b)
        if sp is not None:
            secs.append((i + 1, sp))
    secs.append((len(blocks), final_sect_pr))
    return secs


def _docx_governing_sect(secs, idx):
    """块 idx 所属分节的 sectPr（该节结束下标 > idx 的第一个）。"""
    for end, sp in secs:
        if idx < end:
            return sp
    return None


def _docx_table_cells(tbl):
    """表格内容签名：每个单元格 (文本, gridSpan, vMerge)。"""
    cells = []
    for tr in tbl.findall("{%s}tr" % W_NS):
        for tc in tr.findall("{%s}tc" % W_NS):
            txt = "".join((t.text or "") for t in tc.iter("{%s}t" % W_NS))
            span, vm = "1", ""
            pr = tc.find("{%s}tcPr" % W_NS)
            if pr is not None:
                gs = pr.find("{%s}gridSpan" % W_NS)
                if gs is not None:
                    span = gs.get("{%s}val" % W_NS) or "1"
                vmg = pr.find("{%s}vMerge" % W_NS)
                if vmg is not None:
                    vm = vmg.get("{%s}val" % W_NS) or "continue"
            cells.append((txt, span, vm))
    return cells


def _docx_styles_names(files, main_part):
    """styleId → 样式名（styles.xml）。"""
    idx = _rels_index(files, main_part)
    for info in idx.values():
        if info["type"] == "styles" and info["part"] in files:
            try:
                root = etree.fromstring(files[info["part"]])
            except Exception:
                return {}
            names = {}
            for st in root.findall("{%s}style" % W_NS):
                sid = st.get("{%s}styleId" % W_NS)
                nm = st.find("{%s}name" % W_NS)
                if sid:
                    names[sid] = nm.get("{%s}val" % W_NS) if nm is not None else None
            return names
    return {}


def _docx_sect_props(sect_el, rel_index, files):
    """把 sectPr 归约为可比较的属性字典（页面尺寸/页边距/页码设置/分栏/页眉页脚引用（解析为部件名+哈希））。"""
    if sect_el is None:
        return None
    W = "{%s}" % W_NS

    def attrs(el):
        return tuple(sorted((k.split("}")[-1], v) for k, v in el.attrib.items()))

    out = {}
    pg = sect_el.find(W + "pgSz")
    out["pgSz"] = attrs(pg) if pg is not None else None
    mar = sect_el.find(W + "pgMar")
    out["pgMar"] = attrs(mar) if mar is not None else None
    pnt = sect_el.find(W + "pgNumType")
    out["pgNumType"] = attrs(pnt) if pnt is not None else None
    out["titlePg"] = sect_el.find(W + "titlePg") is not None
    cols = sect_el.find(W + "cols")
    out["cols"] = attrs(cols) if cols is not None else None
    ty = sect_el.find(W + "type")
    out["type"] = ty.get(W + "val") if ty is not None else None
    hf = []
    for tag in ("headerReference", "footerReference"):
        for el in sect_el.findall(W + tag):
            rid = el.get("{%s}id" % REL_NS)
            info = rel_index.get(rid)
            if info and not info["external"] and info["part"] in files:
                h = hashlib.sha256(files[info["part"]]).hexdigest()[:16]
                hf.append((tag, el.get(W + "type") or "default", info["part"], h))
            else:
                hf.append((tag, el.get(W + "type") or "default", str(rid), None))
    out["hf"] = tuple(sorted(hf))
    return out


def _docx_block_sig(block_el, rel_index, files, style_names):
    """单块的完整签名：文本 / 样式 / 编号 / 表格单元格 / 图片哈希 / 超链接目标。"""
    W = "{%s}" % W_NS
    kind = _docx_block_kind(block_el)
    sig = {"kind": kind, "text": _docx_block_text(block_el)}
    if kind == "p":
        sid, num = None, None
        ppr = block_el.find(W + "pPr")
        if ppr is not None:
            ps = ppr.find(W + "pStyle")
            if ps is not None:
                sid = ps.get(W + "val")
            npr = ppr.find(W + "numPr")
            if npr is not None:
                nid = npr.find(W + "numId")
                il = npr.find(W + "ilvl")
                num = (nid.get(W + "val") if nid is not None else None,
                       il.get(W + "val") if il is not None else None)
        sig["style"] = sid
        sig["style_name"] = style_names.get(sid) if sid else None
        sig["num"] = num
    elif kind == "tbl":
        sid = None
        pr = block_el.find(W + "tblPr")
        if pr is not None:
            ts = pr.find(W + "tblStyle")
            if ts is not None:
                sid = ts.get(W + "val")
        sig["style"] = sid
        sig["style_name"] = style_names.get(sid) if sid else None
        sig["cells"] = _docx_table_cells(block_el)
    imgs = []
    links = set()
    for node in block_el.iter():
        tag = node.tag if isinstance(node.tag, str) else ""
        if tag == "{%s}blip" % A_NS or tag == "{%s}imagedata" % VML_NS:
            rid = (node.get("{%s}embed" % REL_NS) or node.get("{%s}link" % REL_NS)
                   or node.get("{%s}id" % REL_NS))
            if rid:
                info = rel_index.get(rid)
                if info is None:
                    imgs.append("?missing:" + rid)
                elif info["external"]:
                    imgs.append("EXT:" + info["target"])
                else:
                    data = files.get(info["part"])
                    imgs.append(hashlib.sha256(data).hexdigest() if data is not None else "?missing-part")
        if tag == W + "hyperlink" or tag.endswith("}hlinkClick"):
            rid = node.get("{%s}id" % REL_NS)
            if rid and rid in rel_index:
                info = rel_index[rid]
                links.add(info["target"] if info["external"] else (info["part"] or ""))
    sig["images"] = tuple(imgs)
    sig["links"] = tuple(sorted(links))
    return sig


def _docx_doc_fp(files, main_part):
    """解析一个 docx 包，产出逐块签名 + 每块所属分节的属性 + 页眉页脚部件哈希。"""
    root, blocks, final_sect = _docx_inspect_parts(files, main_part)
    rel_index = _rels_index(files, main_part)
    style_names = _docx_styles_names(files, main_part)
    sigs = [_docx_block_sig(b, rel_index, files, style_names) for b in blocks]
    secs = _docx_section_table(blocks, final_sect)
    sect_props = [_docx_sect_props(_docx_governing_sect(secs, i), rel_index, files)
                  for i in range(len(blocks))]
    hf = {}
    for info in rel_index.values():
        if info["type"] in ("header", "footer") and info["part"] in files:
            hf[info["part"]] = hashlib.sha256(files[info["part"]]).hexdigest()
    return {"sigs": sigs, "sect_props": sect_props, "hf": hf, "n_blocks": len(blocks)}


def _docx_orig_fingerprint(files, main_part):
    fp = _docx_doc_fp(files, main_part)
    fp["main_part"] = main_part
    return fp

def _pptx_inspect_parts(files, main_part):
    root = etree.fromstring(files[main_part])
    sld_lst = root.find("{%s}sldIdLst" % P_NS)
    slides = []
    if sld_lst is not None:
        for el in sld_lst.findall("{%s}sldId" % P_NS):
            slides.append({
                "rid": el.get("{%s}id" % REL_NS),
                "id": el.get("id"),
            })
    return root, sld_lst, slides


def _xlsx_inspect_parts(pkg, main_part):
    root = etree.fromstring(pkg.files[main_part])
    sheets_el = root.find("{%s}sheets" % S_NS)
    if sheets_el is None:
        raise OoxmlError("不是有效的 Excel 工作簿：缺少工作表列表（sheets）。")
    rels = {r["id"]: r for r in pkg.rels_of(main_part)}
    sheets = []
    for sh in sheets_el.findall("{%s}sheet" % S_NS):
        rid = sh.get("{%s}id" % REL_NS)
        rel = rels.get(rid)
        part = _resolve_target(main_part, rel["target"]) if (rel and not rel["external"]) else None
        sheets.append({
            "name": sh.get("name") or "",
            "rid": rid,
            "state": sh.get("state") or "visible",
            "part": part,
        })
    return root, sheets


def inspect_office(path):
    """
    读取 Office 文档（docx/pptx/xlsx）基本信息。
    返回 dict: ext, kind, type_name, size, units, unit_desc
    出错抛 OoxmlError（中文消息）。
    """
    kind, ext = ext_kind(path)
    if kind is None:
        msg = unsupported_message(path)
        raise OoxmlError(msg or "不支持的文件类型。")
    size = os.path.getsize(path)
    pkg = Package(path)
    main_part = pkg.main_part()

    if kind == "docx":
        root = etree.fromstring(pkg.files.get(main_part, b""))
        _r, blocks, _s = _docx_inspect_parts(pkg.files, main_part)
        total = len(blocks)
        paras = sum(1 for b in blocks if _docx_block_kind(b) == "p")
        tbls = sum(1 for b in blocks if _docx_block_kind(b) == "tbl")
        others = total - paras - tbls
        desc = "段落 {} 段、表格 {} 张".format(paras, tbls)
        if others:
            desc += "、其他块 {} 个".format(others)
        desc += "（共 {} 个内容块）".format(total)
        return {"ext": ext, "kind": kind, "type_name": EXT_INFO[ext]["name"], "size": size,
                "units": total, "unit_desc": desc, "unit_word": "个内容块",
                "lossless_level": lossless_info(kind)[0], "lossless_note": lossless_info(kind)[1]}

    if kind == "pptx":
        _root, _lst, slides = _pptx_inspect_parts(pkg.files, main_part)
        total = len(slides)
        return {"ext": ext, "kind": kind, "type_name": EXT_INFO[ext]["name"], "size": size,
                "units": total, "unit_desc": "幻灯片 {} 张".format(total), "unit_word": "张幻灯片",
                "lossless_level": lossless_info(kind)[0], "lossless_note": lossless_info(kind)[1]}

    if kind == "xlsx":
        _root, sheets = _xlsx_inspect_parts(pkg, main_part)
        total = len(sheets)
        hidden = sum(1 for s in sheets if s["state"] != "visible")
        desc = "工作表 {} 张".format(total)
        if hidden:
            desc += "（其中隐藏 {} 张）".format(hidden)
        return {"ext": ext, "kind": kind, "type_name": EXT_INFO[ext]["name"], "size": size,
                "units": total, "unit_desc": desc, "unit_word": "张工作表",
                "lossless_level": lossless_info(kind)[0], "lossless_note": lossless_info(kind)[1]}

    raise OoxmlError("不支持的文件类型。")


# ----------------------------------------------------------------------------
# 通用拆分执行器（贪心装箱 + 写出 + 回调）
# ----------------------------------------------------------------------------

def _plan_units_ooxml(total, src_size, limit_bytes, build_fn, oversize_msg_fn,
                      on_log=None, cancel_event=None):
    """
    贪心装箱：每卷放入尽量多（最长可行前缀）的连续单元，以实际生成字节数为准。
    build_fn(start, end) -> bytes
    返回 plan: [{part,start,end,size,bytes,oversize}]
    """
    def log(m):
        if on_log:
            on_log(m)

    def check_cancel():
        if cancel_event is not None and cancel_event.is_set():
            raise OoxmlCancelled()

    avg = max(1.0, src_size / max(1, total))
    plan = []
    start = 0
    part = 1
    while start < total:
        check_cancel()
        cache = {}

        def get(end):
            if end not in cache:
                cache[end] = build_fn(start, end)
            return cache[end]

        guess = max(1, min(total - start, int((limit_bytes * 0.97) // avg)))
        end = start + guess
        data = get(end)
        size = len(data)
        if size > limit_bytes:
            lo, hi = start + 1, end
            best = None
            while lo <= hi:
                mid = (lo + hi) // 2
                d = get(mid)
                if len(d) <= limit_bytes:
                    best = (mid, d)
                    lo = mid + 1
                else:
                    hi = mid - 1
            if best is None:
                end = start + 1
                data = get(end)
                size = len(data)
                oversize = True
            else:
                end, data = best
                size = len(data)
                oversize = False
        else:
            lo, hi = end + 1, total
            best = (end, data)
            while lo <= hi:
                mid = (lo + hi) // 2
                d = get(mid)
                if len(d) <= limit_bytes:
                    best = (mid, d)
                    lo = mid + 1
                else:
                    hi = mid - 1
            end, data = best
            size = len(data)
            while end < total:
                d2 = get(end + 1)
                if len(d2) <= limit_bytes:
                    end += 1
                    data = d2
                    size = len(d2)
                else:
                    break
            oversize = size > limit_bytes
        if oversize:
            log("    ⚠ {}，按规则单独成卷。".format(
                oversize_msg_fn(start, end, size, limit_bytes)))
        plan.append({"part": part, "start": start, "end": end, "size": size,
                     "bytes": data, "oversize": oversize})
        cache.clear()
        start = end
        part += 1
    return plan


# ----------------------------------------------------------------------------
# DOCX：按正文块切分
# ----------------------------------------------------------------------------

def _split_docx(pkg, main_part, out_dir, base, ext, limit_bytes, on_log, on_progress,
                cancel_event):
    files = pkg.files
    if main_part not in files:
        raise OoxmlError("不是有效的 Word 文档：缺少主文档部件。")
    doc_root, blocks, sect_pr = _docx_inspect_parts(files, main_part)
    total = len(blocks)
    if total == 0:
        raise OoxmlError("该 Word 文档正文为空（没有任何段落或表格），无法分割。")
    paras = sum(1 for b in blocks if _docx_block_kind(b) == "p")
    tbls = sum(1 for b in blocks if _docx_block_kind(b) == "tbl")
    others = total - paras - tbls
    unit_word = "个内容块"
    secs = _docx_section_table(blocks, sect_pr)
    n_sections = len(secs)

    def log(m):
        if on_log:
            on_log(m)

    log(" 文件类型：{}；单元数：段落 {} 段、表格 {} 张{}（共 {} 个内容块）；分节 {} 个。".format(
        EXT_INFO[ext]["name"], paras, tbls,
        "、其他块 {} 个".format(others) if others else "", total, n_sections))
    log(" 说明：Word 无固定分页，无法保证逐像素版面一致；已保留全部分页符/分节符、页面设置与页眉页脚"
        "（sectPr），切点处按该块原分节属性收尾（等效于在切点插入「分节符（下一页）」），"
        "各卷首尾页眉页脚、页码域保持原样；分页位置/页码仍可能因重排而变。")

    def build(start, end):
        root = copy.deepcopy(doc_root)
        body = root.find("{%s}body" % W_NS)
        for ch in list(body):
            body.remove(ch)
        kept_els = []
        for i in range(start, end):
            el = copy.deepcopy(blocks[i])
            body.append(el)
            kept_els.append(el)
        # 末尾 sectPr：文档结尾 → 原文档末尾 sectPr；
        #             恰好切在原分节符段落后 → 沿用该块自己的 sectPr；
        #             切断在节中间 → 用该块所属分节的原 sectPr（页面尺寸/页边距/页眉页脚引用/页码设置原样）
        if end == total:
            trailing = copy.deepcopy(sect_pr)
        elif _docx_block_sectpr(blocks[end - 1]) is not None:
            trailing = copy.deepcopy(_docx_block_sectpr(blocks[end - 1]))
        else:
            trailing = copy.deepcopy(_docx_governing_sect(secs, end - 1))
        if trailing is not None:
            body.append(trailing)
            kept_els.append(trailing)
        refs = _xml_ref_ids(kept_els)

        def keep_rel(part, rel):
            if part != main_part:
                return True
            suf = _rel_suffix(rel["type"])
            if suf in DOC_STRUCT_REL:
                return True
            return rel["id"] in refs

        modified = {main_part: _xml_bytes(root)}
        final_files, order = _assemble_package(pkg, modified, keep_rel)
        probs = validate_package(final_files)
        if probs:
            raise OoxmlError("内部校验失败（切分包结构不一致）：\n" + "\n".join(probs[:5]))
        return _zip_bytes(order, final_files)

    def range_text(start, end):
        if end - start == 1:
            return "第 {} 个内容块".format(start + 1)
        return "第 {}–{} 个内容块".format(start + 1, end)

    def oversize_msg(start, end, size, limit):
        k = _docx_block_kind(blocks[start])
        kind_cn = {"p": "段落", "tbl": "表格"}.get(k, "内容块")
        return "第 {} 个单元（{}）大小 {} 已超过上限 {}".format(
            start + 1, kind_cn, _hbytes_short(size), _hbytes_short(limit))

    plan = _plan_units_ooxml(total, os.path.getsize(pkg.path), limit_bytes, build,
                             oversize_msg, on_log=on_log, cancel_event=cancel_event)
    return _finish_ooxml_split(
        kind="docx", pkg=pkg, main_part=main_part, plan=plan, total=total,
        out_dir=out_dir, base=base, ext=ext, limit_bytes=limit_bytes,
        range_text_fn=range_text, unit_word=unit_word,
        unit_text_fn=lambda s, e: "段落 {} 段、表格 {} 张".format(
            sum(1 for i in range(s, e) if _docx_block_kind(blocks[i]) == "p"),
            sum(1 for i in range(s, e) if _docx_block_kind(blocks[i]) == "tbl")),
        family_label="Word 文档", verify_fn=_verify_docx_part, on_log=on_log,
        on_progress=on_progress, cancel_event=cancel_event,
        notes=["Word 无固定分页，无法保证逐像素版面一致：版面可能重排（分页位置/页码可能变化），"
               "但文字、样式、编号、表格、图片、页眉页脚、页面设置逐项核对无损。",
               "切点处按原分节属性收尾（等效「分节符：下一页」），各卷首尾页眉页脚与页码域保持原样。"])


def _verify_docx_part(src, part_path, expected_start, expected_end, orig_fp):
    """读回单卷并与原件逐块比对（python-docx 打开 + 文本/样式/编号/表格/图片哈希/超链接/sectPr/页眉页脚）。"""
    problems = []
    info = {"pages": 0, "table": []}
    try:
        import docx
        d = docx.Document(part_path)
        _ = len(d.paragraphs)
    except Exception as exc:
        problems.append("python-docx 打开失败：{}".format(exc))
    files = None
    try:
        with zipfile.ZipFile(part_path) as z:
            files = {n: z.read(n) for n in z.namelist()}
    except Exception as exc:
        problems.append("无法解析切分后的文档包：{}".format(exc))
        return info, problems
    try:
        fp = _docx_doc_fp(files, orig_fp.get("main_part") or "word/document.xml")
    except Exception as exc:
        problems.append("无法解析切分后的文档结构：{}".format(exc))
        return info, problems
    probs = validate_package(files)
    if probs:
        problems.extend(probs[:5])
    n = fp["n_blocks"]
    info["pages"] = n
    if n != (expected_end - expected_start):
        problems.append("内容块数量不符：期望 {}，实际 {}".format(expected_end - expected_start, n))
        return info, problems

    t_ok = t_tot = 0
    s_ok = s_tot = 0
    num_ok = num_tot = 0
    c_ok = c_tot = 0
    i_ok = i_tot = 0
    l_ok = l_tot = 0
    sec_ok = sec_tot = 0
    detail = []

    for j in range(n):
        i = expected_start + j
        a = orig_fp["sigs"][i]
        b = fp["sigs"][j]
        t_tot += 1
        if a["text"] == b["text"]:
            t_ok += 1
        elif len(detail) < 6:
            detail.append("第 {} 块文本不一致".format(i + 1))
        s_tot += 1
        if a.get("style") == b.get("style") and a.get("style_name") == b.get("style_name"):
            s_ok += 1
        elif len(detail) < 6:
            detail.append("第 {} 块样式不一致".format(i + 1))
        if a["kind"] == "p":
            if a.get("num") is not None or b.get("num") is not None:
                num_tot += 1
                if a.get("num") == b.get("num"):
                    num_ok += 1
                elif len(detail) < 6:
                    detail.append("第 {} 块编号不一致".format(i + 1))
        if a["kind"] == "tbl":
            ca = a.get("cells", [])
            cb = b.get("cells", [])
            c_tot += len(ca)
            if len(ca) == len(cb):
                c_ok += sum(1 for x, y in zip(ca, cb) if x == y)
            if len(ca) != len(cb) or any(x != y for x, y in zip(ca, cb)):
                if len(detail) < 6:
                    detail.append("第 {} 块表格内容不一致".format(i + 1))
        ia, ib = a.get("images", ()), b.get("images", ())
        i_tot += len(ia)
        if len(ia) == len(ib):
            i_ok += sum(1 for x, y in zip(ia, ib) if x == y)
        elif len(detail) < 6:
            detail.append("第 {} 块图片数量不一致".format(i + 1))
        la, lb = a.get("links", ()), b.get("links", ())
        l_tot += len(la)
        if la == lb:
            l_ok += len(la)
        elif len(detail) < 6:
            detail.append("第 {} 块超链接目标不一致".format(i + 1))
        sec_tot += 1
        if orig_fp["sect_props"][i] == fp["sect_props"][j]:
            sec_ok += 1
        elif len(detail) < 6:
            detail.append("第 {} 块所属分节属性（页面设置/页眉页脚引用/页码设置）不一致".format(i + 1))

    hf_ok = hf_tot = 0
    for name, h in fp["hf"].items():
        hf_tot += 1
        if orig_fp["hf"].get(name) == h:
            hf_ok += 1
        elif len(detail) < 6:
            detail.append("页眉页脚部件 {} 哈希不一致".format(name))

    info["table"] = [
        _row("块文本（段落/表格）", t_ok, t_tot),
        _row("样式名（段落/表格）", s_ok, s_tot),
        _row("编号（numId/ilvl）", num_ok, num_tot),
        _row("表格单元格（文本/合并）", c_ok, c_tot),
        _row("图片哈希（SHA-256）", i_ok, i_tot),
        _row("超链接目标", l_ok, l_tot),
        _row("页面设置与页眉页脚引用（sectPr）", sec_ok, sec_tot),
        _row("页眉页脚部件哈希", hf_ok, hf_tot),
        _row("包结构一致性", 0 if probs else 1, 1),
        _row("python-docx 可重新打开", 0 if any("打开失败" in x for x in problems) else 1, 1),
    ]
    for r in info["table"]:
        if r["total"] > 0 and r["ok"] < r["total"]:
            problems.append("{} 不一致（{}/{}）".format(r["name"], r["ok"], r["total"]))
    if detail:
        problems.extend(detail)
    return info, problems


# ----------------------------------------------------------------------------
# PPTX：按幻灯片切分
# ----------------------------------------------------------------------------

def _split_pptx(pkg, main_part, out_dir, base, ext, limit_bytes, on_log, on_progress,
                cancel_event):
    files = pkg.files
    if main_part not in files:
        raise OoxmlError("不是有效的 PPT 文档：缺少演示文稿主部件。")
    pres_root, sld_lst, slides = _pptx_inspect_parts(files, main_part)
    total = len(slides)
    if total == 0:
        raise OoxmlError("该 PPT 没有任何幻灯片，无法分割。")
    unit_word = "张幻灯片"

    def log(m):
        if on_log:
            on_log(m)

    log(" 文件类型：{}；单元数：幻灯片 {} 张。".format(EXT_INFO[ext]["name"], total))

    def build(start, end):
        root = copy.deepcopy(pres_root)
        lst = root.find("{%s}sldIdLst" % P_NS)
        if lst is None:
            raise OoxmlError("PPT 结构异常：缺少幻灯片列表。")
        kept_ids = set()
        kept_rids = set()
        idx = 0
        for el in list(lst.findall("{%s}sldId" % P_NS)):
            if start <= idx < end:
                kept_ids.add(el.get("id"))
                kept_rids.add(el.get("{%s}id" % REL_NS))
            else:
                lst.remove(el)
            idx += 1
        # 分节（PowerPoint 2010+ 的 p14:sectionLst）中的幻灯片引用需要同步裁剪
        for sec in list(root.iter("{%s}section" % P14_NS)):
            s_lst = sec.find("{%s}sldIdLst" % P14_NS)
            if s_lst is None:
                continue
            for sid in list(s_lst):
                if sid.get("id") not in kept_ids:
                    s_lst.remove(sid)
            if len(s_lst) == 0:
                parent = sec.getparent()
                if parent is not None:
                    parent.remove(sec)
        # 自定义放映（custShowLst）中的幻灯片引用同步裁剪
        cs_lst = root.find("{%s}custShowLst" % P_NS)
        if cs_lst is not None:
            for cs in list(cs_lst.findall("{%s}custShow" % P_NS)):
                sl = cs.find("{%s}sldLst" % P_NS)
                if sl is not None:
                    for s in list(sl.findall("{%s}sld" % P_NS)):
                        if s.get("{%s}id" % REL_NS) not in kept_rids:
                            sl.remove(s)
                    if len(sl) == 0:
                        cs_lst.remove(cs)
            if len(cs_lst) == 0:
                root.remove(cs_lst)

        refs = _xml_ref_ids([root])

        def keep_rel(part, rel):
            if part != main_part:
                return True
            suf = _rel_suffix(rel["type"])
            if suf in PPT_STRUCT_REL:
                return True
            return rel["id"] in refs

        modified = {main_part: _xml_bytes(root)}
        final_files, order = _assemble_package(pkg, modified, keep_rel)
        probs = validate_package(final_files)
        if probs:
            raise OoxmlError("内部校验失败（切分包结构不一致）：\n" + "\n".join(probs[:5]))
        return _zip_bytes(order, final_files)

    def range_text(start, end):
        if end - start == 1:
            return "第 {} 张幻灯片".format(start + 1)
        return "第 {}–{} 张幻灯片".format(start + 1, end)

    def oversize_msg(start, end, size, limit):
        return "第 {} 张幻灯片大小 {} 已超过上限 {}".format(
            start + 1, _hbytes_short(size), _hbytes_short(limit))

    plan = _plan_units_ooxml(total, os.path.getsize(pkg.path), limit_bytes, build,
                             oversize_msg, on_log=on_log, cancel_event=cancel_event)
    return _finish_ooxml_split(
        kind="pptx", pkg=pkg, main_part=main_part, plan=plan, total=total,
        out_dir=out_dir, base=base, ext=ext, limit_bytes=limit_bytes,
        range_text_fn=range_text, unit_word=unit_word,
        unit_text_fn=lambda s, e: "幻灯片 {}-{}".format(s + 1, e),
        family_label="PowerPoint 演示文稿", verify_fn=_verify_pptx_part, on_log=on_log,
        on_progress=on_progress, cancel_event=cancel_event,
        notes=["PPT 按幻灯片无损切分：母版/版式/主题/备注/批注/超链接关系及所用图片、"
               "音视频、图表等部件随所属幻灯片保留。"])


def _pptx_slide_info_from_path(path):
    """用 python-pptx 提取每张幻灯片的文本与形状计数。
    返回 (texts, counts)：texts[i] = 形状/表格文本 + "\x1e" + 备注文本；
    counts[i] = (图片数, 表格数, 图表数, 组合形状数, 音视频/媒体数)。"""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    prs = Presentation(path)
    texts = []
    counts = []
    for slide in prs.slides:
        parts = []
        cnt = {"pic": 0, "tbl": 0, "chart": 0, "grp": 0, "media": 0}

        def walk(shapes):
            for sh in shapes:
                st = None
                try:
                    st = sh.shape_type
                except Exception:
                    st = None
                if st == MSO_SHAPE_TYPE.GROUP:
                    cnt["grp"] += 1
                    try:
                        walk(sh.shapes)
                    except Exception:
                        pass
                    continue
                if st == MSO_SHAPE_TYPE.PICTURE or st == MSO_SHAPE_TYPE.LINKED_PICTURE:
                    cnt["pic"] += 1
                if st == MSO_SHAPE_TYPE.MEDIA:
                    cnt["media"] += 1
                try:
                    if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                        parts.append(sh.text_frame.text)
                except Exception:
                    pass
                try:
                    if getattr(sh, "has_table", False) and sh.has_table:
                        cnt["tbl"] += 1
                        for row in sh.table.rows:
                            for cell in row.cells:
                                parts.append(cell.text)
                except Exception:
                    pass
                try:
                    if getattr(sh, "has_chart", False) and sh.has_chart:
                        cnt["chart"] += 1
                except Exception:
                    pass

        walk(slide.shapes)
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            notes = ""
        texts.append("\x1f".join(parts) + "\x1e" + notes)
        counts.append((cnt["pic"], cnt["tbl"], cnt["chart"], cnt["grp"], cnt["media"]))
    return texts, counts


def _pptx_fingerprints_from_path(path):
    return _pptx_slide_info_from_path(path)


def _pptx_slide_parts(files, main_part):
    """按 sldIdLst 顺序返回幻灯片部件名列表。"""
    rel_index = _rels_index(files, main_part)
    _root, _lst, slides = _pptx_inspect_parts(files, main_part)
    parts = []
    for sl in slides:
        info = rel_index.get(sl["rid"])
        parts.append(info["part"] if info else None)
    return parts


def _pptx_slide_sig(files, slide_part):
    """一张幻灯片的完整内容签名（元素结构/文本/表格/图片哈希/图表/备注/批注/超链接/母版版式映射）。"""
    P_ = "{%s}" % P_NS
    A_ = "{%s}" % A_NS
    data = files.get(slide_part) if slide_part else None
    if not data:
        return None
    root = etree.fromstring(data)
    rel_index = _rels_index(files, slide_part)

    counts = {}
    sp_tree = root.find(P_ + "cSld/" + P_ + "spTree")
    if sp_tree is not None:
        for ch in sp_tree:
            if not isinstance(ch.tag, str):
                continue
            ln = etree.QName(ch).localname
            if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            counts[ln] = counts.get(ln, 0) + 1

    texts = [t.text or "" for t in root.iter(A_ + "t")]
    tables = []
    for tb in root.iter(A_ + "tbl"):
        cells = []
        for tr in tb.iter(A_ + "tr"):
            for tc in tr.iter(A_ + "tc"):
                cells.append("".join((t.text or "") for t in tc.iter(A_ + "t")))
        tables.append(tuple(cells))

    images = []
    for blip in root.iter(A_ + "blip"):
        rid = blip.get("{%s}embed" % REL_NS) or blip.get("{%s}link" % REL_NS)
        info = rel_index.get(rid) if rid else None
        if info is None:
            images.append("?missing:" + str(rid))
        elif info["external"]:
            images.append("EXT:" + info["target"])
        else:
            d = files.get(info["part"])
            images.append(hashlib.sha256(d).hexdigest() if d is not None else "?missing-part")

    charts = []
    notes = None
    comments = []
    layout = None
    for info in rel_index.values():
        t = info["type"]
        if t == "chart" and info["part"] in files:
            charts.append(hashlib.sha256(files[info["part"]]).hexdigest()[:16])
        elif t == "notesSlide" and info["part"] in files:
            try:
                nr = etree.fromstring(files[info["part"]])
                notes = "\x1f".join((t_.text or "") for t_ in nr.iter(A_ + "t"))
            except Exception:
                notes = "?"
        elif t == "comments" and info["part"] in files:
            comments.append(hashlib.sha256(files[info["part"]]).hexdigest()[:16])
        elif t == "slideLayout" and info["part"] in files:
            lpart = info["part"]
            master = None
            for i2 in _rels_index(files, lpart).values():
                if i2["type"] == "slideMaster":
                    master = i2["part"]
                    break
            layout = (
                lpart, hashlib.sha256(files[lpart]).hexdigest()[:16],
                master, hashlib.sha256(files[master]).hexdigest()[:16] if master in files else None,
            )
    if notes is None:
        notes = ""

    links = []
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        if node.tag.endswith("}hlinkClick") or node.tag.endswith("}hlinkHover"):
            rid = node.get("{%s}id" % REL_NS)
            act = node.get("action") or ""
            if rid and rid in rel_index:
                info = rel_index[rid]
                links.append((info["type"], info["target"] if info["external"] else (info["part"] or ""), act))
            elif act:
                links.append(("action", act, act))

    return {
        "shapes": tuple(sorted(counts.items())),
        "text": "\x1f".join(texts),
        "tables": tuple(tables),
        "images": tuple(images),
        "charts": tuple(sorted(charts)),
        "notes": notes,
        "comments": tuple(sorted(comments)),
        "links": tuple(sorted(set(links))),
        "layout": layout,
    }


def _pptx_orig_fingerprint(files, main_part):
    parts = _pptx_slide_parts(files, main_part)
    return {"main_part": main_part, "slide_parts": parts,
            "sigs": [_pptx_slide_sig(files, p) for p in parts]}


def _verify_pptx_part(src, part_path, expected_start, expected_end, orig_fp):
    """读回单卷并与原件逐张幻灯片比对（python-pptx 打开 + 元素结构/文本/表格/图片哈希/图表/备注/批注/超链接/母版版式）。"""
    problems = []
    info = {"pages": 0, "table": []}
    open_ok = True
    try:
        from pptx import Presentation
        prs = Presentation(part_path)
        info["pages"] = len(prs.slides)
    except Exception as exc:
        open_ok = False
        problems.append("python-pptx 打开失败：{}".format(exc))
    try:
        with zipfile.ZipFile(part_path) as z:
            files = {n: z.read(n) for n in z.namelist()}
    except Exception as exc:
        problems.append("无法解析切分后的文档包：{}".format(exc))
        return info, problems
    probs = validate_package(files)
    if probs:
        problems.extend(probs[:5])
    main_part = orig_fp.get("main_part") or "ppt/presentation.xml"
    try:
        parts = _pptx_slide_parts(files, main_part)
        sigs = [_pptx_slide_sig(files, p) for p in parts]
    except Exception as exc:
        problems.append("无法解析切分后的幻灯片结构：{}".format(exc))
        return info, problems
    n = len(sigs)
    if n != (expected_end - expected_start):
        problems.append("幻灯片数量不符：期望 {}，实际 {}".format(expected_end - expected_start, n))
        return info, problems

    # 逐项计数（总项 = 幻灯片张数 / 具体元素个数）
    c = {k: [0, 0] for k in ("shapes", "text", "tables", "images", "charts", "notes",
                             "comments", "links", "layout")}
    detail = []
    for j, sg in enumerate(sigs):
        a = orig_fp["sigs"][expected_start + j]
        b = sg or {}
        c["shapes"][1] += 1
        c["shapes"][0] += 1 if a["shapes"] == b.get("shapes") else 0
        c["text"][1] += 1
        c["text"][0] += 1 if a["text"] == b.get("text") else 0
        c["tables"][1] += max(1, len(a["tables"]))
        c["tables"][0] += max(1, len(a["tables"])) if a["tables"] == b.get("tables") else 0
        for key in ("images", "charts", "comments", "links"):
            la, lb = a[key], b.get(key, ())
            c[key][1] += max(1, len(la))
            if la == lb:
                c[key][0] += max(1, len(la))
        c["notes"][1] += 1
        c["notes"][0] += 1 if a["notes"] == b.get("notes") else 0
        c["layout"][1] += 1
        c["layout"][0] += 1 if a["layout"] == b.get("layout") else 0
        bad = [k for k in c if a.get(k) != b.get(k)]
        if bad and len(detail) < 6:
            detail.append("第 {} 张幻灯片不一致：{}".format(expected_start + j + 1, "、".join(bad)))

    info["table"] = [
        _row("幻灯片元素结构（形状数与类型）", c["shapes"][0], c["shapes"][1]),
        _row("文本（含表格文字）", c["text"][0], c["text"][1]),
        _row("表格内容", c["tables"][0], c["tables"][1]),
        _row("图片哈希（SHA-256）", c["images"][0], c["images"][1]),
        _row("图表部件哈希", c["charts"][0], c["charts"][1]),
        _row("备注文本", c["notes"][0], c["notes"][1]),
        _row("批注部件哈希", c["comments"][0], c["comments"][1]),
        _row("超链接目标", c["links"][0], c["links"][1]),
        _row("母版/版式映射（含哈希）", c["layout"][0], c["layout"][1]),
        _row("包结构一致性", 0 if probs else 1, 1),
        _row("python-pptx 可重新打开", 1 if open_ok else 0, 1),
    ]
    for r in info["table"]:
        if r["total"] > 0 and r["ok"] < r["total"]:
            problems.append("{} 不一致（{}/{}）".format(r["name"], r["ok"], r["total"]))
    if detail:
        problems.extend(detail)
    return info, problems


# ----------------------------------------------------------------------------
# XLSX：按工作表切分
# ----------------------------------------------------------------------------

_SHEET_REF_RE = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_\\\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*))!")


_XLSX_STRUCT_AFTER_RE = re.compile(r"^[A-Za-z_\\\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*\[")
_EXT_IDX_RE = re.compile(r"\[\d+\]")


def _formula_sheet_refs(text):
    refs = set()
    if not text:
        return refs
    for m in _SHEET_REF_RE.finditer(text):
        name = m.group(1) or m.group(2) or ""
        if "[" in name or "]" in name:
            continue  # 外部工作簿引用
        name = name.replace("''", "'").strip()
        if name:
            refs.add(name)
    return refs


def _xlsx_rewrite_formula(text, missing_lower, ext_idx):
    """
    把引用「本卷没有的工作表」的公式改写为 Excel 外部工作簿引用语法：
       销售明细!C2+1    →  [1]销售明细!C2+1
       '销售 明细'!A1   →  '[1]销售 明细'!A1
       SUM(表2!B:B)     →  SUM([1]表2!B:B)
    返回 (新文本, 转换次数, [需人工确认原因…])。
    三维引用（Sheet1:Sheet3!A1）与结构化引用（表名[列]）不改写，标记为需人工确认。
    """
    out = []
    last = 0
    n = 0
    reasons = []
    for m in _SHEET_REF_RE.finditer(text):
        g1, g2 = m.group(1), m.group(2)
        raw_name = g1 if g1 is not None else g2
        if raw_name is None or "[" in raw_name or "]" in raw_name:
            continue
        plain = raw_name.replace("''", "'") if g1 is not None else raw_name
        if plain.lower() not in missing_lower:
            continue
        before = text[m.start() - 1] if m.start() > 0 else ""
        after = text[m.end():]
        if ":" in plain or before == ":":
            if "三维引用（跨多张工作表）" not in reasons:
                reasons.append("三维引用（跨多张工作表）")
            continue
        if _XLSX_STRUCT_AFTER_RE.match(after):
            if "结构化引用（表格名称）" not in reasons:
                reasons.append("结构化引用（表格名称）")
            continue
        if g1 is not None:
            new = "'[{}]{}'!".format(ext_idx, raw_name)
        else:
            new = "[{}]{}!".format(ext_idx, raw_name)
        out.append(text[last:m.start()])
        out.append(new)
        last = m.end()
        n += 1
    if n == 0:
        return text, 0, reasons
    out.append(text[last:])
    return "".join(out), n, reasons


def _xlsx_collect_formula_index(pkg, sheets):
    """预扫描每张工作表的公式引用（供跨表公式警告/外链化使用）。返回 per_sheet_refs。"""
    per_sheet = {}
    for i, s in enumerate(sheets):
        part = s["part"]
        if not part or part not in pkg.files:
            per_sheet[i] = []
            continue
        try:
            root = etree.fromstring(pkg.files[part])
        except Exception:
            per_sheet[i] = []
            continue
        if root.tag != "{%s}worksheet" % S_NS:
            per_sheet[i] = []
            continue
        items = []
        for c in root.iter("{%s}c" % S_NS):
            f = c.find("{%s}f" % S_NS)
            if f is None or not f.text:
                continue
            refs = _formula_sheet_refs(f.text)
            if refs:
                items.append((c.get("r") or "", f.text, refs))
        per_sheet[i] = items
    return per_sheet


def _xlsx_scan_formulas(files, sheets, start, end, missing_lower, ext_idx):
    """按单元范围扫描公式：返回 (converted, manual)。不改写任何内容。"""
    conv, manual = [], []
    for i in range(start, end):
        sh = sheets[i]
        part = sh["part"]
        if not part or part not in files:
            continue
        try:
            root = etree.fromstring(files[part])
        except Exception:
            continue
        if root.tag != "{%s}worksheet" % S_NS:
            continue
        for c in root.iter("{%s}c" % S_NS):
            f = c.find("{%s}f" % S_NS)
            if f is None or not f.text:
                continue
            nt, n, reasons = _xlsx_rewrite_formula(f.text, missing_lower, ext_idx)
            cell = c.get("r") or "?"
            if n:
                conv.append({"sheet": sh["name"], "cell": cell, "old": f.text, "new": nt})
            for rsn in reasons:
                manual.append({"sheet": sh["name"], "cell": cell, "formula": f.text, "reason": rsn})
    return conv, manual


def _xlsx_external_target(path):
    """原工作簿的 file:/// URI（externalLink 的 Target）。"""
    p = os.path.abspath(path).replace("\\", "/")
    if not p.startswith("/"):
        p = "/" + p  # C:/... → /C:/... → file:///C:/...
    return "file://" + quote(p, safe="/:")


def _xlsx_build_extlink_parts(ext_idx, sheet_names, target_uri):
    """生成 externalLink 部件（externalBook 列出原工作簿的全部工作表名，按原顺序）及其 rels。"""
    S_ = "{%s}" % S_NS
    ext_part = "xl/externalLinks/externalLink{}.xml".format(ext_idx)
    link_root = etree.Element(S_ + "externalLink", nsmap={None: S_NS})
    eb = etree.SubElement(link_root, S_ + "externalBook", nsmap={"r": REL_NS})
    eb.set("{%s}id" % REL_NS, "rId1")
    sn = etree.SubElement(eb, S_ + "sheetNames")
    for nm in sheet_names:
        e = etree.SubElement(sn, S_ + "sheetName")
        e.set("val", nm)
    rels_root = etree.Element("{%s}Relationships" % PKG_REL_NS, nsmap={None: PKG_REL_NS})
    rel = etree.SubElement(rels_root, "{%s}Relationship" % PKG_REL_NS)
    rel.set("Id", "rId1")
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath")
    rel.set("Target", target_uri)
    rel.set("TargetMode", "External")
    return ext_part, _xml_bytes(link_root), _xml_bytes(rels_root)


def _split_xlsx(pkg, main_part, out_dir, base, ext, limit_bytes, on_log, on_progress,
                cancel_event, xlsx_extlink=True):
    files = pkg.files
    if main_part not in files:
        raise OoxmlError("不是有效的 Excel 文件：缺少工作簿主部件。")
    wb_root, sheets = _xlsx_inspect_parts(pkg, main_part)
    total = len(sheets)
    if total == 0:
        raise OoxmlError("该 Excel 工作簿没有任何工作表，无法分割。")
    unit_word = "张工作表"

    def log(m):
        if on_log:
            on_log(m)

    hidden = sum(1 for s in sheets if s["state"] != "visible")
    log(" 文件类型：{}；单元数：工作表 {} 张{}。".format(
        EXT_INFO[ext]["name"], total, "（其中隐藏 {} 张）".format(hidden) if hidden else ""))
    if xlsx_extlink:
        log(" 跨表公式：已开启「保留跨表公式引用（生成外部链接）」——引用卷外工作表的公式将改写为 "
            "[1]表名! 外链语法并生成 externalLink 指向原文件（打开时请允许更新外部链接）。")
    else:
        log(" 跨表公式：已关闭「保留跨表公式引用」——跨表公式文本保持原样，引用卷外表时可能显示 #REF!。")

    wb_rels = {r["id"]: r for r in pkg.rels_of(main_part)}

    def rel_part(suffix):
        for r in wb_rels.values():
            if not r["external"] and _rel_suffix(r["type"]) == suffix:
                t = _resolve_target(main_part, r["target"])
                if t in files:
                    return t
        return None

    sst_part = rel_part("sharedStrings")
    styles_part = rel_part("styles")
    formula_index = _xlsx_collect_formula_index(pkg, sheets)

    _extrefs0 = wb_root.find("{%s}externalReferences" % S_NS)
    ext_idx = 1
    if _extrefs0 is not None:
        ext_idx = len(_extrefs0.findall("{%s}externalReference" % S_NS)) + 1
    ext_uri = _xlsx_external_target(pkg.path)
    all_sheet_names = [s["name"] for s in sheets]

    def build(start, end):
        kept = sheets[start:end]
        kept_names = [s["name"] for s in kept]
        kept_names_set = {n.lower() for n in kept_names}
        kept_rids = {s["rid"] for s in kept}
        rid_to_newidx = {s["rid"]: j for j, s in enumerate(kept)}
        removed_names = {s["name"].lower() for s in sheets} - kept_names_set

        modified = {}
        extra_files = {}
        extra_rels = {}

        # ---- 1) 解析本卷工作表 XML（提前：需先做跨表公式外链化）----
        sheet_roots = {}
        for s in kept:
            part = s["part"]
            if not part or part not in files:
                continue
            try:
                root = etree.fromstring(files[part])
            except Exception:
                continue
            if root.tag == "{%s}worksheet" % S_NS:
                sheet_roots[s["rid"]] = (part, root)

        # ---- 2) 收集共享字符串/样式引用 + 跨表公式外链化 ----
        used_sst = set()
        used_style = set()
        sst_ref_count = 0
        conv_n = 0
        for _rid, (_part, root) in sheet_roots.items():
            for c in root.iter("{%s}c" % S_NS):
                s_attr = c.get("s")
                if s_attr is not None:
                    try:
                        used_style.add(int(s_attr))
                    except Exception:
                        pass
                if c.get("t") == "s":
                    v = c.find("{%s}v" % S_NS)
                    if v is not None and v.text is not None:
                        try:
                            used_sst.add(int(v.text))
                            sst_ref_count += 1
                        except Exception:
                            pass
            for row in root.iter("{%s}row" % S_NS):
                if row.get("s") is not None:
                    try:
                        used_style.add(int(row.get("s")))
                    except Exception:
                        pass
            for col in root.iter("{%s}col" % S_NS):
                if col.get("style") is not None:
                    try:
                        used_style.add(int(col.get("style")))
                    except Exception:
                        pass
            if xlsx_extlink and removed_names:
                for c in root.iter("{%s}c" % S_NS):
                    f = c.find("{%s}f" % S_NS)
                    if f is None or not f.text:
                        continue
                    nt, n, _reasons = _xlsx_rewrite_formula(f.text, removed_names, ext_idx)
                    if n:
                        f.text = nt
                        conv_n += n

        # ---- 3) workbook.xml ----
        wb = copy.deepcopy(wb_root)
        sh_el = wb.find("{%s}sheets" % S_NS)
        for sh in list(sh_el.findall("{%s}sheet" % S_NS)):
            if sh.get("{%s}id" % REL_NS) not in kept_rids:
                sh_el.remove(sh)
        states = [s["state"] for s in kept]
        if all(st != "visible" for st in states):
            first = sh_el.findall("{%s}sheet" % S_NS)[0]
            if "state" in first.attrib:
                del first.attrib["state"]
        dn_parent = wb.find("{%s}definedNames" % S_NS)
        if dn_parent is not None:
            for dn in list(dn_parent.findall("{%s}definedName" % S_NS)):
                ls = dn.get("localSheetId")
                if ls is not None:
                    try:
                        li = int(ls)
                    except Exception:
                        dn_parent.remove(dn)
                        continue
                    if li < 0 or li >= len(sheets) or sheets[li]["rid"] not in rid_to_newidx:
                        dn_parent.remove(dn)
                        continue
                    dn.set("localSheetId", str(rid_to_newidx[sheets[li]["rid"]]))
            if len(dn_parent) == 0:
                wb.remove(dn_parent)
        calc = wb.find("{%s}calcPr" % S_NS)
        if calc is not None:
            calc.set("fullCalcOnLoad", "1")
        else:
            calc = etree.SubElement(wb, "{%s}calcPr" % S_NS)
            calc.set("fullCalcOnLoad", "1")

        # ---- 3b) 外部链接：externalLink 部件 + 工作簿 externalReferences + rel + Content_Types ----
        if conv_n > 0:
            ext_part, eb_bytes, erels_bytes = _xlsx_build_extlink_parts(ext_idx, all_sheet_names, ext_uri)
            extra_files[ext_part] = eb_bytes
            extra_rels[ext_part] = erels_bytes
            rname = _rels_name(main_part)
            rels_data = files.get(rname)
            rels_root = (etree.fromstring(rels_data) if rels_data else
                         etree.Element("{%s}Relationships" % PKG_REL_NS, nsmap={None: PKG_REL_NS}))
            used_ids = {e.get("Id") for e in rels_root}
            new_id = "rIdExt{}".format(ext_idx)
            while new_id in used_ids:
                new_id += "x"
            rel = etree.SubElement(rels_root, "{%s}Relationship" % PKG_REL_NS)
            rel.set("Id", new_id)
            rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink")
            rel.set("Target", "externalLinks/externalLink{}.xml".format(ext_idx))
            modified[rname] = _xml_bytes(rels_root)
            er = wb.find("{%s}externalReferences" % S_NS)
            if er is None:
                er = etree.Element("{%s}externalReferences" % S_NS, nsmap={"r": REL_NS})
                pos = 0
                for i, ch in enumerate(list(wb)):
                    if ch.tag in ("{%s}sheets" % S_NS, "{%s}functionGroups" % S_NS):
                        pos = i + 1
                wb.insert(pos, er)
            eref = etree.SubElement(er, "{%s}externalReference" % S_NS)
            eref.set("{%s}id" % REL_NS, new_id)
            ct_bytes = files.get("[Content_Types].xml")
            if ct_bytes:
                ct_root = etree.fromstring(ct_bytes)
                pname = "/" + ext_part
                if not any(ov.get("PartName") == pname for ov in ct_root if isinstance(ov.tag, str)):
                    ov = etree.SubElement(ct_root, "{%s}Override" % CT_NS)
                    ov.set("PartName", pname)
                    ov.set("ContentType",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml")
                    modified["[Content_Types].xml"] = _xml_bytes(ct_root)
        modified[main_part] = _xml_bytes(wb)

        # ---- 4) 裁剪共享字符串 ----
        old_to_new_sst = {}
        if sst_part and sst_part in files:
            try:
                sst_root = etree.fromstring(files[sst_part])
                si_list = sst_root.findall("{%s}si" % S_NS)
                ordered_old = sorted(i for i in used_sst if 0 <= i < len(si_list))
                new_sis = []
                for old in ordered_old:
                    old_to_new_sst[old] = len(new_sis)
                    new_sis.append(copy.deepcopy(si_list[old]))
                for si in list(si_list):
                    sst_root.remove(si)
                ext_el = sst_root.find("{%s}extLst" % S_NS)
                insert_at = list(sst_root).index(ext_el) if ext_el is not None else 0
                for k, si in enumerate(new_sis):
                    sst_root.insert(insert_at + k, si)
                sst_root.set("count", str(sst_ref_count))
                sst_root.set("uniqueCount", str(len(new_sis)))
                modified[sst_part] = _xml_bytes(sst_root)
            except Exception:
                old_to_new_sst = {}

        # ---- 5) 裁剪 cellXfs 样式 ----
        style_map = {}
        if styles_part and styles_part in files and used_style:
            try:
                st_root = etree.fromstring(files[styles_part])
                cell_xfs = st_root.find("{%s}cellXfs" % S_NS)
                if cell_xfs is not None:
                    xfs = cell_xfs.findall("{%s}xf" % S_NS)
                    valid = sorted(i for i in used_style if 0 <= i < len(xfs))
                    if xfs and 0 not in valid:
                        valid = [0] + valid  # 没有 s 属性的单元格默认用 0 号样式，必须保留
                    if valid:
                        style_map = {old: new for new, old in enumerate(valid)}
                        new_xfs = [copy.deepcopy(xfs[old]) for old in valid]
                        for xf in list(xfs):
                            cell_xfs.remove(xf)
                        for xf in new_xfs:
                            cell_xfs.append(xf)
                        cell_xfs.set("count", str(len(new_xfs)))
                        modified[styles_part] = _xml_bytes(st_root)
            except Exception:
                style_map = {}

        # ---- 6) 回写工作表 XML（共享字符串索引 / 样式索引）----
        for rid, (part, root) in sheet_roots.items():
            if old_to_new_sst:
                for c in root.iter("{%s}c" % S_NS):
                    if c.get("t") == "s":
                        v = c.find("{%s}v" % S_NS)
                        if v is not None and v.text:
                            try:
                                old = int(v.text)
                                if old in old_to_new_sst:
                                    v.text = str(old_to_new_sst[old])
                            except Exception:
                                pass
            if style_map:
                for c in root.iter("{%s}c" % S_NS):
                    s_attr = c.get("s")
                    if s_attr is not None:
                        try:
                            if int(s_attr) in style_map:
                                c.set("s", str(style_map[int(s_attr)]))
                        except Exception:
                            pass
                for row in root.iter("{%s}row" % S_NS):
                    s_attr = row.get("s")
                    if s_attr is not None:
                        try:
                            if int(s_attr) in style_map:
                                row.set("s", str(style_map[int(s_attr)]))
                        except Exception:
                            pass
                for col in root.iter("{%s}col" % S_NS):
                    s_attr = col.get("style")
                    if s_attr is not None:
                        try:
                            if int(s_attr) in style_map:
                                col.set("style", str(style_map[int(s_attr)]))
                        except Exception:
                            pass
            modified[part] = _xml_bytes(root)

        # ---- 7) 关系裁剪 ----
        refs = _xml_ref_ids([wb])

        def keep_rel(part, rel):
            if part != main_part:
                return True
            suf = _rel_suffix(rel["type"])
            if suf == "calcChain":
                return False
            if suf in XLSX_STRUCT_REL:
                return True
            return rel["id"] in refs

        final_files, order = _assemble_package(pkg, modified, keep_rel,
                                               extra_files=extra_files, extra_rels=extra_rels)
        probs = validate_package(final_files)
        if probs:
            raise OoxmlError("内部校验失败（切分包结构不一致）：\n" + "\n".join(probs[:5]))
        return _zip_bytes(order, final_files)

    def range_text(start, end):
        names = [s["name"] for s in sheets[start:end]]
        shown = "、".join(names[:6]) + ("…" if len(names) > 6 else "")
        if end - start == 1:
            return "第 {} 张工作表（{}）".format(start + 1, shown)
        return "第 {}–{} 张工作表（{}）".format(start + 1, end, shown)

    def oversize_msg(start, end, size, limit):
        return "第 {} 张工作表「{}」大小 {} 已超过上限 {}".format(
            start + 1, sheets[start]["name"], _hbytes_short(size), _hbytes_short(limit))

    plan = _plan_units_ooxml(total, os.path.getsize(pkg.path), limit_bytes, build,
                             oversize_msg, on_log=on_log, cancel_event=cancel_event)

    # ---- 按最终分卷分析跨表公式：外链化清单 / 需人工确认清单 / 警告 ----
    xlsx_ext = {"enabled": bool(xlsx_extlink), "ext_idx": ext_idx, "uri": ext_uri, "parts": {}}
    warnings = []
    for p in plan:
        kept_states = [sheets[i]["state"] for i in range(p["start"], p["end"])]
        if all(st != "visible" for st in kept_states):
            warnings.append(
                "第 {} 卷：本卷只包含隐藏工作表，已将第一张工作表「{}」设为可见以便正常打开（其余隐藏状态保持）。".format(
                    p["part"], sheets[p["start"]]["name"]))
    for p in plan:
        kept_names_l = {sheets[i]["name"].lower() for i in range(p["start"], p["end"])}
        removed_l = {x["name"].lower() for x in sheets} - kept_names_l
        if xlsx_extlink:
            conv, manual = _xlsx_scan_formulas(files, sheets, p["start"], p["end"], removed_l, ext_idx)
        else:
            conv, manual = [], []
            for i in range(p["start"], p["end"]):
                for cell, formula, refs in formula_index.get(i, []):
                    miss = sorted({r for r in refs if r.lower() in removed_l and r.lower() not in kept_names_l})
                    if miss:
                        warnings.append(
                            "第 {} 卷：工作表「{}」单元格 {} 的公式引用了本卷没有的工作表「{}」"
                            "（未生成外部链接，打开后该处可能显示 #REF!）：{}".format(
                                p["part"], sheets[i]["name"], cell or "?", "、".join(miss), formula[:80]))
        xlsx_ext["parts"][p["part"]] = {"conv": conv, "manual": manual}
        for m in manual:
            warnings.append(
                "第 {} 卷：需人工确认——工作表「{}」单元格 {} 的跨表公式无法自动转外链（{}）：{}".format(
                    p["part"], m["sheet"], m["cell"], m["reason"], (m["formula"] or "")[:100]))

    # 定义名称里的跨表引用
    try:
        wb_names = etree.fromstring(files[main_part]).find("{%s}definedNames" % S_NS)
        if wb_names is not None:
            for dn in wb_names.findall("{%s}definedName" % S_NS):
                txt = (dn.text or "")
                refs = _formula_sheet_refs(txt)
                if refs:
                    for p in plan:
                        kept_names_l = {sheets[i]["name"].lower() for i in range(p["start"], p["end"])}
                        removed_l = {x["name"].lower() for x in sheets} - kept_names_l
                        miss = sorted({r for r in refs if r.lower() in removed_l and r.lower() not in kept_names_l})
                        if miss:
                            warnings.append(
                                "第 {} 卷：需人工确认——定义名称「{}」引用了本卷没有的工作表「{}」（未改写）：{}".format(
                                    p["part"], dn.get("name"), "、".join(miss), txt[:80]))
    except Exception:
        pass

    seen = set()
    uniq_warnings = []
    for w in warnings:
        if w not in seen:
            seen.add(w)
            uniq_warnings.append(w)

    return _finish_ooxml_split(
        kind="xlsx", pkg=pkg, main_part=main_part, plan=plan, total=total,
        out_dir=out_dir, base=base, ext=ext, limit_bytes=limit_bytes,
        range_text_fn=range_text, unit_word=unit_word,
        unit_text_fn=lambda s, e: "工作表 {}".format(e - s),
        family_label="Excel 工作簿", verify_fn=_verify_xlsx_part, on_log=on_log,
        on_progress=on_progress, cancel_event=cancel_event,
        warnings=uniq_warnings, xlsx_ext=xlsx_ext,
        notes=["Excel 按工作表整张切分（不按行拆单表）：单元格值/公式/样式/合并单元格/列宽行高/"
               "数据验证/条件格式随表保留。",
               ("跨表公式文本转为 [1]表名! 外链语法并生成 externalLink 指向原文件"
                "（打开时若提示「更新链接」请选更新；若拒绝更新，卷外引用处显示 #REF! 为正常）。"
                if xlsx_extlink else
                "未开启「保留跨表公式引用」：跨表公式文本保持原样，引用卷外表时打开后可能显示 #REF!"
                "（可在界面勾选该选项后重新分割）。"),
               "已删除 xl/calcChain.xml（旧计算链在拆卷后可能错乱，Excel 打开时会自动重建）。"])


def _xlsx_cell_style_sig(c):
    """单元格样式签名（与内部样式索引无关，跨卷可比）。"""
    try:
        f = c.font
        fl = c.fill
        b = c.border
        a = c.alignment

        def rgb(col):
            try:
                if col is None:
                    return None
                if getattr(col, "type", None) == "rgb":
                    return getattr(col, "rgb", None)
                return getattr(col, "type", None)
            except Exception:
                return None

        return (
            c.number_format,
            bool(f.bold), bool(f.italic), bool(f.underline), f.name, f.sz, rgb(f.color),
            fl.fill_type, rgb(fl.fill_color) if fl.fill_type else None,
            b.left.style if b.left is not None else None,
            b.bottom.style if b.bottom is not None else None,
            a.horizontal, bool(a.wrap_text),
        )
    except Exception:
        return None


def _xlsx_snapshot(path):
    """openpyxl 读取工作簿：返回 (wb, {sheet 名: {values, styles, merged, ...}})。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False, keep_links=True)
    snap = {}
    for ws in wb.worksheets:
        vals = []
        styles = []
        for row in ws.iter_rows():
            vals.append([c.value for c in row])
            styles.append([_xlsx_cell_style_sig(c) for c in row])
        merged = sorted(str(r) for r in ws.merged_cells.ranges)
        try:
            dv = len(ws.data_validations.dataValidation)
        except Exception:
            dv = 0
        try:
            cf = len(list(ws.conditional_formatting))
        except Exception:
            cf = 0
        cols = {}
        try:
            for k, d in ws.column_dimensions.items():
                if d.width is not None:
                    cols[k] = round(float(d.width), 4)
        except Exception:
            cols = {}
        rows_h = {}
        try:
            for k, d in ws.row_dimensions.items():
                if d.height is not None:
                    rows_h[k] = round(float(d.height), 4)
        except Exception:
            rows_h = {}
        snap[ws.title] = {"values": vals, "styles": styles, "merged": merged,
                          "state": ws.sheet_state, "dv": dv, "cf": cf, "cols": cols,
                          "rows_h": rows_h, "freeze": ws.freeze_panes}
    return wb, snap


def _xlsx_norm_val(v):
    """把带外链索引的公式文本去掉 [n] 前缀，便于与原件公式文本比较。"""
    if isinstance(v, str) and v.startswith("="):
        return "=" + _EXT_IDX_RE.sub("", v[1:])
    return v


def _verify_xlsx_part(src, part_path, expected_start, expected_end, orig_fp):
    """读回单卷并与原件逐张工作表、逐格比对（openpyxl 打开 + 值/公式 + 样式签名 + 合并/列宽行高/验证/条件格式）。"""
    problems = []
    info = {"pages": 0, "table": [], "extlink": {"parts": 0, "refs": 0}}
    origin = orig_fp["snap"]
    exp_titles = list(origin.keys())[expected_start:expected_end]
    open_ok = True

    n_ok = 0
    state_ok = state_tot = 0
    val_ok = val_tot = 0
    sty_ok = sty_tot = 0
    mg_ok = mg_tot = 0
    cols_ok = cols_tot = 0
    bh_ok = bh_tot = 0
    dv_ok = dv_tot = 0
    mismatch_cells = []

    try:
        import openpyxl
        wb = openpyxl.load_workbook(part_path, data_only=False, keep_links=True)
        titles = list(wb.sheetnames)
        info["pages"] = len(titles)
        info["sheets"] = titles
        for idx_t, t in enumerate(titles):
            if idx_t >= len(exp_titles) or t != exp_titles[idx_t]:
                problems.append("工作表顺序/名称与原件不一致：{}".format(t))
                continue
            n_ok += 1
            ws = wb[t]
            if ws is None or not hasattr(ws, "iter_rows"):
                continue
            org = origin[t]
            state_tot += 1
            if ws.sheet_state == org.get("state"):
                state_ok += 1
            else:
                problems.append("工作表「{}」可见状态与原件不一致".format(t))
            vals = []
            stys = []
            for row in ws.iter_rows():
                vals.append([_xlsx_norm_val(c.value) for c in row])
                stys.append([_xlsx_cell_style_sig(c) for c in row])
            ov = org["values"]
            for r in range(max(len(vals), len(ov))):
                ra = vals[r] if r < len(vals) else []
                rb = ov[r] if r < len(ov) else []
                for ci in range(max(len(ra), len(rb))):
                    val_tot += 1
                    va = ra[ci] if ci < len(ra) else None
                    vb = rb[ci] if ci < len(rb) else None
                    if va == vb:
                        val_ok += 1
                    elif len(mismatch_cells) < 10:
                        mismatch_cells.append("{}!R{}C{}：{:r} ≠ {:r}".format(t, r + 1, ci + 1, va, vb))
            os_ = org.get("styles") or []
            for r in range(max(len(stys), len(os_))):
                ra = stys[r] if r < len(stys) else []
                rb = os_[r] if r < len(os_) else []
                for ci in range(max(len(ra), len(rb))):
                    sty_tot += 1
                    va = ra[ci] if ci < len(ra) else None
                    vb = rb[ci] if ci < len(rb) else None
                    if va == vb:
                        sty_ok += 1
                    elif len(mismatch_cells) < 10:
                        mismatch_cells.append("{}!R{}C{} 样式签名不一致".format(t, r + 1, ci + 1))
            mg_tot += 1
            merged = sorted(str(r) for r in ws.merged_cells.ranges)
            if merged == org["merged"]:
                mg_ok += 1
            else:
                problems.append("工作表「{}」合并单元格区域与原件不一致".format(t))
            cols_tot += 1
            cols = {}
            try:
                for k, d in ws.column_dimensions.items():
                    if d.width is not None:
                        cols[k] = round(float(d.width), 4)
            except Exception:
                cols = {}
            if cols == org.get("cols"):
                cols_ok += 1
            else:
                problems.append("工作表「{}」列宽与原件不一致".format(t))
            bh_tot += 1
            rows_h = {}
            try:
                for k, d in ws.row_dimensions.items():
                    if d.height is not None:
                        rows_h[k] = round(float(d.height), 4)
            except Exception:
                rows_h = {}
            if rows_h == (org.get("rows_h") or {}):
                bh_ok += 1
            elif org.get("rows_h"):
                problems.append("工作表「{}」行高与原件不一致".format(t))
            else:
                bh_ok += 1
            dv_tot += 1
            dv_okflag = True
            try:
                if len(ws.data_validations.dataValidation) != org.get("dv"):
                    dv_okflag = False
            except Exception:
                pass
            try:
                if len(list(ws.conditional_formatting)) != org.get("cf"):
                    dv_okflag = False
            except Exception:
                pass
            if ws.freeze_panes != org.get("freeze"):
                dv_okflag = False
            try:
                if len(ws.data_validations.dataValidation) != org.get("dv") or                         len(list(ws.conditional_formatting)) != org.get("cf"):
                    problems.append("工作表「{}」的数据验证/条件格式与原件不一致".format(t))
            except Exception:
                pass
            if ws.freeze_panes != org.get("freeze"):
                problems.append("工作表「{}」的冻结窗格与原件不一致".format(t))
            if dv_okflag:
                dv_ok += 1
        wb.close()
    except Exception as exc:
        open_ok = False
        problems.append("openpyxl 打开失败：{}".format(exc))

    if info["pages"] != (expected_end - expected_start):
        problems.append("工作表数量不符：期望 {}，实际 {}".format(
            expected_end - expected_start, info["pages"]))

    # 包结构 + 外链部件检查
    try:
        with zipfile.ZipFile(part_path) as z:
            files = {n: z.read(n) for n in z.namelist()}
        probs = validate_package(files)
        if probs:
            problems.extend(probs[:5])
        ext_parts = [n for n in files if n.startswith("xl/externalLinks/") and n.endswith(".xml")]
        wbx = etree.fromstring(files.get("xl/workbook.xml", b"<x/>"))
        erf = wbx.find("{%s}externalReferences" % S_NS)
        refs_n = len(erf.findall("{%s}externalReference" % S_NS)) if erf is not None else 0
        info["extlink"] = {"parts": len(ext_parts), "refs": refs_n}
        if ext_parts:
            targets = []
            for ep in ext_parts:
                rn = _rels_name(ep)
                if rn in files:
                    for r in _parse_rels_bytes(files[rn]):
                        if r["external"]:
                            targets.append(unquote(r["target"]) if "%" in r["target"] else r["target"])
            info["extlink"]["targets"] = targets
    except Exception as exc:
        problems.append("无法解析切分后的工作簿包：{}".format(exc))
        probs = []

    if mismatch_cells:
        problems.append("单元格值/公式或样式核对存在差异（{} 处，前几条：{}）".format(
            len(mismatch_cells), "；".join(mismatch_cells[:3])))

    info["table"] = [
        _row("工作表顺序/名称", n_ok, len(exp_titles)),
        _row("工作表可见状态", state_ok, state_tot),
        _row("单元格值+公式文本", val_ok, val_tot),
        _row("单元格样式签名", sty_ok, sty_tot),
        _row("合并单元格区域", mg_ok, mg_tot),
        _row("列宽/行高", bh_ok, bh_tot),
        _row("数据验证/条件格式/冻结窗格", dv_ok, dv_tot),
        _row("包结构一致性", 0 if probs else 1, 1),
        _row("openpyxl 可重新打开", 1 if open_ok else 0, 1),
    ]
    for r in info["table"]:
        if r["total"] > 0 and r["ok"] < r["total"]:
            problems.append("{} 不一致（{}/{}）".format(r["name"], r["ok"], r["total"]))
    return info, problems


def lossless_info(kind):
    """(无损等级, 说明)。"""
    if kind == "docx":
        return ("内容与引用无损（需重新打包 .docx，非字节级一致）",
                "逐项核对：段落/表格文本、样式名、编号、表格单元格、图片哈希、超链接、页眉页脚、页面设置（sectPr）")
    if kind == "pptx":
        return ("内容与引用无损（需重新打包 .pptx，非字节级一致）",
                "逐张幻灯片核对：元素结构、文本、表格、图片哈希、图表、备注、批注、超链接、母版/版式映射")
    if kind == "xlsx":
        return ("内容与引用无损（需重新打包 .xlsx，非字节级一致）",
                "逐表核对：单元格值+公式文本、样式签名、合并区域、列宽行高、数据验证/条件格式；跨表公式转外部链接")
    return ("字节级无损（对象级页面复制，不重压缩、不栅格化）",
            "逐页核对：内容流 SHA-256、MediaBox、Rotate")


# ----------------------------------------------------------------------------
# 统一的“写出 + 自检”流程# ----------------------------------------------------------------------------
# 统一的“写出 + 自检”流程（docx / pptx / xlsx 共用）
# ----------------------------------------------------------------------------

def _finish_ooxml_split(kind, pkg, main_part, plan, total, out_dir, base, ext, limit_bytes,
                        range_text_fn, unit_word, unit_text_fn, family_label, verify_fn,
                        on_log=None, on_progress=None, cancel_event=None,
                        warnings=None, notes=None, xlsx_ext=None):
    def log(m):
        if on_log:
            on_log(m)

    def check_cancel():
        if cancel_event is not None and cancel_event.is_set():
            raise OoxmlCancelled()

    part_count = len(plan)
    log(" 分卷方案：共 {} 卷。".format(part_count))
    log("[2/3] 正在写出分卷（包级复制 + 裁剪，内容单元连续、顺序不变）…")
    part_paths = []
    part_sizes = []
    for idx, p in enumerate(plan):
        check_cancel()
        out_path = os.path.join(out_dir, "{}_part{}{}".format(base, p["part"], ext))
        if os.path.abspath(out_path).lower() == os.path.abspath(pkg.path).lower():
            raise OoxmlError("输出文件会覆盖原文件，已中止：{}".format(out_path))
        try:
            with open(out_path, "wb") as f:
                f.write(p["bytes"])
        except OSError as exc:
            raise OoxmlError("写入失败：{}\n{}".format(out_path, exc))
        disk_size = os.path.getsize(out_path)
        part_paths.append(out_path)
        part_sizes.append(disk_size)
        extra = ""
        if ext == ".docx":
            extra = "；" + unit_text_fn(p["start"], p["end"])
        flag = "；⚠ 单单元超限单独成卷" if p["oversize"] else ""
        log("  第 {} 卷：{}（{} {}），{}（{} 字节）{}  →  {}".format(
            p["part"], range_text_fn(p["start"], p["end"]), p["end"] - p["start"],
            unit_word, _hbytes_short(disk_size), "{:,}".format(disk_size), extra + flag,
            os.path.basename(out_path)))
        if on_progress:
            on_progress(idx + 1, part_count, "已写出 {}/{} 卷".format(idx + 1, part_count))

    check_cancel()
    log("[3/3] 正在自检 + 完整性核验（逐卷读回，与原件按单元逐项比对）…")

    if kind == "docx":
        orig_fp = _docx_orig_fingerprint(pkg.files, main_part)
    elif kind == "pptx":
        orig_fp = _pptx_orig_fingerprint(pkg.files, main_part)
    else:
        try:
            _wb0, snap0 = _xlsx_snapshot(pkg.path)
        except Exception as exc:
            raise OoxmlError("无法用 openpyxl 读取原文件进行核对：{}".format(exc))
        orig_fp = {"snap": snap0}

    src_total = total
    expected_pages = 0
    sizes_within = True
    oversize_parts = []
    problems = []
    all_rows = []
    part_text_counts = []
    total_out = 0
    SPECIAL = "跨表公式外链化（已转换）"

    for p in plan:
        check_cancel()
        path = os.path.join(out_dir, "{}_part{}{}".format(base, p["part"], ext))
        disk_size = os.path.getsize(path)
        total_out += disk_size
        if disk_size > limit_bytes:
            if p["oversize"] and (p["end"] - p["start"]) == 1:
                oversize_parts.append(p["part"])
            else:
                sizes_within = False
                problems.append("第 {} 卷大小 {} 超过上限 {}".format(
                    p["part"], _hbytes_short(disk_size), _hbytes_short(limit_bytes)))
        info, probs = verify_fn(pkg.path, path, p["start"], p["end"], orig_fp)
        if probs:
            problems.extend("第 {} 卷：{}".format(p["part"], x) for x in probs[:8])
        if info["pages"] != (p["end"] - p["start"]):
            problems.append("第 {} 卷：单元数量不符".format(p["part"]))
        expected_pages += info["pages"]
        part_text_counts.append(info["pages"])
        all_rows.extend(info.get("table") or [])
        if kind == "xlsx" and xlsx_ext is not None:
            xi = (xlsx_ext.get("parts") or {}).get(p["part"]) or {}
            conv = xi.get("conv") or []
            manual = xi.get("manual") or []
            if conv or manual:
                all_rows.append(_row(SPECIAL, len(conv), len(conv) + len(manual)))
            if conv and info.get("extlink", {}).get("parts", 0) < 1:
                problems.append("第 {} 卷：已转换 {} 条跨表公式，但未找到 externalLink 外部链接部件".format(
                    p["part"], len(conv)))
            for cv in conv[:8]:
                log("  · 第 {} 卷 外链化：工作表「{}」{}：{} → {}".format(
                    p["part"], cv["sheet"], cv["cell"], (cv["old"] or "")[:70], (cv["new"] or "")[:80]))
            if len(conv) > 8:
                log("  · 第 {} 卷 外链化：… 共 {} 条（其余 {} 条见报告）".format(
                    p["part"], len(conv), len(conv) - 8))

    pages_match = (expected_pages == src_total)
    if not pages_match:
        problems.append("单元数合计不符：分卷合计 {}，原文件 {}".format(expected_pages, src_total))

    unchanged = (os.path.getsize(pkg.path) == pkg_src_size_before[0]
                 and os.path.getmtime(pkg.path) == pkg_src_mtime_before[0])
    if not unchanged:
        problems.append("原文件状态发生变化（大小或修改时间改变），请检查！")

    # ---- 汇总「内容无损核对表」 ----
    agg = {}
    order = []
    for r in all_rows:
        k = r["name"]
        if k not in agg:
            agg[k] = {"name": k, "ok": 0, "total": 0}
            order.append(k)
        agg[k]["ok"] += r["ok"]
        agg[k]["total"] += r["total"]
    rows = [agg[k] for k in order if agg[k]["total"] > 0]
    rows.insert(0, {"name": "单元数（{}）".format(unit_word), "ok": expected_pages, "total": src_total})

    bad_rows = [r for r in rows if r["ok"] < r["total"] and r["name"] != SPECIAL]
    if bad_rows:
        for r in bad_rows:
            problems.append("核对表不一致：{}（{}/{}）".format(r["name"], r["ok"], r["total"]))

    if problems:
        raise OoxmlError("自检未通过：\n" + "\n".join("· " + x for x in problems[:15]))

    content_table = {"rows": rows, "warn_count": len(warnings or [])}
    ll_level, ll_note = lossless_info(kind)
    verify = {
        "all_parts_readable": True,
        "pages_total": expected_pages,
        "pages_match": True,
        "src_total_pages": src_total,
        "sizes_within_limit": sizes_within,
        "oversize_parts": oversize_parts,
        "source_unchanged": True,
        "lossless_level": ll_level,
        "lossless_note": ll_note,
        "content_table": content_table,
        "package_check": "通过（XML 良构、关系无悬空、Content_Types 一致）",
    }

    log("")
    log("========== 完成汇总 ==========")
    log("原文件：{}（{}，{}）—— 未改动 ✓".format(
        os.path.basename(pkg.path),
        "{} 个内容块".format(src_total) if kind == "docx" else "{} {}".format(src_total, unit_word),
        _hbytes(pkg_src_size_before[0])))
    log("无损等级：{}".format(ll_level))
    log("共生成 {} 个分卷，单元数合计 {} {}，合计 {}。".format(
        part_count, expected_pages, unit_word, _hbytes_short(total_out)))
    log("自检：全部 {0} 卷可正常读取 ✓；单元数合计 {1} {2} = 原文件 {1} {2} ✓；".format(
        part_count, expected_pages, unit_word))
    if oversize_parts:
        log("     每卷 ≤ 上限：除单单元超限卷（第 {} 卷）外均满足 ✓；".format(
            "、".join(str(x) for x in oversize_parts)))
    else:
        log("     每卷字节数 ≤ 上限 ✓；")
    log(" 内容无损核对表（各卷合计）：")
    for r in rows:
        if r["name"] == SPECIAL:
            log("   · {}：{}/{}（其余 {} 条需人工确认，见警告）".format(
                r["name"], r["ok"], r["total"], r["total"] - r["ok"]))
        else:
            log("   · {}：{}/{} 一致 {}".format(
                r["name"], r["ok"], r["total"], "✓" if r["ok"] == r["total"] else "✗ 存在差异"))
    log("     共 {} 项核对，一致 {}/{}；警告 {} 条；原文件大小与修改时间未变化 ✓；包结构一致性 ✓".format(
        len(rows), sum(1 for r in rows if r["ok"] == r["total"]), len(rows), len(warnings or [])))
    for n in (notes or []):
        log(" 说明：{}".format(n))
    for w in (warnings or []):
        log(" ⚠ {}".format(w))
    log("==============================")

    return {
        "success": True,
        "doc_kind": kind,
        "source": os.path.abspath(pkg.path),
        "source_size": pkg_src_size_before[0],
        "source_pages": src_total,
        "out_dir": out_dir,
        "base": base,
        "ext": ext,
        "limit_mb": limit_bytes / 1_000_000,
        "limit_bytes": limit_bytes,
        "units_total": src_total,
        "unit_word": unit_word,
        "family_label": family_label,
        "lossless_level": ll_level,
        "lossless_note": ll_note,
        "parts": [
            {
                "part": p["part"],
                "start_page": p["start"] + 1,
                "end_page": p["end"],
                "pages": p["end"] - p["start"],
                "size": part_sizes[i],
                "oversize": bool(p["oversize"]),
                "range_text": range_text_fn(p["start"], p["end"]),
            }
            for i, p in enumerate(plan)
        ],
        "part_paths": part_paths,
        "verify": verify,
        "warnings": warnings or [],
        "notes": notes or [],
        "xlsx_extlink": (
            {"enabled": True, "uri": xlsx_ext.get("uri"), "parts": xlsx_ext.get("parts")}
            if (kind == "xlsx" and xlsx_ext is not None) else None
        ),
    }


# 供 _finish_ooxml_split 使用的“原文件状态”（在 split_office 里设置）
pkg_src_size_before = [0]
pkg_src_mtime_before = [0]


# ----------------------------------------------------------------------------
# 对外入口
# ----------------------------------------------------------------------------

def split_office(src_path, out_dir, base, limit_bytes, on_log=None, on_progress=None,
                 cancel_event=None, xlsx_extlink=True):
    """拆分 docx/pptx/xlsx。返回结果 dict；出错抛 OoxmlError；取消抛 OoxmlCancelled。"""
    src_path = os.path.abspath(src_path)
    out_dir = os.path.abspath(out_dir)
    kind, ext = ext_kind(src_path)
    if kind is None:
        raise OoxmlError(unsupported_message(src_path) or "不支持的文件类型。")
    if not os.path.isfile(src_path):
        raise OoxmlError("找不到所选文件：{}".format(src_path))
    if not os.path.isdir(out_dir):
        try:
            os.makedirs(out_dir, exist_ok=True)
        except OSError as exc:
            raise OoxmlError("无法创建输出文件夹：{}".format(exc))

    def log(m):
        if on_log:
            on_log(m)

    pkg_src_size_before[0] = os.path.getsize(src_path)
    pkg_src_mtime_before[0] = os.path.getmtime(src_path)

    log("原文件：{}".format(src_path))
    log("输出文件夹：{}".format(out_dir))
    log("每卷上限：{}（输入 {} MB；十进制 ≤ {}, 且严格 < {} 字节 MiB 口径）".format(
        _hbytes(limit_bytes),
        ("{:g}".format(limit_bytes / 1_000_000)) if limit_bytes % 1_000_000 else str(limit_bytes // 1_000_000),
        "{:,}".format(limit_bytes),
        "{:,}".format(int(math.ceil(limit_bytes / 1_000_000 * 1024 * 1024)))))

    pkg = Package(src_path)
    main_part = pkg.main_part()
    log(" 打开成功：{}，{}，{}。".format(
        EXT_INFO[ext]["name"], _hbytes(pkg_src_size_before[0]), "OPC 包（zip）"),
    )
    log(" 无损等级：{}（{}）".format(lossless_info(kind)[0], lossless_info(kind)[1]))
    log("[1/3] 正在计算分卷方案（贪心装箱，按原顺序累加，以实际生成字节数为准）…")
    t0 = time.time()
    if kind == "docx":
        result = _split_docx(pkg, main_part, out_dir, base, ext, limit_bytes,
                             on_log=on_log, on_progress=on_progress, cancel_event=cancel_event)
    elif kind == "pptx":
        result = _split_pptx(pkg, main_part, out_dir, base, ext, limit_bytes,
                             on_log=on_log, on_progress=on_progress, cancel_event=cancel_event)
    else:
        result = _split_xlsx(pkg, main_part, out_dir, base, ext, limit_bytes,
                             on_log=on_log, on_progress=on_progress, cancel_event=cancel_event,
                             xlsx_extlink=xlsx_extlink)

    # 上次遗留的多余分卷提示
    stale = []
    pat = re.compile(r"^" + re.escape(base) + r"_part(\d+)" + re.escape(ext) + r"$", re.IGNORECASE)
    try:
        for name in os.listdir(out_dir):
            m = pat.match(name)
            if m and int(m.group(1)) > len(result["parts"]):
                stale.append(name)
    except OSError:
        pass
    if stale:
        log(" ⚠ 输出文件夹中还有不属于本次结果的旧分卷（未自动删除）：{}".format("、".join(sorted(stale))))
    result["stale_files"] = stale
    return result