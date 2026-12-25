# -*- coding: utf-8 -*-
"""
文档无损分割工具（Windows 图形界面版，v1.3.0）

功能：
  - 支持 PDF（.pdf）、Word（.docx）、Excel（.xlsx）、PowerPoint（.pptx）
  - 载入（点「选择文件…」或直接拖进窗口），显示文件名 / 类型 / 大小 / 单元数
    （PDF 页数 / PPT 幻灯片数 / Word 段落与表格数 / Excel 工作表数）
  - 按「每卷上限 MB」贪心分割，生成 原名_part1.原扩展名 …
  - 上限默认 18 MB，可填任意正数（含小数）；自动记住上次使用的数值，可一键恢复默认 18
  - PDF：pikepdf/qpdf 对象级页面复制，不重压缩、不栅格化、不改内容（流程与 v1.1 完全一致）
  - Office 文档（docx/xlsx/pptx）：包级复制 + 选择性裁剪（见 ooxml_split.py）
    · v1.3：Word 分节感知（切点按原分节属性收尾，页眉页脚/页码域/页面设置保持原样）
    · v1.3：Excel 跨表公式生成 externalLink 指向原文件（可在界面关闭）
    · v1.3：每格式输出「内容无损核对表」（逐项核对结果写进日志、汇总与报告）
  - 原文件只读打开、绝不修改；完成后自检并如实写出差异与警告
  - 中文界面、较大字号、高 DPI 感知（系统 DPI 感知，避免模糊）

运行模式：
  1) 无参数：启动图形界面（打包后的 exe 双击即可）
  2) --cli …：命令行模式（供自动化验证；打包为窗口程序时结果写入 --report 文件）
  3) --gui-autotest …：图形界面自动测试（构造真实窗口并用代码驱动拖拽/载入/分割）
"""

import argparse
import hashlib
import io
import json
import math
import os
import queue
import re
import sys
import threading
import time
import traceback
from decimal import Decimal, InvalidOperation, ROUND_CEILING

APP_TITLE = "文档无损分割工具"
APP_VERSION = "1.3.0"
DEFAULT_LIMIT_MB = "18"
SUPPORTED_EXTS = (".pdf", ".docx", ".xlsx", ".pptx")
CONFIG_DIR_NAME = "PdfSplitTool"
CONFIG_FILE_NAME = "config.json"

# 拖拽载入（tkinterdnd2）；若环境里没有该库则优雅降级为仅按钮选择
try:
    from tkinterdnd2 import TkinterDnD as _TkinterDnD, DND_FILES as _DND_FILES
    _DND_AVAILABLE = True
except Exception:  # pragma: no cover
    _TkinterDnD = None
    _DND_FILES = None
    _DND_AVAILABLE = False

try:
    import pikepdf
except Exception as _e:  # pragma: no cover - 打包缺库时给出明确提示
    pikepdf = None
    _PIKEPDF_IMPORT_ERROR = _e
else:
    _PIKEPDF_IMPORT_ERROR = None

try:
    import ooxml_split as OOXML
    _OOXML_IMPORT_ERROR = None
except Exception as _oe:  # pragma: no cover
    OOXML = None
    _OOXML_IMPORT_ERROR = _oe

# ----------------------------------------------------------------------------
# 文本格式化
# ----------------------------------------------------------------------------

def fmt_bytes(n):
    """字节数 → 可读文本，例如 '17.84 MB（17,840,544 字节）'"""
    if n is None:
        return "—"
    mb = n / 1_000_000
    if n < 1_000_000:
        return "{:,} 字节".format(n)
    return "{:.2f} MB（{:,} 字节）".format(mb, n)


def fmt_bytes_short(n):
    if n < 1_000_000:
        return "{:,} B".format(n)
    return "{:.2f} MB".format(n / 1_000_000)


# ----------------------------------------------------------------------------
# 核心逻辑
# ----------------------------------------------------------------------------

class SplitError(Exception):
    """面向用户的错误（消息为中文，可直接展示）。"""


class SplitCancelled(Exception):
    """用户取消了分割。"""


def friendly_error(exc):
    """把异常转成明确的中文提示。"""
    if isinstance(exc, SplitError):
        return str(exc)
    if OOXML is not None and isinstance(exc, OOXML.OoxmlError):
        return str(exc)
    if pikepdf is not None:
        if isinstance(exc, pikepdf.PasswordError):
            return "该 PDF 已加密（需要密码），暂不支持直接分割。请先解除密码后再试。"
        if isinstance(exc, pikepdf.PdfError):
            return "PDF 处理失败：文件可能已损坏或格式不受支持。（{}）".format(exc)
    if isinstance(exc, PermissionError):
        return "没有文件读写权限：{}".format(exc)
    if isinstance(exc, FileNotFoundError):
        return "找不到文件：{}".format(exc)
    if isinstance(exc, OSError):
        return "文件读写出错：{}".format(exc)
    if isinstance(exc, MemoryError):
        return "内存不足，文件过大或分卷上限设置过大。"
    return "{}：{}".format(type(exc).__name__, exc)


def parse_limit_mb(text):
    """
    解析「每卷大小上限（MB）」输入。

    规则（v1.1：不再有隐藏的过小 / 过大硬性限制）：
      - 必须是数字（可带小数，如 0.5、2.5、100、500），且 > 0；
      - 按十进制 MB 控制：1 MB = 1,000,000 字节，每卷 ≤ floor(数值 × 1,000,000) 字节；
      - 同时严格小于同数值的 MiB 口径（数值 × 1,048,576 字节）。

    返回：(输入数值 float, 实际上限字节数 int)
    不合法时抛出 ValueError（中文消息）。
    """
    raw = (text or "").strip().replace(",", "").replace("，", "")
    if not raw:
        raise ValueError("请输入每卷大小上限（单位 MB），例如 18 或 2.5。")
    try:
        dec = Decimal(raw)
    except (InvalidOperation, ValueError):
        raise ValueError("大小上限必须是数字，例如 18 或 2.5。")
    if not dec.is_finite():
        raise ValueError("大小上限不是有效数字，请检查输入。")
    if dec <= 0:
        raise ValueError("大小上限必须大于 0。")
    value = float(dec)

    # 十进制口径（≤ floor(v × 1,000,000)）
    product = dec * Decimal(1_000_000)
    if product > Decimal("1e18"):
        decimal_bytes = 10 ** 18  # 超大值等效于 "整份文件一卷装下"，避免构造超大整数
    else:
        decimal_bytes = int(product)
    decimal_bytes = max(1, decimal_bytes)

    # MiB 口径：严格小于 v × 1,048,576（整数字节需 ≤ ceil(mib) - 1）
    mib = dec * Decimal(1_048_576)
    try:
        mib_cap = int(mib.to_integral_value(rounding=ROUND_CEILING)) - 1
    except Exception:
        mib_cap = decimal_bytes
    if mib_cap >= 1:
        limit = min(decimal_bytes, mib_cap)
    else:
        limit = decimal_bytes
    if limit < 1:
        limit = 1
    return value, limit


def format_limit_value(v):
    """把上限数值格式化成适合回填输入框的文本（不用科学计数法，极小值也不会变成 0）。"""
    dec = Decimal(str(v))
    if dec == dec.to_integral_value():
        return str(int(dec))
    s = format(dec.normalize(), "f")
    return s if s else "0"


def default_config_path():
    """用户配置文件路径：%APPDATA%\\PdfSplitTool\\config.json（失败时退回用户主目录）。"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, CONFIG_DIR_NAME, CONFIG_FILE_NAME)


def load_saved_limit(config_file=None):
    """
    读取上次保存的上限文本；配置文件不存在、损坏、字段缺失、值非法（非数字 / ≤ 0）时
    统一回退默认值 "18"。
    """
    path = config_file or default_config_path()
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return DEFAULT_LIMIT_MB
        val = data.get("limit_mb")
        if isinstance(val, bool) or val is None:
            return DEFAULT_LIMIT_MB
        if isinstance(val, (int, float)):
            s = format_limit_value(float(val))
        elif isinstance(val, str):
            s = val.strip()
        else:
            return DEFAULT_LIMIT_MB
        v, _limit = parse_limit_mb(s)
        return format_limit_value(v)
    except Exception:
        return DEFAULT_LIMIT_MB


def _read_config_dict(config_file=None):
    """读取配置文件为 dict；不存在/损坏/非 dict 时返回 {}。"""
    path = config_file or default_config_path()
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_limit(value_text, config_file=None):
    """保存本次使用的上限到用户配置（保留其他配置字段；失败不影响分割主流程）。返回是否保存成功。"""
    try:
        v, _limit = parse_limit_mb(value_text)
        s = format_limit_value(v)
        path = config_file or default_config_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data = _read_config_dict(config_file)
        data["limit_mb"] = s
        data["updated"] = time.strftime("%Y-%m-%d %H:%M:%S")
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        return True
    except Exception:
        return False


def load_saved_extlink(config_file=None):
    """「保留跨表公式引用（生成外部链接）」开关：默认 True；配置缺失/损坏/非布尔时回退 True。"""
    v = _read_config_dict(config_file).get("xlsx_extlink")
    return v if isinstance(v, bool) else True


def save_extlink(on, config_file=None):
    """保存外链开关到用户配置（保留其他配置字段）。返回是否保存成功。"""
    try:
        path = config_file or default_config_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data = _read_config_dict(config_file)
        data["xlsx_extlink"] = bool(on)
        data["updated"] = time.strftime("%Y-%m-%d %H:%M:%S")
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        return True
    except Exception:
        return False


def inspect_pdf(path):
    """读取 PDF 基本信息：页数、文件大小。错误转为中文 SplitError。"""
    if pikepdf is None:
        raise SplitError("缺少 PDF 处理组件（pikepdf），程序无法运行：{}".format(_PIKEPDF_IMPORT_ERROR))
    if not os.path.isfile(path):
        raise SplitError("找不到所选文件：{}".format(path))
    size = os.path.getsize(path)
    try:
        with pikepdf.open(path) as pdf:
            total = len(pdf.pages)
    except Exception as exc:
        raise SplitError(friendly_error(exc))
    return {"path": path, "name": os.path.basename(path), "size": size, "pages": total}


def inspect_document(path):
    """读取任意支持类型的基本信息（PDF 页数 / Word 段落表格 / Excel 工作表 / PPT 幻灯片）。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        info = inspect_pdf(path)
        info.update({"kind": "pdf", "type_name": "PDF 文档", "unit_word": "页",
                     "unit_desc": "总页数：{} 页".format(info["pages"]),
                     "units": info["pages"],
                     "lossless_level": "字节级无损（对象级页面复制，不重压缩、不栅格化）",
                     "lossless_note": "逐页核对：内容流 SHA-256 / MediaBox / Rotate"})
        return info
    if OOXML is None:
        raise SplitError("缺少 Office 文档处理组件（python-docx / python-pptx / openpyxl），程序无法运行：{}".format(
            _OOXML_IMPORT_ERROR))
    if ext not in (".docx", ".xlsx", ".pptx"):
        raise SplitError(OOXML.unsupported_message(path) or "不支持的文件类型。")
    if not os.path.isfile(path):
        raise SplitError("找不到所选文件：{}".format(path))
    try:
        oi = OOXML.inspect_office(path)
    except OOXML.OoxmlError as exc:
        raise SplitError(str(exc))
    return {"path": path, "name": os.path.basename(path), "size": oi["size"],
            "pages": oi["units"], "units": oi["units"], "kind": oi["kind"],
            "type_name": oi["type_name"], "unit_word": oi["unit_word"],
            "unit_desc": oi["unit_desc"],
            "lossless_level": oi.get("lossless_level", ""),
            "lossless_note": oi.get("lossless_note", "")}


def split_document(src_path, out_dir, limit_bytes, mode="overwrite", on_log=None,
                   on_progress=None, cancel_event=None, xlsx_extlink=True):
    """按扩展名分派：PDF 走原有 split_pdf（规则与 v1.1 完全一致）；Office 文档走 OOXML 流程。"""
    ext = os.path.splitext(src_path)[1].lower()
    if ext == ".pdf":
        return split_pdf(src_path, out_dir, limit_bytes, mode=mode, on_log=on_log,
                         on_progress=on_progress, cancel_event=cancel_event)
    if OOXML is None:
        raise SplitError("缺少 Office 文档处理组件（python-docx / python-pptx / openpyxl），程序无法运行：{}".format(
            _OOXML_IMPORT_ERROR))
    if ext not in (".docx", ".xlsx", ".pptx"):
        raise SplitError(OOXML.unsupported_message(src_path) or "不支持的文件类型。")
    src_path = os.path.abspath(src_path)
    out_dir = os.path.abspath(out_dir)
    base0 = os.path.splitext(os.path.basename(src_path))[0]
    base = base0
    if mode == "avoid" and os.path.isdir(out_dir):
        base = _choose_avoid_base(base0, out_dir)
        if base != base0 and on_log:
            on_log("输出文件名冲突，已自动避让：使用前缀「{}」".format(base))
    try:
        return OOXML.split_office(src_path, out_dir, base, limit_bytes, on_log=on_log,
                                  on_progress=on_progress, cancel_event=cancel_event,
                                  xlsx_extlink=xlsx_extlink)
    except OOXML.OoxmlCancelled:
        raise SplitCancelled()
    except OOXML.OoxmlError as exc:
        raise SplitError(str(exc))


def _build_range_bytes(pdf, start, end):
    """
    对象级页面复制（无损）：新建 PDF，把原文件第 start..end-1 页追加进去，
    不做任何重压缩 / 重编码 / 栅格化。返回文件字节。
    """
    out = pikepdf.Pdf.new()
    try:
        for i in range(start, end):
            out.pages.append(pdf.pages[i])
        buf = io.BytesIO()
        out.save(buf)
        return buf.getvalue()
    finally:
        out.close()


def _page_fingerprint(page):
    """单页无损指纹：(内容流原始字节的 SHA-256 列表, MediaBox, Rotate)。"""
    hashes = []
    contents = page.obj.get("/Contents")
    if contents is not None:
        streams = list(contents) if isinstance(contents, pikepdf.Array) else [contents]
        for st in streams:
            try:
                raw = st.read_raw_bytes()
            except Exception:
                raw = b""
            hashes.append(hashlib.sha256(raw).hexdigest())
    try:
        media_box = [round(float(x), 6) for x in page.mediabox]
    except Exception:
        media_box = None
    rotate = 0
    obj = page.obj
    depth = 0
    while obj is not None and depth < 8:
        try:
            if "/Rotate" in obj:
                rotate = int(obj["/Rotate"])
                break
            obj = obj.get("/Parent")
        except Exception:
            break
        depth += 1
    return (tuple(hashes), tuple(media_box) if media_box is not None else None, rotate)


def _part_candidates(base, out_dir, ext=None):
    """列出输出目录中已有的 {base}_partN.<ext> 分卷文件（ext 为空时匹配所有支持的扩展名）。"""
    suffix = re.escape(ext) if ext else r"\.(?:pdf|docx|xlsx|pptx)"
    pat = re.compile(r"^" + re.escape(base) + r"_part(\d+)" + suffix + r"$", re.IGNORECASE)
    found = []
    try:
        for name in os.listdir(out_dir):
            if pat.match(name):
                found.append(os.path.join(out_dir, name))
    except OSError:
        pass
    return sorted(found)


def find_conflicts(src_path, out_dir):
    """检查输出目录是否已有同名分卷。返回 (base, [已存在文件…])。"""
    base, ext = os.path.splitext(os.path.basename(src_path))
    if ext == "":
        base = os.path.basename(src_path)
    if not os.path.isdir(out_dir):
        return base, []
    return base, _part_candidates(base, out_dir, ext.lower() or None)


def _choose_avoid_base(base, out_dir):
    """自动避让：找一组不存在的 原名(2)_partN.<ext>、原名(3)_partN.<ext> …"""
    k = 2
    try:
        names = os.listdir(out_dir)
    except OSError:
        names = []
    while True:
        cand = "{}({})".format(base, k)
        prefix = cand + "_part"
        if not any(n.lower().startswith(prefix.lower())
                   and os.path.splitext(n)[1].lower() in SUPPORTED_EXTS for n in names):
            return cand
        k += 1


def plan_parts(pdf, total, src_size, limit_bytes, on_log=None, cancel_event=None):
    """
    贪心装箱：按页顺序累加，超过上限就切新卷（每卷尽量多装，即最长可行前缀）。
    单页本身超上限时单独成卷并注明。
    返回 [(part_no, start_0based, end_0based_exclusive, size_bytes, oversize), ...]
    """
    def log(msg):
        if on_log:
            on_log(msg)

    def check_cancel():
        if cancel_event is not None and cancel_event.is_set():
            raise SplitCancelled()

    avg = max(1.0, src_size / max(1, total))
    plan = []
    start = 0
    part = 1
    cache = {}
    while start < total:
        check_cancel()
        cache.clear()

        def build_size(end):  # end 为独占
            key = end
            if key not in cache:
                cache[key] = len(_build_range_bytes(pdf, start, end))
            return cache[key]

        guess = max(1, min(total - start, int((limit_bytes * 0.97) // avg)))
        end = start + guess
        size = build_size(end)

        if size > limit_bytes:
            # 二分找 [start+1, end] 内能放下的最大页数
            lo, hi = start + 1, end
            best = None
            while lo <= hi:
                mid = (lo + hi) // 2
                s = build_size(mid)
                if s <= limit_bytes:
                    best = (mid, s)
                    lo = mid + 1
                else:
                    hi = mid - 1
            if best is None:
                # 单页超限：单独成卷
                end = start + 1
                size = build_size(end)
                oversize = True
            else:
                end, size = best
                oversize = False
        else:
            # 向后扩展：二分找 [end, total] 内能放下的最大页数
            lo, hi = end + 1, total
            best = (end, size)
            while lo <= hi:
                mid = (lo + hi) // 2
                s = build_size(mid)
                if s <= limit_bytes:
                    best = (mid, s)
                    lo = mid + 1
                else:
                    hi = mid - 1
            end, size = best
            # 安全保护：若单调性异常导致还能再多一页，继续线性扩展
            while end < total:
                s2 = build_size(end + 1)
                if s2 <= limit_bytes:
                    end += 1
                    size = s2
                else:
                    break
            oversize = size > limit_bytes

        plan.append((part, start, end, size, oversize))
        if oversize:
            log("    ⚠ 第 {} 页单页大小 {} 已超过上限 {}，按规则单独成卷。".format(
                start + 1, fmt_bytes_short(size), fmt_bytes_short(limit_bytes)))
        start = end
        part += 1
    return plan


def verify_split(src_path, out_dir, base, plan, limit_bytes, src_size_before, src_mtime_before,
                 on_log=None):
    """
    完成后自检：
      1) 每卷可被正常读取（pikepdf 打开成功）
      2) 页数合计等于原页数，且逐卷页数与各卷页码范围一致
      3) 每卷磁盘字节数 ≤ 设定上限（单页超限卷单独标注）
      4) 逐页无损校验：内容流原始字节 / MediaBox / Rotate 与原文件一致
      5) 原文件未被修改（大小与修改时间不变）
    返回校验报告 dict；发现硬性问题时抛 SplitError。
    """
    def log(msg):
        if on_log:
            on_log(msg)

    report = {
        "all_parts_readable": True,
        "pages_total": 0,
        "pages_match": False,
        "sizes_within_limit": True,
        "oversize_parts": [],
        "lossless_pages_checked": 0,
        "lossless_mismatches": [],
        "source_unchanged": False,
        "part_sizes": [],
    }
    problems = []

    with pikepdf.open(src_path) as src_pdf:
        src_total = len(src_pdf.pages)
        expected_pages = 0
        for (part_no, start, end, planned_size, oversize) in plan:
            path = os.path.join(out_dir, "{}_part{}.pdf".format(base, part_no))
            if not os.path.isfile(path):
                problems.append("第 {} 卷文件不存在：{}".format(part_no, path))
                report["all_parts_readable"] = False
                continue
            disk_size = os.path.getsize(path)
            report["part_sizes"].append({
                "part": part_no, "path": path, "size": disk_size,
                "pages": [start + 1, end], "page_count": end - start,
            })
            if disk_size > limit_bytes:
                if oversize and (end - start) == 1:
                    report["oversize_parts"].append(part_no)
                else:
                    report["sizes_within_limit"] = False
                    problems.append("第 {} 卷大小 {} 超过上限 {}".format(
                        part_no, fmt_bytes_short(disk_size), fmt_bytes_short(limit_bytes)))
            try:
                with pikepdf.open(path) as part_pdf:
                    part_pages = len(part_pdf.pages)
                    if part_pages != end - start:
                        problems.append("第 {} 卷页数不符：期望 {} 页，实际 {} 页".format(
                            part_no, end - start, part_pages))
                    elif not oversize and disk_size != planned_size:
                        # 仅提示，不视为硬性错误
                        log("    （提示：第 {} 卷磁盘字节数 {} 与计划 {} 略有差异）".format(
                            part_no, disk_size, planned_size))
                    # 逐页无损校验
                    for j in range(part_pages):
                        orig_idx = start + j
                        fp_orig = _page_fingerprint(src_pdf.pages[orig_idx])
                        fp_part = _page_fingerprint(part_pdf.pages[j])
                        report["lossless_pages_checked"] += 1
                        if fp_orig != fp_part:
                            report["lossless_mismatches"].append(
                                "第 {} 卷第 {} 页（原第 {} 页）".format(part_no, j + 1, orig_idx + 1))
                        expected_pages += 1
            except Exception as exc:
                report["all_parts_readable"] = False
                problems.append("第 {} 卷无法读取：{}".format(part_no, friendly_error(exc)))

        report["pages_total"] = expected_pages
        report["pages_match"] = (expected_pages == src_total)

    if not report["pages_match"]:
        problems.append("页数合计不符：分卷合计 {} 页，原文件 {} 页".format(
            report["pages_total"], src_total))
    if report["lossless_mismatches"]:
        shown = "、".join(report["lossless_mismatches"][:10])
        more = "…" if len(report["lossless_mismatches"]) > 10 else ""
        problems.append("无损校验未通过（内容流 / MediaBox / Rotate 不一致）：{}{}".format(shown, more))

    unchanged = (os.path.getsize(src_path) == src_size_before
                 and os.path.getmtime(src_path) == src_mtime_before)
    report["source_unchanged"] = unchanged
    if not unchanged:
        problems.append("原文件状态发生变化（大小或修改时间改变），请检查！")
    report["src_total_pages"] = src_total

    if problems:
        raise SplitError("自检未通过：\n" + "\n".join("· " + p for p in problems))
    return report


def split_pdf(src_path, out_dir, limit_bytes, mode="overwrite", on_log=None,
              on_progress=None, cancel_event=None):
    """
    执行完整流程：打开 → 规划 → 写出分卷 → 自检。
    mode: 'overwrite'（覆盖同名分卷）或 'avoid'（自动避让，加 (2)(3) 后缀）。
    返回结果 dict。
    """
    if pikepdf is None:
        raise SplitError("缺少 PDF 处理组件（pikepdf），程序无法运行：{}".format(_PIKEPDF_IMPORT_ERROR))

    def log(msg):
        if on_log:
            on_log(msg)

    def check_cancel():
        if cancel_event is not None and cancel_event.is_set():
            raise SplitCancelled()

    src_path = os.path.abspath(src_path)
    out_dir = os.path.abspath(out_dir)
    if not os.path.isfile(src_path):
        raise SplitError("找不到所选 PDF 文件：{}".format(src_path))
    if not os.path.isdir(out_dir):
        try:
            os.makedirs(out_dir, exist_ok=True)
        except OSError as exc:
            raise SplitError("无法创建输出文件夹：{}".format(friendly_error(exc)))

    src_size_before = os.path.getsize(src_path)
    src_mtime_before = os.path.getmtime(src_path)

    base0 = os.path.splitext(os.path.basename(src_path))[0]
    if mode == "avoid":
        base = _choose_avoid_base(base0, out_dir)
        if base != base0:
            log("输出文件名冲突，已自动避让：使用前缀「{}」".format(base))
    else:
        base = base0

    log("原文件：{}".format(src_path))
    log("输出文件夹：{}".format(out_dir))
    log("每卷上限：{}（输入 {} MB；十进制 ≤ {}, 且严格 < {} 字节 MiB 口径）".format(
        fmt_bytes(limit_bytes), round(limit_bytes / 1_000_000, 6) if limit_bytes % 1_000_000 else limit_bytes // 1_000_000,
        "{:,}".format(limit_bytes), "{:,}".format(int(math.ceil(limit_bytes / 1_000_000 * 1024 * 1024)))))

    try:
        pdf = pikepdf.open(src_path)
    except Exception as exc:
        raise SplitError(friendly_error(exc))

    try:
        total = len(pdf.pages)
        log(" PDF 打开成功：共 {} 页，{}。".format(total, fmt_bytes(src_size_before)))
        if total == 0:
            raise SplitError("该 PDF 没有任何页面，无法分割。")

        log("[1/3] 正在计算分卷方案（贪心装箱，按页顺序累加）…")
        t0 = time.time()
        plan = plan_parts(pdf, total, src_size_before, limit_bytes,
                          on_log=lambda m: log(m), cancel_event=cancel_event)
        part_count = len(plan)
        log(" 分卷方案：共 {} 卷（用时 {:.1f} 秒）。".format(part_count, time.time() - t0))
        if on_progress:
            on_progress(0, part_count, "正在写出分卷…")

        log("[2/3] 正在写出分卷（对象级无损复制，不重压缩 / 不栅格化）…")
        part_paths = []
        # 规划阶段已缓存的最终字节不保留（内存友好），这里重新构建写出
        for idx, (part_no, start, end, planned_size, oversize) in enumerate(plan):
            check_cancel()
            out_path = os.path.join(out_dir, "{}_part{}.pdf".format(base, part_no))
            if os.path.abspath(out_path).lower() == src_path.lower():
                raise SplitError("输出文件会覆盖原文件，已中止：{}".format(out_path))
            data = _build_range_bytes(pdf, start, end)
            try:
                with open(out_path, "wb") as f:
                    f.write(data)
            except OSError as exc:
                raise SplitError("写入失败：{}\n{}".format(out_path, friendly_error(exc)))
            disk_size = os.path.getsize(out_path)
            part_paths.append(out_path)
            flag = "；⚠ 单页超限单独成卷" if oversize else ""
            log("  第 {} 卷：第 {}-{} 页（{} 页），{}（{} 字节）{}  →  {}".format(
                part_no, start + 1, end, end - start, fmt_bytes_short(disk_size),
                "{:,}".format(disk_size), flag, os.path.basename(out_path)))
            del data
            if on_progress:
                on_progress(idx + 1, part_count, "已写出 {}/{} 卷".format(idx + 1, part_count))

        check_cancel()

        log("[3/3] 正在自检（可读性 / 页数合计 / 大小上限 / 逐页无损校验）…")
        t1 = time.time()
        report = verify_split(src_path, out_dir, base, plan, limit_bytes,
                              src_size_before, src_mtime_before, on_log=lambda m: log(m))
        log(" 自检用时 {:.1f} 秒。".format(time.time() - t1))
    finally:
        try:
            pdf.close()
        except Exception:
            pass

    # 找出上次遗留的多余分卷（覆盖模式下新方案卷数更少时）
    stale = []
    pat = re.compile(r"^" + re.escape(base) + r"_part(\d+)\.pdf$", re.IGNORECASE)
    for name in os.listdir(out_dir):
        m = pat.match(name)
        if m and int(m.group(1)) > part_count:
            stale.append(name)
    if stale:
        log(" ⚠ 输出文件夹中还有不属于本次结果的旧分卷（未自动删除）：{}".format("、".join(sorted(stale))))

    result = {
        "success": True,
        "doc_kind": "pdf",
        "family_label": "PDF 文档",
        "unit_word": "页",
        "source": src_path,
        "source_pages": total,
        "source_size": src_size_before,
        "out_dir": out_dir,
        "base": base,
        "limit_mb": limit_bytes / 1_000_000,
        "limit_bytes": limit_bytes,
        "parts": [
            {
                "part": p[0],
                "start_page": p[1] + 1,
                "end_page": p[2],
                "pages": p[2] - p[1],
                "size": None,
                "oversize": bool(p[4]),
            }
            for p in plan
        ],
        "part_paths": part_paths,
        "verify": report,
        "stale_files": stale,
    }
    # 填入磁盘实际大小
    for item in result["parts"]:
        item["size"] = os.path.getsize(
            os.path.join(out_dir, "{}_part{}.pdf".format(base, item["part"])))

    # 自检汇总写入日志
    total_pages = sum(x["pages"] for x in result["parts"])
    max_size = max(x["size"] for x in result["parts"])
    log("")
    log("========== 完成汇总 ==========")
    log("原文件：{}（{} 页，{}）—— 未改动 ✓".format(
        os.path.basename(src_path), total, fmt_bytes(src_size_before)))
    log("共生成 {} 个分卷，总计 {} 页，合计 {}。".format(
        part_count, total_pages, fmt_bytes_short(sum(x["size"] for x in result["parts"]))))
    log("最大分卷：{}（上限 {}）".format(fmt_bytes_short(max_size), fmt_bytes_short(limit_bytes)))
    log("自检：全部 {} 卷可正常读取 ✓；页数合计 {} = 原文件 {} 页 ✓；".format(
        part_count, total_pages, total))
    if report["oversize_parts"]:
        log("     每卷 ≤ 上限：除单页超限卷（第 {} 卷）外均满足 ✓；".format(
            "、".join(str(x) for x in report["oversize_parts"])))
    else:
        log("     每卷字节数 ≤ 上限 ✓；")
    log("     逐页无损校验（内容流 / MediaBox / Rotate）：{} 页全部一致 ✓".format(
        report["lossless_pages_checked"]))
    log("     原文件大小与修改时间未变化 ✓")
    if stale:
        log(" ⚠ 存在旧分卷遗留：{}".format("、".join(sorted(stale))))
    log("==============================")
    return result


def summarize_result(result):
    """把结果转成适合弹窗的简短中文汇总（PDF 沿用 v1.1 文案；Office 文档单独排版）。"""
    if result.get("doc_kind") in ("docx", "pptx", "xlsx"):
        return _summarize_ooxml_result(result)
    v = result["verify"]
    lines = []
    lines.append("分割完成！共生成 {} 个分卷，总计 {} 页。".format(
        len(result["parts"]), v["pages_total"]))
    lines.append("输出文件夹：{}".format(result["out_dir"]))
    lines.append("命名规则：{}_part1.pdf …".format(result["base"]))
    lines.append("")
    lines.append("自检结果：")
    lines.append("· 每卷可正常读取：通过")
    if v["oversize_parts"]:
        lines.append("· 每卷 ≤ 上限：通过（第 {} 卷为单页超限，已按规则单独成卷）".format(
            "、".join(str(x) for x in v["oversize_parts"])))
    else:
        lines.append("· 每卷字节数 ≤ 上限：通过")
    lines.append("· 页数合计 {} = 原文件 {} 页：通过".format(v["pages_total"], v["src_total_pages"]))
    lines.append("· 逐页无损校验（内容流/MediaBox/Rotate）：通过（{} 页）".format(
        v["lossless_pages_checked"]))
    lines.append("· 原文件未改动：通过")
    lines.append("")
    lines.append("无损等级：字节级无损（对象级页面复制，不重压缩、不栅格化）")
    lines.append("内容无损核对表（各卷合计）：")
    lines.append("· 单元数（页）：{} / {} 一致 ✓".format(v["pages_total"], v["src_total_pages"]))
    lines.append("· 逐页内容流 SHA-256 / MediaBox / Rotate：{} / {} 页一致 {}".format(
        v["lossless_pages_checked"], v["src_total_pages"],
        "✓" if not v.get("lossless_mismatches") else "✗"))
    lines.append("· 可重新打开（pikepdf）：{} / {} 卷一致 ✓".format(len(result["parts"]), len(result["parts"])))
    if result.get("stale_files"):
        lines.append("")
        lines.append("注意：输出文件夹中还有上次遗留的旧分卷未删除：{}".format(
            "、".join(result["stale_files"])))
    return "\n".join(lines)


def _summarize_ooxml_result(result):
    v = result["verify"]
    kind = result.get("doc_kind")
    unit_word = result.get("unit_word") or "个单元"
    ext = result.get("ext") or ""
    lines = []
    lines.append("分割完成！共生成 {} 个分卷，单元合计 {} {}。".format(
        len(result["parts"]), v["pages_total"], unit_word))
    lines.append("输出文件夹：{}".format(result["out_dir"]))
    lines.append("命名规则：{}_part1{} …".format(result["base"], ext))
    lines.append("无损等级：{}".format(v.get("lossless_level") or result.get("lossless_level") or ""))
    lines.append("")
    lines.append("分卷明细：")
    for p_ in result["parts"]:
        flag = "（⚠ 单单元超限，按规则单独成卷）" if p_.get("oversize") else ""
        lines.append("· 第 {} 卷：{}，{}{}".format(
            p_["part"], p_.get("range_text", ""), fmt_bytes_short(p_["size"]), flag))
    lines.append("")
    lines.append("自检结果：")
    lines.append("· 每卷可正常读取：通过")
    if v["oversize_parts"]:
        lines.append("· 每卷 ≤ 上限：通过（第 {} 卷为单单元超限，已按规则单独成卷）".format(
            "、".join(str(x) for x in v["oversize_parts"])))
    else:
        lines.append("· 每卷字节数 ≤ 上限：通过")
    lines.append("· 单元数合计 {} = 原文件 {} {}：通过".format(
        v["pages_total"], v["src_total_pages"], unit_word))
    ct = v.get("content_table") or {}
    rows = ct.get("rows") or []
    if rows:
        lines.append("")
        lines.append("内容无损核对表（各卷合计）：")
        for r in rows:
            if r["name"].startswith("跨表公式外链化"):
                lines.append("· {}：{}/{}（其余 {} 条需人工确认，见警告）".format(
                    r["name"], r["ok"], r["total"], r["total"] - r["ok"]))
            else:
                lines.append("· {}：{}/{} 一致 {}".format(
                    r["name"], r["ok"], r["total"], "✓" if r["ok"] == r["total"] else "✗ 存在差异"))
        ok_items = sum(1 for r in rows if r["ok"] == r["total"])
        lines.append("· 核对项：{}/{} 项一致；警告 {} 条".format(ok_items, len(rows), len(result.get("warnings") or [])))
    lines.append("· 包结构一致性（XML 良构/关系无悬空/Content_Types 一致）：通过")
    lines.append("· 原文件未改动：通过")
    for n in (result.get("notes") or []):
        lines.append("说明：" + n)
    if result.get("warnings"):
        lines.append("")
        lines.append("警告（{} 条）：".format(len(result["warnings"])))
        for w in result["warnings"][:12]:
            lines.append("⚠ " + w)
        if len(result["warnings"]) > 12:
            lines.append("… 其余 {} 条见运行日志。".format(len(result["warnings"]) - 12))
    if result.get("stale_files"):
        lines.append("")
        lines.append("注意：输出文件夹中还有上次遗留的旧分卷未删除：{}".format(
            "、".join(result["stale_files"])))
    return "\n".join(lines)


# ----------------------------------------------------------------------------
# 图形界面
# ----------------------------------------------------------------------------

def _enable_dpi_awareness():
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


class SplitWorker(threading.Thread):
    def __init__(self, src, out_dir, limit_bytes, mode, q, cancel_event, xlsx_extlink=True):
        super().__init__(daemon=True)
        self.src = src
        self.out_dir = out_dir
        self.limit_bytes = limit_bytes
        self.mode = mode
        self.q = q
        self.cancel_event = cancel_event
        self.xlsx_extlink = xlsx_extlink

    def run(self):
        try:
            result = split_document(
                self.src, self.out_dir, self.limit_bytes, mode=self.mode,
                on_log=lambda m: self.q.put(("log", m)),
                on_progress=lambda done, total, text: self.q.put(("progress", (done, total, text))),
                cancel_event=self.cancel_event,
                xlsx_extlink=self.xlsx_extlink,
            )
            self.q.put(("done", result))
        except SplitCancelled:
            self.q.put(("cancelled", None))
        except Exception as exc:
            self.q.put(("error", (friendly_error(exc), traceback.format_exc())))


def build_app():  # pragma: no cover - GUI 代码在运行期使用
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    FONT = "Microsoft YaHei UI"

    class PdfSplitApp:
        def __init__(self, root, config_file=None):
            self.root = root
            self.info = None
            self.cancel_event = threading.Event()
            self.msg_q = queue.Queue()
            self.busy = False
            self.silent_dialogs = False  # 自动测试时跳过弹窗
            self.last_warning = None
            self.worker = None
            self.worker_done_flag = False
            self.last_result = None
            self.config_file = config_file or default_config_path()
            self.dnd_enabled = False
            self._wrap_labels = []
            self._last_wrap_width = 0

            # ---- DPI / 缩放 ----
            try:
                dpi = float(root.winfo_fpixels("1i"))
                if dpi < 72:
                    dpi = 96.0
            except Exception:
                dpi = 96.0
            self.scale = dpi / 96.0
            try:
                # 字体按点(pt)指定：scaling = dpi/72 使 1pt = dpi/72 像素，高 DPI 下清晰不发虚
                root.tk.call("tk", "scaling", dpi / 72.0)
            except Exception:
                pass

            def px(n):
                return int(round(n * self.scale))

            self._px = px

            root.title(APP_TITLE)
            style = ttk.Style(root)
            try:
                style.theme_use("vista")
            except Exception:
                pass
            try:
                style.configure(".", font=(FONT, 12))
                style.configure("TButton", padding=(12, 6), font=(FONT, 12))
                style.configure("Big.TButton", font=(FONT, 14, "bold"), padding=(20, 10))
                style.configure("TLabel", font=(FONT, 12))
                style.configure("Hint.TLabel", foreground="#555555", font=(FONT, 11))
                style.configure("Info.TLabel", foreground="#1f4e8c", font=(FONT, 12, "bold"))
                style.configure("Title.TLabel", font=(FONT, 22, "bold"), foreground="#1f4e8c")
                style.configure("Sub.TLabel", foreground="#555555", font=(FONT, 11))
                style.configure("TLabelframe.Label", font=(FONT, 12, "bold"), foreground="#1f3f70")
            except Exception:
                pass
            root.option_add("*Font", (FONT, 12))

            # ---- 窗口尺寸（按屏幕与 DPI 自适应，避免超出屏幕）----
            sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
            win_w = min(px(1040), max(px(760), sw - 80))
            win_h = min(px(880), max(px(640), sh - 110))
            root.geometry("{}x{}".format(win_w, win_h))
            root.minsize(min(px(900), sw - 60), min(px(760), sh - 90))

            outer = ttk.Frame(root, padding=px(16))
            outer.pack(fill="both", expand=True)

            # ---- 顶部标题 ----
            head = ttk.Frame(outer)
            head.pack(fill="x")
            ttk.Label(head, text=APP_TITLE, style="Title.TLabel").pack(side="left")
            ttk.Label(head, text="支持 PDF / Word / Excel / PowerPoint · 按体积无损拆分 · 原文件不修改", style="Sub.TLabel").pack(
                side="left", padx=(px(16), 0), pady=(px(10), 0), anchor="s")

            # ---- ① 选择 PDF ----
            lf1 = ttk.LabelFrame(outer, text=" ① 选择文件 ", padding=(px(14), px(10)))
            lf1.pack(fill="x", pady=(px(10), 0))
            row = ttk.Frame(lf1)
            row.pack(fill="x")
            self.path_var = tk.StringVar()
            self.path_entry = ttk.Entry(row, textvariable=self.path_var, state="readonly")
            self.path_entry.pack(side="left", fill="x", expand=True, ipady=px(4))
            self.btn_load = ttk.Button(row, text="选择文件…", command=self.on_load_click)
            self.btn_load.pack(side="left", padx=(px(10), 0))
            self.info_var = tk.StringVar(value="尚未选择文件。　类型：—　大小：—\n单元数：—")
            ttk.Label(lf1, textvariable=self.info_var, style="Info.TLabel").pack(anchor="w", pady=(px(10), 0))
            if _DND_AVAILABLE:
                self.lbl_dnd = ttk.Label(
                    lf1, text="小提示：也可以把 .pdf / .docx / .xlsx / .pptx 文件直接拖进本窗口载入；旧格式（.doc/.xls/.ppt）或宏格式会被提示先另存为新格式。",
                    style="Hint.TLabel")
                self.lbl_dnd.pack(anchor="w", pady=(px(4), 0))
                self._wrap_labels.append(self.lbl_dnd)
            else:
                self.lbl_dnd = None

            # ---- ② 分割设置 ----
            lf2 = ttk.LabelFrame(outer, text=" ② 分割设置 ", padding=(px(14), px(10)))
            lf2.pack(fill="x", pady=(px(12), 0))

            r2 = ttk.Frame(lf2)
            r2.pack(fill="x")
            ttk.Label(r2, text="每卷大小上限：").pack(side="left")
            saved_limit = load_saved_limit(self.config_file)
            self.limit_var = tk.StringVar(value=saved_limit)
            vcmd = (root.register(self._validate_limit_typing), "%P")
            self.limit_entry = ttk.Entry(r2, textvariable=self.limit_var, width=9,
                                         validate="key", validatecommand=vcmd,
                                         justify="right", font=(FONT, 13))
            self.limit_entry.pack(side="left", ipady=px(3))
            ttk.Label(r2, text=" MB").pack(side="left")
            self.btn_reset = ttk.Button(r2, text="恢复默认 18", command=self.on_reset_default)
            self.btn_reset.pack(side="left", padx=(px(12), 0))

            self.lbl_limit_hint = ttk.Label(
                lf2,
                text="默认 18，可填任意正数（支持小数，如 0.5、2.5、100、500）；会自动记住上次使用的数值。",
                style="Hint.TLabel")
            self.lbl_limit_hint.pack(anchor="w", pady=(px(6), 0))
            self._wrap_labels.append(self.lbl_limit_hint)

            self.lbl_limit_rule = ttk.Label(
                lf2,
                text="按十进制 MB 控制：1 MB = 1,000,000 字节，每卷 ≤ 数值×1,000,000 字节；"
                     "同时严格小于同数值的 MiB 口径（18 MB 时：≤ 18,000,000 字节 且 < 18 MiB）。",
                style="Hint.TLabel")
            self.lbl_limit_rule.pack(anchor="w", pady=(px(4), 0))
            self._wrap_labels.append(self.lbl_limit_rule)

            self.extlink_var = tk.BooleanVar(value=load_saved_extlink(self.config_file))
            self.chk_extlink = ttk.Checkbutton(
                lf2, variable=self.extlink_var,
                text="保留跨表公式引用（Excel：生成指向原文件的外部链接，打开时自动取回卷外表的值）")
            self.chk_extlink.pack(anchor="w", pady=(px(8), 0))
            self._wrap_chk = self.chk_extlink

            r3 = ttk.Frame(lf2)
            r3.pack(fill="x", pady=(px(10), 0))
            ttk.Label(r3, text="输出文件夹：  ").pack(side="left")
            self.out_var = tk.StringVar()
            ttk.Entry(r3, textvariable=self.out_var).pack(side="left", fill="x", expand=True, ipady=px(3))
            self.btn_out = ttk.Button(r3, text="选择文件夹…", command=self.on_out_click)
            self.btn_out.pack(side="left", padx=(px(8), 0))
            self.btn_open = ttk.Button(r3, text="打开文件夹", command=self.on_open_out)
            self.btn_open.pack(side="left", padx=(px(6), 0))
            self.lbl_out_hint = ttk.Label(
                lf2,
                text="默认与所选文件同目录；输出文件命名为「原名_part1.原扩展名…」（如 原名_part1.docx），原文件不会被修改。",
                style="Hint.TLabel")
            self.lbl_out_hint.pack(anchor="w", pady=(px(4), 0))
            self._wrap_labels.append(self.lbl_out_hint)

            # ---- ③ 开始 ----
            lf3 = ttk.Frame(outer)
            lf3.pack(fill="x", pady=(px(14), 0))
            self.btn_start = ttk.Button(lf3, text="开始分割", style="Big.TButton", command=self.on_start)
            self.btn_start.pack(side="left")
            self.btn_cancel = ttk.Button(lf3, text="取消", command=self.on_cancel, state="disabled")
            self.btn_cancel.pack(side="left", padx=(px(10), 0))
            self.btn_clear = ttk.Button(lf3, text="清空日志", command=self.clear_log)
            self.btn_clear.pack(side="left", padx=(px(10), 0))
            self.progress = ttk.Progressbar(lf3, mode="determinate", maximum=100)
            self.progress.pack(side="left", fill="x", expand=True, padx=(px(16), 0))
            self.status_var = tk.StringVar(value="就绪：请选择一个文档（.pdf / .docx / .xlsx / .pptx），或直接拖入窗口。")
            self.lbl_status = ttk.Label(outer, textvariable=self.status_var)
            self.lbl_status.pack(anchor="w", pady=(px(8), 0))
            self._wrap_labels.append(self.lbl_status)

            # ---- 日志 ----
            lf4 = ttk.LabelFrame(outer, text=" 运行日志 ", padding=(px(8), px(6)))
            lf4.pack(fill="both", expand=True, pady=(px(10), 0))
            self.log_text = tk.Text(lf4, height=10, wrap="word", state="disabled",
                                    font=(FONT, 11), relief="flat", padx=px(6), pady=px(4))
            sb = ttk.Scrollbar(lf4, orient="vertical", command=self.log_text.yview)
            self.log_text.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y")
            self.log_text.pack(side="left", fill="both", expand=True)

            self.limit_entry.bind("<FocusOut>", self._on_limit_blur)
            self.limit_entry.bind("<Return>", lambda e: self.on_start())
            root.bind("<Configure>", self._on_root_configure, add="+")
            root.protocol("WM_DELETE_WINDOW", self.on_close)
            self.root.after(100, self._poll_queue)

            # ---- 拖拽载入（注册到主窗口与所有子控件，拖到任意位置都生效）----
            if _DND_AVAILABLE:
                try:
                    self._register_dnd(root)
                    self.dnd_enabled = True
                except Exception:
                    self.dnd_enabled = False

            # 让窗口居中
            root.update_idletasks()
            w, h = root.winfo_width(), root.winfo_height()
            try:
                x = max(0, (root.winfo_screenwidth() - w) // 2)
                y = max(0, (root.winfo_screenheight() - h) // 2 - px(16))
                root.geometry("+{}+{}".format(x, y))
            except Exception:
                pass

            if saved_limit != DEFAULT_LIMIT_MB:
                self.append_log("已载入上次使用的上限：{} MB".format(saved_limit))

        # ----- 自适应换行（避免大字号下文字被截断）-----
        def _on_root_configure(self, event):
            try:
                if event.widget is not self.root:
                    return
                if self._last_wrap_width == event.width:
                    return
                self._last_wrap_width = event.width
                w = max(300, event.width - self._px(120))
                for lbl in self._wrap_labels:
                    try:
                        lbl.configure(wraplength=w)
                    except Exception:
                        pass
            except Exception:
                pass

        # ----- 拖拽 -----
        def _register_dnd(self, widget):
            try:
                widget.drop_target_register(_DND_FILES)
                widget.dnd_bind("<<Drop>>", self.on_drop)
            except Exception:
                pass
            try:
                for child in widget.winfo_children():
                    self._register_dnd(child)
            except Exception:
                pass

        def _extract_drop_paths(self, data):
            try:
                parts = list(self.root.tk.splitlist(data))
            except Exception:
                parts = [str(data)]
            out = []
            for p in parts:
                p = str(p).strip()
                if len(p) >= 2 and p[0] == "{" and p[-1] == "}":
                    p = p[1:-1]
                if p:
                    out.append(p)
            return out

        def _warn(self, title, msg):
            if self.silent_dialogs:
                self.last_warning = (title, msg)
                self.append_log("提示（{}）：{}".format(title, msg.replace("\n", " ")))
            else:
                messagebox.showwarning(title, msg, parent=self.root)

        def on_drop(self, event):
            if self.busy:
                self._warn("请稍候", "正在分割中，暂时不能载入新文件。\n请等待分割完成或点「取消」后再拖入。")
                return getattr(event, "action", None)
            try:
                paths = self._extract_drop_paths(getattr(event, "data", ""))
            except Exception:
                paths = []
            if not paths:
                self._warn("无法识别拖入的内容", "没有拖入有效的文件路径，请拖入单个文档文件（.pdf / .docx / .xlsx / .pptx）。")
                return getattr(event, "action", None)
            path = paths[0]
            if os.path.isdir(path):
                self._warn("不支持的文件类型", "拖入的是文件夹：\n{}\n\n请拖入单个 .pdf / .docx / .xlsx / .pptx 文件。".format(path))
                return getattr(event, "action", None)
            if not os.path.isfile(path):
                self._warn("不支持的文件类型", "找不到拖入的文件：\n{}".format(path))
                return getattr(event, "action", None)
            ext = os.path.splitext(path)[1].lower()
            if ext not in SUPPORTED_EXTS:
                msg = OOXML.unsupported_message(path) if OOXML is not None else None
                if not msg:
                    msg = ("不支持的文件类型「{}」。\n本工具仅支持：.pdf、.docx、.xlsx、.pptx。\n"
                           "旧版 .doc/.xls/.ppt 或宏格式 .docm/.xlsm/.pptm 请先用 Office / WPS 另存为新格式。").format(ext or "（无扩展名）")
                self._warn("不支持的文件类型", "拖入的文件：{}\n\n{}".format(os.path.basename(path), msg))
                return getattr(event, "action", None)
            if len(paths) > 1:
                self.append_log("一次拖入了 {} 个文件，仅载入第一个：{}".format(len(paths), os.path.basename(path)))
            self.load_document(path)
            return getattr(event, "action", None)

        # ----- 输入校验 -----
        def _validate_limit_typing(self, proposed):
            # 允许数字、小数点；空串允许（编辑中）
            if proposed == "":
                return True
            return bool(re.match(r"^\d*\.?\d*$", proposed))

        def _on_limit_blur(self, _event=None):
            try:
                val, limit = parse_limit_mb(self.limit_var.get())
            except ValueError as exc:
                self.status_var.set("上限设置无效：{}".format(exc))
            else:
                self.status_var.set("每卷上限：{} MB（≤ {:,} 字节）".format(
                    format_limit_value(val), limit))

        def on_reset_default(self):
            if self.busy:
                return
            self.limit_var.set(DEFAULT_LIMIT_MB)
            save_limit(DEFAULT_LIMIT_MB, self.config_file)
            self.status_var.set("已恢复默认上限：18 MB（已记入配置）")
            self.append_log("上限已恢复为默认值 18 MB。")

        # ----- 文件选择 -----
        def on_load_click(self):
            if self.busy:
                return
            path = filedialog.askopenfilename(
                parent=self.root, title="选择要分割的文档",
                filetypes=[("支持的文档", "*.pdf *.docx *.xlsx *.pptx"),
                           ("PDF 文件", "*.pdf"), ("Word 文档", "*.docx"),
                           ("Excel 工作簿", "*.xlsx"), ("PowerPoint 演示文稿", "*.pptx"),
                           ("所有文件", "*.*")])
            if path:
                self.load_document(path)

        def load_document(self, path):
            try:
                info = inspect_document(path)
            except Exception as exc:
                if self.silent_dialogs:
                    self._warn("无法读取该文件", friendly_error(exc))
                    self.append_log("载入失败：{}".format(friendly_error(exc)))
                else:
                    messagebox.showerror(APP_TITLE, "无法读取该文件：\n{}".format(friendly_error(exc)),
                                         parent=self.root)
                return False
            if info.get("pages", 0) <= 0:
                if not self.silent_dialogs:
                    messagebox.showerror(APP_TITLE, "该文件没有可分割的内容单元，无法分割。", parent=self.root)
                return False
            self.info = info
            self.path_var.set(path)
            self.out_var.set(os.path.dirname(path))
            self.info_var.set("文件名：{}　类型：{}　大小：{}\n单元数：{}　无损等级：{}\n核对项：{}".format(
                info["name"], info["type_name"], fmt_bytes(info["size"]), info["unit_desc"],
                info.get("lossless_level") or "—", info.get("lossless_note") or "—"))
            self.status_var.set("已载入：{}（{}）".format(info["name"], info["unit_desc"]))
            self.append_log("已载入文件：{}（{}；{}；{}）".format(
                path, info["type_name"], info["unit_desc"], fmt_bytes(info["size"])))
            return True

        def on_out_click(self):
            if self.busy:
                return
            init = self.out_var.get().strip() or (os.path.dirname(self.info["path"]) if self.info else "")
            d = filedialog.askdirectory(parent=self.root, title="选择输出文件夹", initialdir=init or None)
            if d:
                self.out_var.set(os.path.normpath(d))

        def on_open_out(self):
            d = self.out_var.get().strip()
            if d and os.path.isdir(d):
                try:
                    os.startfile(d)  # noqa
                except Exception as exc:
                    messagebox.showerror(APP_TITLE, "无法打开文件夹：{}".format(friendly_error(exc)),
                                         parent=self.root)
            else:
                messagebox.showinfo(APP_TITLE, "输出文件夹尚未选择或不存在。", parent=self.root)

        # ----- 日志 -----
        def append_log(self, line):
            try:
                self.log_text.configure(state="normal")
                self.log_text.insert("end", line + "\n")
                self.log_text.see("end")
                self.log_text.configure(state="disabled")
            except Exception:
                pass

        def clear_log(self):
            try:
                self.log_text.configure(state="normal")
                self.log_text.delete("1.0", "end")
                self.log_text.configure(state="disabled")
            except Exception:
                pass

        # ----- 开始 / 取消 -----
        def _ask_conflict(self, existing):
            """同名冲突对话框：覆盖 / 自动避让 / 取消。返回 'overwrite' | 'avoid' | None。"""
            dlg = tk.Toplevel(self.root)
            dlg.title("发现同名分卷文件")
            dlg.transient(self.root)
            dlg.grab_set()
            dlg.resizable(False, False)
            result = {"choice": None}
            frm = ttk.Frame(dlg, padding=self._px(18))
            frm.pack(fill="both", expand=True)
            names = [os.path.basename(x) for x in existing]
            preview = "\n".join("  · " + n for n in names[:6])
            if len(names) > 6:
                preview += "\n  · … 等共 {} 个文件".format(len(names))
            msg = ("输出文件夹中已经存在同名分卷文件：\n{}\n\n"
                   "请选择处理方式：\n"
                   "· 覆盖：用新结果替换同名文件（旧的多余分卷不会被自动删除）\n"
                   "· 自动避让：新分卷改用「原名(2)_part1.原扩展名…」等新名称，不覆盖旧文件").format(preview)
            ttk.Label(frm, text=msg, justify="left", wraplength=self._px(640)).pack(anchor="w")

            btns = ttk.Frame(frm)
            btns.pack(fill="x", pady=(self._px(16), 0))

            def pick(c):
                result["choice"] = c
                dlg.destroy()

            ttk.Button(btns, text="覆盖", command=lambda: pick("overwrite")).pack(side="left")
            ttk.Button(btns, text="自动避让", command=lambda: pick("avoid")).pack(side="left", padx=(self._px(10), 0))
            ttk.Button(btns, text="取消", command=lambda: pick(None)).pack(side="right")
            dlg.protocol("WM_DELETE_WINDOW", lambda: pick(None))
            dlg.update_idletasks()
            try:
                x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_width()) // 2
                y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_height()) // 3
                dlg.geometry("+{}+{}".format(max(0, x), max(0, y)))
            except Exception:
                pass
            self.root.wait_window(dlg)
            return result["choice"]

        def _set_busy(self, busy):
            self.busy = busy
            state = "disabled" if busy else "normal"
            for w in (self.btn_load, self.btn_out, self.btn_start, self.btn_clear,
                      self.btn_reset, self.limit_entry, self.chk_extlink):
                try:
                    w.configure(state=state)
                except Exception:
                    pass
            try:
                self.btn_cancel.configure(state="normal" if busy else "disabled")
            except Exception:
                pass

        def on_start(self, mode_override=None):
            if self.busy:
                return
            if not self.info:
                messagebox.showwarning(APP_TITLE, "请先点击「选择文件…」载入要分割的文档（.pdf / .docx / .xlsx / .pptx），或直接把文件拖进窗口。",
                                       parent=self.root)
                return
            src = self.info["path"]
            if not os.path.isfile(src):
                messagebox.showerror(APP_TITLE, "所选文件已不存在：\n{}".format(src), parent=self.root)
                return
            try:
                val, limit_bytes = parse_limit_mb(self.limit_var.get())
            except ValueError as exc:
                messagebox.showerror(APP_TITLE, "大小上限设置无效：\n{}".format(exc), parent=self.root)
                self.limit_entry.focus_set()
                return
            # 记住本次使用的上限（写入用户配置；失败不影响分割）
            self.limit_var.set(format_limit_value(val))
            saved_ok = save_limit(format_limit_value(val), self.config_file)

            out_dir = self.out_var.get().strip()
            if not out_dir:
                messagebox.showwarning(APP_TITLE, "请设置输出文件夹（默认与所选文件同目录）。", parent=self.root)
                return
            out_dir = os.path.normpath(out_dir)
            if os.path.exists(out_dir) and not os.path.isdir(out_dir):
                messagebox.showerror(APP_TITLE, "输出路径不是文件夹：\n{}".format(out_dir), parent=self.root)
                return

            # 同名冲突检查
            mode = mode_override
            if mode is None:
                _base, existing = find_conflicts(src, out_dir)
                if existing:
                    mode = self._ask_conflict(existing)
                    if not mode:
                        self.append_log("已取消本次分割（发现同名分卷，用户取消）。")
                        return
                else:
                    mode = "overwrite"

            self.cancel_event = threading.Event()
            self._set_busy(True)
            self.progress.configure(mode="indeterminate", value=0)
            try:
                self.progress.start(12)
            except Exception:
                pass
            self.status_var.set("正在分割，请稍候…（上限 {} MB，输出到 {}）".format(format_limit_value(val), out_dir))
            self.append_log("")
            self.append_log("──── 开始分割（{}）────".format(time.strftime("%H:%M:%S")))
            self.append_log("大小上限：{} MB（≤ {:,} 字节；MiB 口径严格小于 {} 字节）{}".format(
                format_limit_value(val), limit_bytes, "{:,.0f}".format(val * 1_048_576),
                "" if saved_ok else "（提示：本次上限未能写入配置文件）"))

            extlink_on = bool(self.extlink_var.get())
            save_extlink(extlink_on, self.config_file)
            self.append_log("Excel 跨表公式：{}".format(
                "保留跨表公式引用（生成指向原文件的外部链接）" if extlink_on else "不生成外部链接（公式原样保留）"))
            self.worker = SplitWorker(src, out_dir, limit_bytes, mode, self.msg_q, self.cancel_event,
                                      xlsx_extlink=extlink_on)
            self.worker.start()

        def on_cancel(self):
            if self.busy:
                self.cancel_event.set()
                self.btn_cancel.configure(state="disabled")
                self.status_var.set("正在取消，请稍候…")
                self.append_log("用户请求取消：将在当前步骤结束后停止。")

        def _poll_queue(self):
            try:
                while True:
                    kind, payload = self.msg_q.get_nowait()
                    if kind == "log":
                        self.append_log(payload)
                    elif kind == "progress":
                        done, total, text = payload
                        if total:
                            try:
                                if str(self.progress.cget("mode")) == "indeterminate":
                                    self.progress.stop()
                                self.progress.configure(mode="determinate", maximum=total, value=done)
                            except Exception:
                                pass
                        self.status_var.set("{}（{}/{}）".format(text, done, total))
                    elif kind == "done":
                        self._finish_ok(payload)
                    elif kind == "cancelled":
                        self._finish_cancel()
                    elif kind == "error":
                        self._finish_error(*payload)
            except queue.Empty:
                pass
            except Exception:
                pass
            try:
                self.root.after(100, self._poll_queue)
            except Exception:
                pass

        def _stop_progress(self):
            try:
                self.progress.stop()
            except Exception:
                pass

        def _finish_ok(self, result):
            self._stop_progress()
            try:
                self.progress.configure(mode="determinate", maximum=1, value=1)
            except Exception:
                pass
            self._set_busy(False)
            self.last_result = result
            self.status_var.set("完成：共 {} 卷，单元合计 {} {}，全部自检通过。".format(
                len(result["parts"]), result["verify"]["pages_total"],
                result.get("unit_word", "页")))
            self.worker_done_flag = True
            if not self.silent_dialogs:
                messagebox.showinfo(APP_TITLE + " - 完成", summarize_result(result), parent=self.root)

        def _finish_cancel(self):
            self._stop_progress()
            self._set_busy(False)
            self.worker_done_flag = True
            self.status_var.set("已取消分割。已写出的分卷保留在输出文件夹中。")
            self.append_log("已取消分割（已写出的分卷保留在输出文件夹中）。")
            if not self.silent_dialogs:
                messagebox.showinfo(APP_TITLE, "已取消分割。\n已写出的分卷保留在输出文件夹中。", parent=self.root)

        def _finish_error(self, msg, tb):
            self._stop_progress()
            self._set_busy(False)
            self.worker_done_flag = True
            self.status_var.set("出错了：" + msg.splitlines()[0])
            self.append_log("错误：" + msg)
            if tb:
                self.append_log(tb)
            if not self.silent_dialogs:
                messagebox.showerror(APP_TITLE + " - 出错", "分割失败：\n\n" + msg, parent=self.root)

        def on_close(self):
            if self.busy:
                if not messagebox.askyesno(APP_TITLE, "分割仍在进行中，确定要取消并退出吗？", parent=self.root):
                    return
                self.cancel_event.set()
            try:
                self.root.destroy()
            except Exception:
                pass

    return PdfSplitApp


def _create_root():
    """创建主窗口：有 tkinterdnd2 时用支持拖拽的 Tk，否则退回普通 Tk。"""
    import tkinter as tk
    if _DND_AVAILABLE:
        try:
            return _TkinterDnD.Tk()
        except Exception:
            pass
    return tk.Tk()

# ----------------------------------------------------------------------------
# 入口：GUI / CLI / GUI 自动测试
# ----------------------------------------------------------------------------

def _write_report(path, obj):
    if not path:
        return
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def run_cli(argv):
    """命令行模式：供自动化验证。窗口子系统下把结果写到 --report。"""
    ap = argparse.ArgumentParser(prog="文档无损分割工具 --cli")
    ap.add_argument("--cli", action="store_true")
    ap.add_argument("--input", required=True)
    ap.add_argument("--output-dir", required=True)
    ap.add_argument("--limit", default=DEFAULT_LIMIT_MB)
    ap.add_argument("--mode", choices=["overwrite", "avoid"], default="overwrite")
    ap.add_argument("--extlink", choices=["on", "off"], default="on",
                    help="Excel 跨表公式是否生成外部链接（默认 on）")
    ap.add_argument("--report", default="")
    args = ap.parse_args(argv)

    logs = []
    out = {"mode": "cli", "args": vars(args), "success": False}
    code = 0
    try:
        val, limit_bytes = parse_limit_mb(args.limit)
        out["limit_value"] = val
        out["limit_bytes"] = limit_bytes
        result = split_document(args.input, args.output_dir, limit_bytes, mode=args.mode,
                                on_log=logs.append, xlsx_extlink=(args.extlink != "off"))
        out["success"] = True
        out["doc_kind"] = result.get("doc_kind", "pdf")
        out["result"] = result
        out["summary"] = summarize_result(result)
    except ValueError as exc:
        out["error"] = str(exc)
        code = 1
    except Exception as exc:
        out["error"] = friendly_error(exc)
        code = 1
    out["log"] = logs
    _write_report(args.report, out)
    if sys.stdout is not None:
        try:
            for line in logs:
                print(line)
            if not out["success"]:
                print("ERROR:", out.get("error"))
        except Exception:
            pass
    return code


def run_gui_autotest(argv):
    """图形界面自动测试：真实创建窗口，用代码驱动「拖拽载入 → 设置上限 → 分割 → 自检 → 关闭」，
    并验证配置记忆（两次启动自动填入）与「恢复默认 18」。"""
    import types
    ap = argparse.ArgumentParser(prog="文档无损分割工具 --gui-autotest")
    ap.add_argument("--gui-autotest", action="store_true")
    ap.add_argument("--input", required=True)
    ap.add_argument("--output-dir", required=True)
    ap.add_argument("--limit", default=DEFAULT_LIMIT_MB)
    ap.add_argument("--mode", choices=["overwrite", "avoid"], default="overwrite")
    ap.add_argument("--config", default="", help="可选：配置文件路径（默认 %%APPDATA%%\\PdfSplitTool\\config.json）")
    ap.add_argument("--extlink", choices=["on", "off"], default="on", help="Excel 跨表公式外链开关")
    ap.add_argument("--report", default="")
    ap.add_argument("--timeout", type=int, default=900)
    args = ap.parse_args(argv)

    _enable_dpi_awareness()
    AppCls = build_app()
    config_file = args.config or None
    root = _create_root()
    app = AppCls(root, config_file=config_file)
    app.silent_dialogs = True
    out = {
        "mode": "gui-autotest", "args": vars(args), "success": False,
        "window_title": root.title(),
        "dnd_enabled": bool(app.dnd_enabled),
        "dnd_binding_ok": False,
        "config_path": app.config_file,
        "config_autoload_initial": app.limit_var.get(),
        "config_autoload_after": None,
        "reset_default_value": None,
        "config_after_reset": None,
        "limit_used": None,
        "config_saved_value": None,
        "drop_warning_nonpdf": None,
        "drop_warning_legacy": None,
        "drop_warning_macro": None,
        "drop_loaded_pages": None,
        "loaded_kind": None,
        "loaded_type": None,
        "loaded_unit_desc": None,
        "info_text": None,
        "lossless_level": None,
        "extlink_default": None,
        "extlink_used": None,
    }
    started = {"t": None}

    def finish():
        out["elapsed"] = (time.time() - started["t"]) if started["t"] else None
        res = getattr(app, "last_result", None)
        if res is not None:
            out["success"] = True
            out["result"] = res
            out["summary"] = summarize_result(res)
        try:
            if app.dnd_enabled:
                out["dnd_binding_ok"] = bool(root.dnd_bind("<<Drop>>"))
        except Exception:
            pass
        try:
            out["log_text"] = app.log_text.get("1.0", "end")
        except Exception:
            out["log_text"] = ""
        root.quit()
        try:
            root.destroy()
        except Exception:
            pass

    def poll_done():
        if not app.busy and app.worker is not None:
            finish()
            return
        if started["t"] is not None and time.time() - started["t"] > args.timeout:
            out["error"] = "auto-test timeout"
            root.quit()
            try:
                root.destroy()
            except Exception:
                pass
            return
        root.after(200, poll_done)

    def begin():
        try:
            os.makedirs(args.output_dir, exist_ok=True)
            # 1) 拖入不支持的文件：应给出中文提示且不载入
            txt = os.path.join(args.output_dir, "drop_probe.txt")
            with open(txt, "w", encoding="utf-8") as f:
                f.write("not a document")
            app.last_warning = None
            app.on_drop(types.SimpleNamespace(data="{" + txt + "}"))
            if app.last_warning:
                out["drop_warning_nonpdf"] = app.last_warning[1]
            # 1b) 拖入旧格式 .doc：应提示先另存为 .docx
            oldf = os.path.join(args.output_dir, "probe_old.doc")
            with open(oldf, "wb") as f:
                f.write(b"fake old word file")
            app.last_warning = None
            app.on_drop(types.SimpleNamespace(data="{" + oldf + "}"))
            if app.last_warning:
                out["drop_warning_legacy"] = app.last_warning[1]
            # 1c) 拖入宏格式 .xlsm：应提示先另存为 .xlsx
            macrof = os.path.join(args.output_dir, "probe_macro.xlsm")
            with open(macrof, "wb") as f:
                f.write(b"fake macro workbook")
            app.last_warning = None
            app.on_drop(types.SimpleNamespace(data="{" + macrof + "}"))
            if app.last_warning:
                out["drop_warning_macro"] = app.last_warning[1]
            # 2) 拖拽载入真实文档（模拟 Windows 拖放事件数据格式：路径用大括号包裹）
            app.last_warning = None
            drop_data = "{" + args.input + "}" if args.input else ""
            app.on_drop(types.SimpleNamespace(data=drop_data))
            if app.info is None:
                out["error"] = "drag-drop load failed: " + (
                    app.last_warning[1] if app.last_warning else "unknown")
                root.quit()
                root.destroy()
                return
            out["drop_loaded_pages"] = app.info["pages"]
            out["loaded_kind"] = app.info.get("kind")
            out["loaded_type"] = app.info.get("type_name")
            out["loaded_unit_desc"] = app.info.get("unit_desc")
            out["info_text"] = app.info_var.get()
            out["lossless_level"] = app.info.get("lossless_level")
            out["extlink_default"] = bool(app.extlink_var.get())
            # 3) 输出目录 / 上限（改动上限应生效）
            app.out_var.set(args.output_dir)
            app.limit_var.set(args.limit)
            app.extlink_var.set(args.extlink != "off")
            out["extlink_used"] = bool(app.extlink_var.get())
            out["limit_used"] = app.limit_var.get()
            started["t"] = time.time()
            app.on_start(mode_override=args.mode)
            poll_done()
        except Exception as exc:
            out["error"] = friendly_error(exc)
            out["trace"] = traceback.format_exc()
            root.quit()
            try:
                root.destroy()
            except Exception:
                pass

    root.after(300, begin)
    root.mainloop()
    try:
        root.destroy()
    except Exception:
        pass

    if out.get("success"):
        try:
            out["config_saved_value"] = load_saved_limit(app.config_file)
            # 第二次启动（新窗口实例）：验证自动填入上次上限，并测试「恢复默认 18」
            r2 = _create_root()
            a2 = AppCls(r2, config_file=app.config_file)
            a2.silent_dialogs = True
            out["config_autoload_after"] = a2.limit_var.get()
            a2.on_reset_default()
            out["reset_default_value"] = a2.limit_var.get()
            out["config_after_reset"] = load_saved_limit(a2.config_file)
            r2.destroy()
        except Exception as exc:
            out["second_instance_error"] = friendly_error(exc)

    _write_report(args.report, out)
    return 0 if out.get("success") else 1


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if "--cli" in argv:
        return run_cli(argv)
    if "--gui-autotest" in argv:
        return run_gui_autotest(argv)

    # 默认：图形界面
    if pikepdf is None or OOXML is None:
        detail = []
        if pikepdf is None:
            detail.append("pikepdf：{}".format(_PIKEPDF_IMPORT_ERROR))
        if OOXML is None:
            detail.append("python-docx / python-pptx / openpyxl / lxml：{}".format(_OOXML_IMPORT_ERROR))
        try:
            import tkinter as tk
            from tkinter import messagebox
            _enable_dpi_awareness()
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(APP_TITLE, "缺少运行组件，程序无法运行：\n{}".format("\n".join(detail)))
            root.destroy()
        except Exception:
            pass
        return 1

    _enable_dpi_awareness()
    AppCls = build_app()
    root = _create_root()
    app = AppCls(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())