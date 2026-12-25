# -*- coding: utf-8 -*-
"""
打包脚本（v1.2.0）：用 PyInstaller 把 doc_split_tool.py（含 ooxml_split.py）打成单个
Windows 64 位窗口程序（onefile），改名「文档无损分割工具.exe」。

用法（在已安装 Python 3.13 + pikepdf + python-docx + python-pptx + openpyxl + lxml
      + tkinterdnd2 + pyinstaller + Pillow 的环境里）：
    python build.py
产物：
    dist/文档无损分割工具.exe
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
APP_NAME = "文档无损分割工具"
ENTRY = os.path.join(HERE, "doc_split_tool.py")
ICON = os.path.join(HERE, "app.ico")
DIST = os.path.join(HERE, "dist")
BUILD = os.path.join(HERE, "build")
SPEC = os.path.join(HERE, "build_spec")


def main():
    if not os.path.isfile(ICON):
        print("生成图标…")
        subprocess.check_call([sys.executable, os.path.join(HERE, "make_icon.py")])
    os.makedirs(DIST, exist_ok=True)
    os.makedirs(BUILD, exist_ok=True)
    os.makedirs(SPEC, exist_ok=True)

    args = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean",
        "--onefile",
        "--windowed",                       # GUI 子系统：双击不弹黑框
        "--name", APP_NAME,
        "--icon", ICON,
        "--distpath", DIST,
        "--workpath", BUILD,
        "--specpath", SPEC,
        "--collect-all", "pikepdf",          # PDF：扩展模块/数据
        "--collect-data", "docx",            # Word：模板等数据（default.docx 等）
        "--collect-data", "pptx",            # PPT：模板等数据（default.pptx 等）
        "--hidden-import", "tkinterdnd2",     # 拖拽载入（官方钩子带上 tkdnd 二进制与 tcl）
        "--hidden-import", "tkinterdnd2.TkinterDnD",
        "--hidden-import", "tkinter",
        "--hidden-import", "tkinter.ttk",
        "--hidden-import", "tkinter.filedialog",
        "--hidden-import", "tkinter.messagebox",
        ENTRY,
    ]
    print("运行:", " ".join(args))
    subprocess.check_call(args, cwd=HERE)

    exe = os.path.join(DIST, APP_NAME + ".exe")
    if not os.path.isfile(exe):
        raise SystemExit("打包失败：未找到 " + exe)
    print("打包完成:", exe, os.path.getsize(exe), "bytes")
    return exe


if __name__ == "__main__":
    main()