# -*- coding: utf-8 -*-
"""生成程序图标 app.ico（v1.2.0 多格式文档图标）：蓝底 + 三层文档 + 金色分割线。"""
import os
from PIL import Image, ImageDraw, ImageFont


def make_icon(out_path, size=256):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    pad = int(size * 0.04)
    d.rounded_rectangle((pad, pad, size - pad, size - pad), radius=int(size * 0.20),
                        fill=(32, 96, 176, 255))
    for i in range(int(size * 0.5)):
        alpha = int(34 * (1 - i / (size * 0.5)))
        d.line([(pad, pad + i), (size - pad, pad + i)], fill=(255, 255, 255, alpha))

    # 后面两张彩色文档（红 / 绿），错位露出边角
    d.rounded_rectangle((int(size * 0.10), int(size * 0.24), int(size * 0.58), int(size * 0.82)),
                        radius=int(size * 0.06), fill=(214, 76, 68, 255))
    d.rounded_rectangle((int(size * 0.42), int(size * 0.20), int(size * 0.90), int(size * 0.80)),
                        radius=int(size * 0.06), fill=(46, 150, 96, 255))
    # 前景白色文档
    x0, y0 = int(size * 0.22), int(size * 0.13)
    x1, y1 = int(size * 0.78), int(size * 0.87)
    fold = int(size * 0.15)
    d.polygon([(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)],
              fill=(255, 255, 255, 255))
    d.polygon([(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)],
              fill=(190, 208, 232, 255))

    # 金色分割线
    mid = int(size * 0.52)
    d.line([(x0 - int(size * 0.03), mid), (x1 + int(size * 0.03), mid)],
           fill=(255, 196, 0, 255), width=int(size * 0.04))
    # 上 / 下两块文字
    try:
        font = ImageFont.truetype(r"C:\Windows\Fonts\arialbd.ttf", int(size * 0.20))
    except Exception:
        font = ImageFont.load_default()
    for cy, label, color in ((int(size * 0.35), "DOC", (32, 96, 176, 255)),
                             (int(size * 0.69), "XLS", (46, 150, 96, 255))):
        tb = d.textbbox((0, 0), label, font=font)
        tw, th = tb[2] - tb[0], tb[3] - tb[1]
        d.text(((size - tw) / 2 - tb[0], cy - th / 2 - tb[1]), label, font=font, fill=color)

    img.save(out_path, format="ICO",
             sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    return img


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    make_icon(os.path.join(here, "app.ico"))
    print("icon saved:", os.path.join(here, "app.ico"))