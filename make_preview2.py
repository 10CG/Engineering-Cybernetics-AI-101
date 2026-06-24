# -*- coding: utf-8 -*-
"""把 预览图/s2_*.png 拼成一张总览长图(联系表),方便不开 PPT 通看第2节。
   输出:预览图/第2节-全部预览.png"""
import os, glob
from PIL import Image, ImageDraw, ImageFont

OUTDIR = os.path.abspath(r"F:\work2025\AI入门\预览图")
files = sorted(glob.glob(os.path.join(OUTDIR, "s2_*.png")))
assert files, "没找到 s2_*.png,先跑 export_png2.py"

COLS = 4               # 每行 4 页
TW, TH = 600, 338      # 缩略图尺寸(16:9)
PAD = 18               # 间距
LBL = 30               # 顶部页码条高度
BG = (250, 248, 244)
LINE = (210, 205, 197)
INK = (26, 26, 26)

n = len(files)
rows = (n + COLS - 1) // COLS
cell_w = TW + PAD
cell_h = TH + LBL + PAD
W = PAD + COLS * cell_w
H = PAD + rows * cell_h

sheet = Image.new("RGB", (W, H), BG)
draw = ImageDraw.Draw(sheet)
try:
    font = ImageFont.truetype("msyh.ttc", 22)
except Exception:
    font = ImageFont.load_default()

for i, f in enumerate(files):
    r, c = divmod(i, COLS)
    x = PAD + c * cell_w
    y = PAD + r * cell_h
    # 页码
    page = os.path.basename(f).replace("s2_", "S").replace(".png", "")
    draw.text((x + 2, y), page, fill=INK, font=font)
    # 缩略图 + 细边框
    im = Image.open(f).convert("RGB").resize((TW, TH))
    sheet.paste(im, (x, y + LBL))
    draw.rectangle([x, y + LBL, x + TW, y + LBL + TH], outline=LINE, width=1)

out = os.path.join(OUTDIR, "第2节-全部预览.png")
sheet.save(out)
print(f"OK {n} 页 -> {out}  ({W}x{H})")
