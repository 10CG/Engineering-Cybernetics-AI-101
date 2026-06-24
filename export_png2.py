# -*- coding: utf-8 -*-
"""第2节:用本机 PowerPoint 把幻灯片逐页导成 PNG,放到 预览图/ 文件夹(只读打开)。"""
import os
import win32com.client

PPTX = os.path.abspath(r"F:\work2025\AI入门\第2节-动手-学生幻灯片.pptx")
OUTDIR = os.path.abspath(r"F:\work2025\AI入门\预览图")
os.makedirs(OUTDIR, exist_ok=True)

try:
    ppt = win32com.client.GetActiveObject("PowerPoint.Application")
    created = False
except Exception:
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    created = True

ppt.Visible = True
pres = ppt.Presentations.Open(PPTX, ReadOnly=True, Untitled=False, WithWindow=False)
n = pres.Slides.Count
for i in range(1, n + 1):
    out = os.path.join(OUTDIR, f"s2_{i:02d}.png")
    pres.Slides.Item(i).Export(out, "PNG", 1600, 900)
pres.Close()
if created:
    ppt.Quit()
print(f"完成,共 {n} 页 ->", OUTDIR)
