# -*- coding: utf-8 -*-
"""用本机 PowerPoint 把幻灯片逐页导成 PNG,放到 预览图/ 文件夹。只读打开,不改原文件。"""
import os, sys
import win32com.client

PPTX = os.path.abspath(r"F:\work2025\AI入门\第1节-开场-学生幻灯片.pptx")
OUTDIR = os.path.abspath(r"F:\work2025\AI入门\预览图")
os.makedirs(OUTDIR, exist_ok=True)

# 优先附着到已运行的 PowerPoint(你开着的那个);没有就新建一个
created = False
try:
    ppt = win32com.client.GetActiveObject("PowerPoint.Application")
except Exception:
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    created = True

ppt.Visible = True  # PowerPoint 自动化通常要求可见
# 只读打开(即使文件已被打开也不冲突);不弹新窗口
pres = ppt.Presentations.Open(PPTX, ReadOnly=True, Untitled=False, WithWindow=False)

n = pres.Slides.Count
for i in range(1, n + 1):
    out = os.path.join(OUTDIR, f"slide_{i:02d}.png")
    pres.Slides.Item(i).Export(out, "PNG", 1600, 900)
    print("导出", out)

pres.Close()
if created:
    ppt.Quit()
print(f"完成,共 {n} 页 ->", OUTDIR)
