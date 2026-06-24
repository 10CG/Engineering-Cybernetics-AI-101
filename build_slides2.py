# -*- coding: utf-8 -*-
"""第2节课(实操:认识/会用/造+验+优 Claude Code 的 Skill 与 Agent)学生幻灯片 + 一页 A4 带走讲义。
   可重复运行。中文引号一律用方角引号「」,避免与 Python 字符串定界符冲突。
   公共部件从第1节 build_slides.py 复制而来,两脚本各自独立。"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- 调色板(沿用第1节) ----------
BG     = RGBColor(0xFA, 0xF8, 0xF4)
INK    = RGBColor(0x1A, 0x1A, 0x1A)
RED    = RGBColor(0xD7, 0x26, 0x3D)
BLUE   = RGBColor(0x2A, 0x4D, 0x69)
GRAY   = RGBColor(0x9A, 0x96, 0x90)
LBLUE  = RGBColor(0xDD, 0xE6, 0xED)
LGRAY  = RGBColor(0xE8, 0xE5, 0xDF)
PINK   = RGBColor(0xFF, 0xD9, 0xDE)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
GREEN  = RGBColor(0x2E, 0x7D, 0x46)
AMBER  = RGBColor(0xB8, 0x7A, 0x1E)
FONT = "微软雅黑"

def set_font(run, size=None, bold=None, color=None, name=FONT):
    run.font.name = name
    if size is not None: run.font.size = Pt(size)
    if bold is not None: run.font.bold = bold
    if color is not None: run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:ea', 'a:latin', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {}); rPr.append(el)
        el.set('typeface', name)

def add_text(slide, x, y, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.0):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = line_spacing
        for text, kw in para:
            r = p.add_run(); r.text = text; set_font(r, **kw)
    return tb

def fill_bg(slide):
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb = BG

def bar(slide, x, y, w, h, color):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = color; sp.line.fill.background(); sp.shadow.inherit = False
    return sp

def rrect(slide, x, y, w, h, fill, line=None, line_w=1.5):
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None: sp.fill.background()
    else: sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None: sp.line.fill.background()
    else: sp.line.color.rgb = line; sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    return sp

def arrow(slide, x, y, w, h, txt="→", size=30, color=GRAY):
    add_text(slide, x, y, w, h, [[(txt, {"size":size,"bold":True,"color":color})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

def handson_badge(s):
    rrect(s, 11.25, 0.45, 1.65, 0.6, RED)
    add_text(s, 11.25, 0.45, 1.65, 0.6, [[("● 动手", {"size":17,"bold":True,"color":WHITE})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

def takeaway_badge(s):
    rrect(s, 11.05, 0.45, 1.85, 0.6, BLUE)
    add_text(s, 11.05, 0.45, 1.85, 0.6, [[("★ 带走", {"size":17,"bold":True,"color":WHITE})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

def title(s, runs, y=0.55, x=1.0, w=11.3, h=0.95):
    add_text(s, x, y, w, h, [runs], line_spacing=1.05)

def draw_loop(slide, top_y):
    boxes = [("给目标", BLUE), ("看反馈", BLUE), ("调方向", RED)]
    bw, bh, gap, startx = 2.9, 1.2, 0.8, 1.55
    for i,(t,c) in enumerate(boxes):
        x = startx + i*(bw+gap)
        rrect(slide, x, top_y, bw, bh, None, line=c, line_w=2.5)
        add_text(slide, x, top_y, bw, bh, [[(t, {"size":26,"bold":True,"color":c})]],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if i < 2:
            arrow(slide, x+bw, top_y, gap, bh, "→", 30, GRAY)
    add_text(slide, startx, top_y+bh+0.2, 3*bw+2*gap, 0.6,
             [[("↺  不满意?再转一圈,逼近你要的结果", {"size":16,"color":GRAY})]],
             align=PP_ALIGN.CENTER)

def card(s, x, y, w, h, fill, ttl, body, tcolor=INK, bcolor=GRAY, line=None,
         tsize=20, bsize=14, line_w=2):
    rrect(s, x, y, w, h, fill, line=line, line_w=line_w)
    runs = [[(ttl, {"size":tsize,"bold":True,"color":tcolor})]]
    if body: runs.append([(body, {"size":bsize,"color":bcolor})])
    add_text(s, x+0.22, y+0.16, w-0.44, h-0.3, runs, line_spacing=1.12)

def placeholder(s, x, y, w, h, label):
    rrect(s, x, y, w, h, WHITE, line=GRAY, line_w=1.2)
    add_text(s, x, y, w, h, [[("（截图占位）", {"size":15,"color":GRAY})],
                             [(label, {"size":13,"color":GRAY})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

def io_box(s, y, h=1.1, x0=1.6):
    items = [("输入", LBLUE, BLUE), ("AI 系统", BLUE, WHITE), ("输出", RED, WHITE)]
    bw, gap = 2.9, 0.85
    for i,(t,fc,tc) in enumerate(items):
        x = x0 + i*(bw+gap)
        rrect(s, x, y, bw, h, fc)
        add_text(s, x, y, bw, h, [[(t, {"size":24,"bold":True,"color":tc})]],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if i < 2:
            arrow(s, x+bw, y, gap, h, "→", 30, GRAY)

def draw_focus_desk(s, top=2.15):
    # 左:主对话桌面(堆满杂物,聚光灯散)
    rrect(s, 0.8, top, 5.3, 3.3, LGRAY)
    add_text(s, 0.8, top+0.18, 5.3, 0.5, [[("主对话桌面", {"size":20,"bold":True,"color":INK})]],
             align=PP_ALIGN.CENTER)
    clutter = [(1.3,top+1.0),(2.4,top+0.95),(3.6,top+1.15),(4.7,top+1.0),
               (1.7,top+1.7),(2.9,top+1.85),(4.1,top+1.7)]
    for cx,cy in clutter:
        rrect(s, cx, cy, 0.62, 0.42, WHITE, line=GRAY, line_w=1)
    add_text(s, 0.8, top+2.55, 5.3, 0.6, [[("聚光灯被摊薄 · 中间会漏", {"size":15,"bold":True,"color":RED})]],
             align=PP_ALIGN.CENTER)
    # 中:箭头
    add_text(s, 6.1, top+1.0, 1.1, 1.2, [[("只端回\n成品", {"size":14,"color":GRAY})],
                                         [("→", {"size":34,"bold":True,"color":RED})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)
    # 右:Agent 干净书桌(只一件,聚光灯聚焦)
    rrect(s, 7.2, top, 5.3, 3.3, LBLUE)
    add_text(s, 7.2, top+0.18, 5.3, 0.5, [[("Agent · 独立的干净书桌", {"size":20,"bold":True,"color":BLUE})]],
             align=PP_ALIGN.CENTER)
    rrect(s, 9.35, top+1.15, 1.0, 0.75, RED)
    add_text(s, 9.35, top+1.15, 1.0, 0.75, [[("这一件", {"size":13,"bold":True,"color":WHITE})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 7.2, top+2.55, 5.3, 0.6, [[("聚光灯只打这一件 · 专注", {"size":15,"bold":True,"color":BLUE})]],
             align=PP_ALIGN.CENTER)

def safe_save(pres, path):
    try:
        pres.save(path); print("OK saved:", path)
    except PermissionError:
        alt = path.replace(".pptx", "-new.pptx")
        pres.save(alt)
        print("原文件被占用(PowerPoint 开着),已另存:", alt)

prs = Presentation()
prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
def new_slide():
    s = prs.slides.add_slide(BLANK); fill_bg(s); return s

# ============================================================
#  段落 A · 开场 + 总纲
# ============================================================

# ===== 1 封面 =====
s = new_slide()
bar(s, 0, 0, 0.35, 7.5, RED)
add_text(s, 1.0, 1.65, 11.9, 1.7, [
    [("会提问,", {"size":52,"bold":True,"color":INK}),
     ("就是会控制", {"size":52,"bold":True,"color":RED})],
], line_spacing=1.1)
add_text(s, 1.05, 3.85, 11.5, 2.4, [
    [("钱学森:「人处理信息的能力,直接影响他控制事物的能力。」", {"size":21,"bold":True,"color":BLUE})],
    [("", {"size":9,"color":GRAY})],
    [("第2课 · 实操:今天,把问题交给你亲手造的 ", {"size":20,"color":INK}),
     ("Skill 和 Agent", {"size":20,"bold":True,"color":RED})],
    [("用 Claude Code 官方工具,让 AI 帮你造 AI 工具", {"size":16,"color":GRAY})],
], line_spacing=1.35)

# ===== 2 欠条 =====
s = new_slide()
title(s, [("先兑现第1课结尾留的「欠条」", {"size":32,"bold":True,"color":INK})])
ious = [("①","Skill → Agent","今天主菜",RED,False),
        ("②","一群 AI 协作","今天摸到边",RED,False),
        ("③","只属于你的那个 AI","留给第3课",GRAY,True)]
for i,(n,t,d,c,gray) in enumerate(ious):
    y = 2.0 + i*1.35
    rrect(s, 1.5, y, 10.3, 1.05, (LGRAY if gray else None), line=(None if gray else c), line_w=2.5)
    add_text(s, 1.85, y, 9.7, 1.05, [[(n+"  ", {"size":26,"bold":True,"color":c}),
                                       (t, {"size":24,"bold":True,"color":INK}),
                                       ("     "+d, {"size":16,"color":GRAY})]],
             anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.5, 6.65, 10.3, 0.5, [[("今天还前两件 —— 结尾再回来划掉它们", {"size":15,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ===== 3 回扣那个圈 + 痛点 =====
s = new_slide()
bar(s, 1.0, 1.0, 0.6, 0.12, RED)
title(s, [("回扣第1课:你一直在亲手转这个圈", {"size":30,"bold":True,"color":INK})], y=1.2)
draw_loop(s, 2.7)
add_text(s, 1.0, 5.8, 11.3, 0.9, [
    [("控制器 = 你(手动)。", {"size":22,"bold":True,"color":BLUE}),
     ("　但第1课也说过:上下文塞太满 → 它会分心、中间会漏。", {"size":20,"color":INK})]],
    align=PP_ALIGN.CENTER)

# ===== 4 两痛点 =====
s = new_slide()
title(s, [("两个真痛点 → 今天两样东西", {"size":32,"bold":True,"color":INK})])
card(s, 0.9, 2.0, 5.5, 3.6, LGRAY, "痛点一:累",
     "同一个活,每次都得重新跟 AI 解释一遍。", tcolor=INK, bcolor=INK, tsize=26, bsize=18)
add_text(s, 1.15, 4.4, 5.0, 1.0, [[("→ 把套路存下来 = ", {"size":20,"color":INK}),
                                    ("Skill", {"size":26,"bold":True,"color":BLUE})]])
card(s, 6.9, 2.0, 5.5, 3.6, RED, "痛点二:乱",
     "活一多、料一杂,AI 就分心、漏东西。", tcolor=WHITE, bcolor=PINK, tsize=26, bsize=18)
add_text(s, 7.15, 4.4, 5.0, 1.0, [[("→ 派个专注分身 = ", {"size":20,"color":WHITE}),
                                    ("Agent", {"size":26,"bold":True,"color":WHITE})]])
add_text(s, 0.9, 5.95, 11.5, 0.6, [[("Skill 治「累」,Agent 治「乱」 —— 这是两件不同的事。", {"size":20,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ===== 5 总纲:专注力预算 =====
s = new_slide()
title(s, [("总纲:上下文 = AI 的「专注力预算」", {"size":30,"bold":True,"color":INK})])
add_text(s, 1.0, 1.5, 11.3, 0.6, [[("控制 AI,本质就是控制它的专注力 —— 管好它的上下文里装什么。", {"size":19,"color":INK})]])
# 预算条
rrect(s, 1.0, 2.3, 11.3, 0.7, LGRAY)
rrect(s, 1.0, 2.3, 7.4, 0.7, LBLUE)
add_text(s, 1.0, 2.3, 11.3, 0.7, [[("上下文预算:有限 · 会塞满 · 塞满就漏", {"size":16,"bold":True,"color":BLUE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
card(s, 1.0, 3.4, 5.5, 1.5, LBLUE, "Skill:用时才加载",
     "平时只占一行描述 —— 省", tcolor=BLUE, bcolor=INK, tsize=21, bsize=15)
card(s, 6.8, 3.4, 5.5, 1.5, LBLUE, "Agent:另开一块干净上下文",
     "把过程隔出去 —— 隔", tcolor=BLUE, bcolor=INK, tsize=21, bsize=15)
rrect(s, 1.0, 5.25, 11.3, 1.3, None, line=RED, line_w=2.5)
add_text(s, 1.3, 5.4, 10.7, 1.0, [
    [("关键权衡:", {"size":18,"bold":True,"color":RED}),
     ("这两样本身也花上下文。", {"size":18,"color":INK})],
    [("臃肿的 Skill、塞太多的 Agent,照样塞满就漏 —— ", {"size":16,"color":GRAY}),
     ("不是越多越好。", {"size":16,"bold":True,"color":RED})],
], line_spacing=1.2)

# ===== 6 路线图 =====
s = new_slide()
title(s, [("今天三件事", {"size":34,"bold":True,"color":INK})])
roadmap = [("1","会提问","拆元问题 · 定输入/输出",BLUE),
           ("2","认识 + 会用","官方的 Skill / Agent",BLUE),
           ("3","亲手造","你自己的 Skill 和 Agent",RED)]
for i,(n,t,d,c) in enumerate(roadmap):
    x = 1.0 + i*4.0
    rrect(s, x, 2.0, 3.7, 1.8, None, line=c, line_w=2.5)
    add_text(s, x+0.25, 2.2, 3.2, 1.5, [
        [(n+"  ", {"size":26,"bold":True,"color":c}),(t, {"size":24,"bold":True,"color":INK})],
        [(d, {"size":15,"color":GRAY})],
    ], line_spacing=1.2)
rrect(s, 1.0, 4.35, 11.7, 1.5, LBLUE)
add_text(s, 1.35, 4.55, 11.0, 1.1, [
    [("带上你第1课的作业:", {"size":20,"bold":True,"color":BLUE}),
     ("你为自己的课题准备的「第一个问题」。", {"size":20,"color":INK})],
    [("今天就用它 —— 造一个只为你这个问题服务的 Skill 和 Agent。", {"size":16,"color":GRAY})],
], line_spacing=1.3)

# ============================================================
#  段落 B · 会提问
# ============================================================

# ===== 7 AI=系统 + S5 =====
s = new_slide()
title(s, [("AI 是一个「解决问题的系统」", {"size":30,"bold":True,"color":INK})])
add_text(s, 1.0, 1.45, 11.3, 0.5, [[("别当它百科 —— 当成一个系统:给输入 → 它处理 → 交付输出。", {"size":18,"color":INK})]])
io_box(s, 2.35)
rrect(s, 1.0, 4.2, 11.3, 1.35, LBLUE)
add_text(s, 1.4, 4.38, 10.5, 1.0, [
    [("「人处理信息的能力,直接影响他控制事物的能力。」", {"size":20,"bold":True,"color":BLUE})],
    [("—— 钱学森《工程控制论》序言", {"size":14,"color":GRAY})],
], line_spacing=1.2)
add_text(s, 1.0, 5.85, 11.3, 0.7, [[("你「提问」的本事 = 你处理信息的本事 = ", {"size":19,"color":INK}),
                                     ("会提问,就是会控制。", {"size":19,"bold":True,"color":RED})]])

# ===== 8 拆元问题 =====
s = new_slide()
title(s, [("想做的事 AI 接不住 —— 先拆成「元问题」", {"size":28,"bold":True,"color":INK})])
rrect(s, 4.4, 1.7, 4.5, 1.0, LGRAY)
add_text(s, 4.4, 1.7, 4.5, 1.0, [[("「帮我提高数学成绩」", {"size":20,"bold":True,"color":INK})],
                                  [("太大 · 没边界 · AI 抓瞎", {"size":13,"color":RED})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
arrow(s, 6.0, 2.75, 1.3, 0.6, "↓ 拆 ↓", 20, RED)
metas = ["把这套卷的错题弄懂","针对薄弱点出题练","排每天 10 分钟的计划"]
for i,m in enumerate(metas):
    x = 0.9 + i*4.0
    rrect(s, x, 3.5, 3.6, 1.2, LBLUE)
    add_text(s, x+0.2, 3.5, 3.2, 1.2, [[(m, {"size":17,"bold":True,"color":BLUE})]],
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
add_text(s, 0.9, 4.85, 11.5, 0.4, [[("每一个才是 AI 能解的「元问题」:小 · 清晰 · 能独立解", {"size":15,"color":GRAY})]],
         align=PP_ALIGN.CENTER)
add_text(s, 1.0, 5.6, 11.3, 0.7, [[("不会拆,AI 再强也使不上;", {"size":22,"color":INK}),
                                    ("会拆,就是会提问。", {"size":22,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ===== 9 输入输出 =====
s = new_slide()
title(s, [("好元问题的标配:说清「输入 / 输出」", {"size":28,"bold":True,"color":INK})])
add_text(s, 1.0, 1.45, 11.3, 0.5, [[("给系统定边界 = 告诉它:我给你什么(输入)、要你交付什么(输出)。", {"size":18,"color":INK})]])
rrect(s, 1.0, 2.2, 11.3, 1.0, LGRAY)
add_text(s, 1.3, 2.2, 10.7, 1.0, [[("✗  「帮我学英语」", {"size":20,"bold":True,"color":GRAY}),
                                    ("　—— 没输入、没输出,AI 只能瞎猜", {"size":16,"color":GRAY})]],
         anchor=MSO_ANCHOR.MIDDLE)
rrect(s, 1.0, 3.4, 11.3, 1.6, None, line=GREEN, line_w=2.5)
add_text(s, 1.3, 3.55, 10.7, 1.3, [
    [("✓  ", {"size":20,"bold":True,"color":GREEN}),
     ("输入", {"size":18,"bold":True,"color":BLUE}),("=我这周的 20 个生词;　", {"size":17,"color":INK}),
     ("输出", {"size":18,"bold":True,"color":RED}),("=用这些词编 100 字小故事", {"size":17,"color":INK})],
    [("　　每个词标音标 + 加粗", {"size":16,"color":INK})],
], line_spacing=1.25)
add_text(s, 1.0, 5.4, 11.3, 0.9, [
    [("钱学森:控制 = 让对象「按我们的预定要求行事」。", {"size":17,"color":GRAY})],
    [("输出,就是你的「预定要求」。", {"size":19,"bold":True,"color":RED})],
], line_spacing=1.25)

# ===== 10 两条腿 =====
s = new_slide()
title(s, [("一个元问题,两条腿帮你解", {"size":30,"bold":True,"color":INK})])
rrect(s, 4.4, 1.6, 4.5, 0.9, INK)
add_text(s, 4.4, 1.6, 4.5, 0.9, [[("一个清晰的元问题", {"size":20,"bold":True,"color":WHITE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
arrow(s, 3.0, 2.6, 3.0, 0.5, "↙ 两条腿,可单用可合用 ↘", 16, GRAY)
card(s, 1.0, 3.3, 5.5, 2.5, LBLUE, "Skill(本领)",
     "这活有固定套路、以后还会反复做 → 把套路写成一身可复用的本领。",
     tcolor=BLUE, bcolor=INK, tsize=24, bsize=16)
card(s, 6.8, 3.3, 5.5, 2.5, PINK, "Agent(专注分身)",
     "这活要专注、独立干,过程多别撑爆主对话 → 派一个分身(还能调用你的 Skill)。",
     tcolor=RED, bcolor=INK, tsize=24, bsize=16)
add_text(s, 1.0, 6.1, 11.3, 0.5, [[("两者正交、常组合 —— 不是谁升级成谁。", {"size":18,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ============================================================
#  段落 C · 认识官方的 Skill 和 Agent
# ============================================================

# ===== 11 打开看 =====
s = new_slide()
title(s, [("先打开看看官方自带的", {"size":30,"bold":True,"color":INK})])
add_text(s, 1.0, 1.45, 11.3, 0.5, [[("不用从零造 —— 官方就带了一堆。先认识、会用,再造自己的。", {"size":18,"color":INK})]])
placeholder(s, 1.0, 2.3, 5.5, 3.3, "打 /  或  /skills  → 一排现成 Skill")
placeholder(s, 6.8, 2.3, 5.5, 3.3, "打 /agents  → 一排现成 Agent")
add_text(s, 1.0, 5.8, 11.3, 0.55, [[("Skill 看 ", {"size":18,"color":INK}),("/  ·  /skills", {"size":18,"bold":True,"color":BLUE}),
                                     ("　　Agent 看 ", {"size":18,"color":INK}),("/agents", {"size":18,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)
add_text(s, 1.0, 6.45, 11.3, 0.45, [[("这一排:有的是", {"size":14,"color":GRAY}),
                                     ("内置的(开箱即用)", {"size":14,"bold":True,"color":BLUE}),
                                     (",有的是 plugin 装进来的 —— 想装更多,后面「真库」那页讲。", {"size":14,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ===== 12 Skill 是什么 =====
s = new_slide()
title(s, [("Skill 是什么(官方定义)", {"size":30,"bold":True,"color":INK})])
rrect(s, 1.0, 1.7, 11.3, 1.6, LBLUE)
add_text(s, 1.4, 1.85, 10.5, 1.3, [
    [("Skill = 可复用的指令 / 知识 / 工作流。", {"size":26,"bold":True,"color":BLUE})],
    [("Claude 需要时自己调,你也能 ", {"size":17,"color":INK}),("/名字", {"size":17,"bold":True,"color":RED}),
     (" 直接调。", {"size":17,"color":INK})],
], line_spacing=1.3)
add_text(s, 1.0, 3.7, 11.3, 1.0, [
    [("回扣第1课:这就是你上节课写的那个「错题讲解器」——", {"size":19,"color":INK})],
    [("一套固化的、可复用的做法。", {"size":22,"bold":True,"color":RED})],
], line_spacing=1.3)
rrect(s, 1.0, 5.2, 11.3, 1.2, None, line=GRAY, line_w=2)
add_text(s, 1.0, 5.2, 11.3, 1.2, [[("一个文件:上面「描述」(我是谁、何时用我)+ 下面「正文」(怎么做)", {"size":18,"color":INK})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ===== 13 Skill 巡礼 =====
s = new_slide()
title(s, [("官方内置 Skill 巡礼(各专心干一件事)", {"size":28,"bold":True,"color":INK})])
sk = [("/code-review","审你改的代码、挑 bug"),
      ("/debug","出问题时排错"),
      ("/run","把你的程序跑起来看效果"),
      ("/verify","跑一遍确认改对了"),
      ("/loop","每隔一会儿自动跑一次某件事"),
      ("/claude-api","调出官方 API 参考")]
for i,(n,d) in enumerate(sk):
    x = 1.0 + (i%3)*3.85
    y = 1.8 + (i//3)*1.5
    rrect(s, x, y, 3.6, 1.25, WHITE, line=BLUE, line_w=1.8)
    add_text(s, x+0.2, y+0.16, 3.2, 1.0, [[(n, {"size":19,"bold":True,"color":BLUE})],
                                           [(d, {"size":13,"color":INK})]], line_spacing=1.15)
add_text(s, 1.0, 5.0, 11.3, 0.6, [[("每个 Skill 都只专心干一件事 —— 这就是「本领卡」的样子。", {"size":18,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)
add_text(s, 1.0, 5.7, 11.3, 0.5, [[("(这些都是内置 Skill,开箱即用、不用装)", {"size":14,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ===== 14 Skill 按需加载 =====
s = new_slide()
title(s, [("Skill 为什么省事:按需加载", {"size":30,"bold":True,"color":INK})])
rrect(s, 1.0, 2.0, 3.3, 1.4, LGRAY)
add_text(s, 1.0, 2.0, 3.3, 1.4, [[("平时", {"size":18,"bold":True,"color":INK})],
                                  [("只记得「有这本领、何时用」", {"size":13,"color":GRAY})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
arrow(s, 4.4, 2.0, 1.4, 1.4, "用到 →", 20, RED)
rrect(s, 5.9, 1.8, 6.4, 1.8, LBLUE)
add_text(s, 5.9, 1.8, 6.4, 1.8, [[("才翻开正文", {"size":20,"bold":True,"color":BLUE})],
                                  [("完整内容这时才加载", {"size":14,"color":INK})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
add_text(s, 1.0, 4.3, 11.3, 1.0, [
    [("好处:描述常驻、几乎不占;省下来的是 AI 的「工作记忆」。", {"size":19,"color":INK})],
    [("但记住:用到了,正文照样占主桌(回扣总纲 —— 别堆太多)。", {"size":17,"color":GRAY})],
], line_spacing=1.4)

# ===== 15 Agent 是什么 =====
s = new_slide()
bar(s, 0, 0, 13.333, 0.18, RED)
title(s, [("Agent(subagent)是什么", {"size":30,"bold":True,"color":INK})], y=0.6)
rrect(s, 1.0, 1.6, 11.3, 1.5, RED)
add_text(s, 1.4, 1.75, 10.5, 1.2, [
    [("Agent = 一个专注的分身 + 一间独立的工作间。", {"size":24,"bold":True,"color":WHITE})],
    [("派它一个活,它在自己的上下文里单独干,只把结果带回主对话。", {"size":16,"color":PINK})],
], line_spacing=1.25)
add_text(s, 1.0, 3.4, 11.3, 0.7, [[("看家本事 = 帮 LLM ", {"size":22,"color":INK}),
                                    ("专注", {"size":22,"bold":True,"color":RED}),
                                    ("。", {"size":22,"color":INK})]])
add_text(s, 1.0, 4.15, 11.3, 0.7, [[("回扣第1课:主对话塞满会分心、会漏;派分身进独立空间,它只盯这一件事,主线也不被撑爆。", {"size":16,"color":GRAY})]])
add_text(s, 1.0, 5.0, 11.3, 0.5, [[("官方内置 Agent:", {"size":17,"bold":True,"color":BLUE}),
                                    ("　Explore · Plan · general-purpose · claude-code-guide", {"size":17,"color":INK})]])
add_text(s, 1.0, 5.7, 11.3, 0.7, [[("官方定义:「有独立上下文的、隔离的工作者 —— 工作单独进行,只把摘要带回。」", {"size":15,"color":GRAY})]])

# ===== 16 聚光灯 + 干净书桌 =====
s = new_slide()
title(s, [("为什么「专注」有用:聚光灯 + 干净书桌", {"size":28,"bold":True,"color":INK})], y=0.45)
draw_focus_desk(s, top=1.55)
add_text(s, 1.0, 5.05, 11.3, 0.7, [
    [("钱学森:专注 = 提升信息处理质量 → 提升控制力;缩到干净有边界的上下文,才「能控、能观测」。", {"size":15,"color":BLUE})],
])
add_text(s, 1.0, 5.75, 11.3, 0.7, [
    [("(进阶彩蛋)连模型内部也是「稀疏激活」—— 该用哪块用哪块;专注=只调动相关的部分,从芯片到工作流一个道理。", {"size":13,"color":GRAY})],
])

# ===== 17 Agent 巡礼 + 实操 =====
s = new_slide(); handson_badge(s)
title(s, [("官方内置 Agent 巡礼 + 亲手用一个", {"size":28,"bold":True,"color":INK})])
ag = [("Explore","快速翻一个文件夹/项目,找东西(只读)"),
      ("Plan","动手前先研究、出方案(只读)"),
      ("general-purpose","又要查又要改的复杂活(全工具)"),
      ("claude-code-guide","回答关于 Claude Code 的问题")]
for i,(n,d) in enumerate(ag):
    x = 1.0 + (i%2)*5.85
    y = 1.8 + (i//2)*1.25
    rrect(s, x, y, 5.6, 1.05, WHITE, line=RED, line_w=1.8)
    add_text(s, x+0.22, y+0.13, 5.2, 0.85, [[(n, {"size":18,"bold":True,"color":RED})],
                                             [(d, {"size":13,"color":INK})]], line_spacing=1.1)
rrect(s, 1.0, 4.5, 11.3, 1.85, LBLUE)
add_text(s, 1.35, 4.68, 10.6, 1.5, [
    [("现在人人用一个(都是内置 Agent,直接用、不用装):", {"size":18,"bold":True,"color":BLUE})],
    [("口令A:问 claude-code-guide「skill 和 agent 有什么区别」", {"size":16,"color":INK})],
    [("口令B:让 Explore「看看这个文件夹里有哪些东西」", {"size":16,"color":INK})],
    [("看点:它独立干完、只带一段结论回 —— 主对话没被刷屏。这就是专注 + 独立上下文。", {"size":14,"color":GRAY})],
], line_spacing=1.25)

# ===== 18 Plugin 与真库 =====
s = new_slide()
title(s, [("Plugin = 打包的 skill+agent;一键装、照着学", {"size":25,"bold":True,"color":INK})])
rrect(s, 1.0, 1.28, 11.3, 1.62, LBLUE)
add_text(s, 1.3, 1.38, 10.7, 1.45, [
    [("Plugin = 把一组 Skill + Agent(+命令)打包成一个「盒子」;一个市场 = 一排盒子。", {"size":15,"bold":True,"color":BLUE})],
    [("官方插件库:", {"size":14,"color":INK}),("claude-plugins-official", {"size":14,"bold":True,"color":BLUE}),
     ("　—— Anthropic 官方精选,装插件就从这儿装。", {"size":13,"color":GRAY})],
    [("装一个试试:", {"size":14,"color":INK}),
     ("/plugin install skill-creator@claude-plugins-official", {"size":14,"bold":True,"color":RED}),
     ("　← 装完,你的 skill 就能跑 A/B", {"size":12,"color":GRAY})],
], line_spacing=1.3)
rrect(s, 1.0, 3.12, 5.5, 0.48, BLUE)
add_text(s, 1.0, 3.12, 5.5, 0.48, [[("官方(Anthropic)", {"size":15,"bold":True,"color":WHITE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
off = [("anthropics/skills","官方 Agent Skills 大全"),
       ("anthropics/claude-plugins-official","官方插件市场(就上面那个)"),
       ("anthropics/knowledge-work-plugins","各行业知识工作插件")]
for i,(n,d) in enumerate(off):
    y = 3.7 + i*0.72
    add_text(s, 1.1, y, 5.4, 0.68, [[("· "+n, {"size":14,"bold":True,"color":BLUE})],
                                     [("  "+d, {"size":11,"color":GRAY})]], line_spacing=1.02)
rrect(s, 6.85, 3.12, 5.45, 0.48, RED)
add_text(s, 6.85, 3.12, 5.45, 0.48, [[("社区(GitHub 优秀库)", {"size":15,"bold":True,"color":WHITE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
com = [("hesreallyhim/awesome-claude-code","最全的精选清单"),
       ("VoltAgent/awesome-claude-code-subagents","150+ 分类好的 subagent"),
       ("travisvn/awesome-claude-skills","精选 Skill 清单")]
for i,(n,d) in enumerate(com):
    y = 3.7 + i*0.72
    add_text(s, 6.95, y, 5.35, 0.68, [[("· "+n, {"size":13,"bold":True,"color":RED})],
                                       [("  "+d, {"size":11,"color":GRAY})]], line_spacing=1.02)
add_text(s, 1.0, 6.1, 11.3, 0.5, [[("最 AI 原生的学法:看现成的好例子 → 照着改成你的。", {"size":17,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ===== 19 两维度表 =====
s = new_slide()
title(s, [("Skill ✕ Agent:两个维度,不是升级", {"size":28,"bold":True,"color":INK})])
rows = [("","Skill(能力维度)","Agent(专注维度)"),
        ("一句话","可复用的本领/手册","专注分身 + 独立工作间"),
        ("治什么","治「累」(别每次重教)","治「乱」(专注、不撑爆主线)"),
        ("比喻","墙上的菜谱","只做一道菜的专注厨师"),
        ("上下文","加进主对话","自己独立的上下文,只带摘要回"),
        ("文件","skills/名/SKILL.md","agents/名.md")]
ry, rh = 1.55, 0.72
for i,(a,b,c) in enumerate(rows):
    head = (i==0)
    rrect(s, 1.0, ry+i*rh, 2.6, rh, (INK if head else LGRAY))
    rrect(s, 3.6, ry+i*rh, 4.45, rh, (BLUE if head else LBLUE))
    rrect(s, 8.05, ry+i*rh, 4.45, rh, (RED if head else PINK))
    tc = WHITE if head else INK
    add_text(s, 1.05, ry+i*rh, 2.5, rh, [[(a, {"size":13,"bold":True,"color":tc})]], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(s, 3.75, ry+i*rh, 4.2, rh, [[(b, {"size":(15 if head else 14),"bold":head,"color":(WHITE if head else BLUE)})]], anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 8.2, ry+i*rh, 4.2, rh, [[(c, {"size":(15 if head else 14),"bold":head,"color":(WHITE if head else RED)})]], anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 6.05, 11.5, 0.9, [
    [("一个 Agent 可调用若干 Skill —— 是搭档,不是取代。", {"size":17,"bold":True,"color":INK})],
    [("且都占上下文,不是越多越好。", {"size":15,"color":RED})],
], line_spacing=1.2)

# ============================================================
#  段落 D · AI 原生造法 + 验证优化
# ============================================================

# ===== 20 AI 原生造法关键 =====
s = new_slide()
title(s, [("造法的关键:别手写,让 AI 帮你起草", {"size":29,"bold":True,"color":INK})])
add_text(s, 1.0, 1.5, 11.3, 1.0, [
    [("最 AI 原生的方式:", {"size":20,"bold":True,"color":RED}),
     ("你描述「我要个什么工具」→ Claude 帮你起草 → 你读、改、再跑。", {"size":20,"color":INK})],
    [("你不用背格式 —— 看 AI 生成的成品,反过来就学会了格式。", {"size":17,"color":GRAY})],
], line_spacing=1.35)
draw_loop(s, 3.4)
add_text(s, 1.0, 6.25, 11.3, 0.6, [[("用一个 AI,造另一个 AI 工具 —— 钱学森:用机器智能装备起来的人,更高超。", {"size":17,"bold":True,"color":BLUE})]],
         align=PP_ALIGN.CENTER)

# ===== 21 /agents Generate 流程 =====
s = new_slide()
title(s, [("造 Agent 的官方工具:/agents → Generate with Claude", {"size":25,"bold":True,"color":INK})])
steps = [("1","/agents → 新建","选项目级 / 用户级"),
         ("2","Generate with Claude","用大白话描述你要的分身"),
         ("3","Claude 自动生成","name + 描述 + 系统提示"),
         ("4","选工具 / 模型","只读?可写?用哪个模型"),
         ("5","保存 → 试一下","跑一个真活看看")]
for i,(n,t,d) in enumerate(steps):
    y = 1.7 + i*0.96
    rrect(s, 1.0, y, 0.8, 0.8, RED)
    add_text(s, 1.0, y, 0.8, 0.8, [[(n, {"size":24,"bold":True,"color":WHITE})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 2.0, y, 10.3, 0.8, [[(t+"　", {"size":20,"bold":True,"color":INK}),
                                      (d, {"size":15,"color":GRAY})]], anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 6.55, 11.3, 0.6, [[("你只管说清「要什么」,格式和提示词,AI 替你写。", {"size":18,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ===== 22 造 Skill =====
s = new_slide()
title(s, [("造 Skill 的 AI 原生法:让 Claude 帮你写", {"size":28,"bold":True,"color":INK})])
rrect(s, 1.0, 1.7, 6.0, 3.6, LBLUE)
add_text(s, 1.3, 1.9, 5.5, 3.2, [
    [("对 Claude 说:", {"size":18,"bold":True,"color":BLUE})],
    [("「帮我做一个『错题讲解器』skill,", {"size":16,"color":INK})],
    [("铁规矩是:先不给答案、", {"size":16,"color":INK})],
    [("一次只给一个提示。」", {"size":16,"color":INK})],
    [("", {"size":8,"color":INK})],
    [("→ 它起草 SKILL.md → 你改铁规矩 → 跑。", {"size":15,"color":GRAY})],
], line_spacing=1.3)
rrect(s, 7.3, 1.7, 5.0, 3.6, WHITE, line=GRAY, line_w=1.5)
add_text(s, 7.55, 1.9, 4.5, 3.2, [
    [("生成的 SKILL.md", {"size":15,"bold":True,"color":GRAY})],
    [("---", {"size":13,"color":GRAY})],
    [("name: cuoti-jiangjie", {"size":13,"color":BLUE})],
    [("description: 错题讲解器…", {"size":13,"color":BLUE})],
    [("---", {"size":13,"color":GRAY})],
    [("# 错题讲解器", {"size":14,"bold":True,"color":INK})],
    [("铁规矩 / 步骤 / 语气…", {"size":13,"color":INK})],
], line_spacing=1.25)
add_text(s, 1.0, 5.6, 11.3, 0.6, [[("没头绪?拿第1课的「错题讲解器」让 Claude 改成你的科目。", {"size":17,"color":INK})]],
         align=PP_ALIGN.CENTER)

# ===== 23 验证 =====
s = new_slide()
title(s, [("验证:它「触发了」≠ 它「做对了」", {"size":29,"bold":True,"color":INK})])
add_text(s, 1.0, 1.45, 11.3, 0.5, [[("看到 skill 被触发,只说明 AI 找到了它,不代表它干对了。要分开量两件事:", {"size":17,"color":INK})]])
card(s, 1.0, 2.15, 5.5, 1.1, LBLUE, "① 该触发时,它触发吗?", "", tcolor=BLUE, tsize=19)
card(s, 6.8, 2.15, 5.5, 1.1, PINK, "② 触发了,输出对吗?", "", tcolor=RED, tsize=19)
rrect(s, 1.0, 3.5, 11.3, 2.9, None, line=BLUE, line_w=2)
add_text(s, 1.35, 3.65, 10.6, 2.6, [
    [("Skill 有现成工具 —— 官方 ", {"size":18,"color":INK}),("skill-creator", {"size":18,"bold":True,"color":BLUE}),
     (" 插件:", {"size":18,"color":INK})],
    [("  /plugin install skill-creator@claude-plugins-official", {"size":14,"color":GRAY})],
    [("· 写测试用例(一组输入 + 期望)", {"size":16,"color":INK})],
    [("· 每个用例在独立上下文里跑(又是「专注」)", {"size":16,"color":INK})],
    [("· 打分(对照期望逐条 pass/fail)", {"size":16,"color":INK})],
    [("· 出 HTML 报告(逐条看输出、记反馈,下一轮接着用)", {"size":16,"color":INK})],
], line_spacing=1.3)

# ===== 24 A/B 优化 =====
s = new_slide()
title(s, [("优化:A/B 盲测,用数据确认「真的改好了」", {"size":27,"bold":True,"color":INK})])
opt = [("基准对比","带 skill vs 不带:比 pass率 / 时间 / token"),
       ("A/B 盲测","两个版本盲测对比,确认这次改真的是改进"),
       ("描述调优","量「该触发/不该触发」命中率,帮你改 description")]
for i,(t,d) in enumerate(opt):
    y = 1.6 + i*0.95
    rrect(s, 1.0, y, 11.3, 0.82, LBLUE)
    add_text(s, 1.3, y, 10.7, 0.82, [[(t+"　", {"size":18,"bold":True,"color":BLUE}),
                                       (d, {"size":15,"color":INK})]], anchor=MSO_ANCHOR.MIDDLE)
rrect(s, 1.0, 4.55, 11.3, 0.85, None, line=AMBER, line_w=2)
add_text(s, 1.3, 4.55, 10.7, 0.85, [[("诚实的不对称:", {"size":16,"bold":True,"color":AMBER}),
                                      ("Skill 有现成评测工具;Agent 目前没有 —— 靠 /agents 改了立即生效 + 手动迭代。", {"size":15,"color":INK})]],
         anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 5.65, 11.3, 0.9, [
    [("验证 = 看反馈 = 钱学森的「能观测性」(他说它「有决定性意义」)。", {"size":17,"color":BLUE})],
    [("控制一个系统,先得能「看见」它好不好;A/B,就是控制变量做实验。", {"size":17,"bold":True,"color":RED})],
], line_spacing=1.25)

# ===== 25 课间 =====
s = new_slide()
bar(s, 0, 3.45, 13.333, 0.05, LGRAY)
add_text(s, 1.0, 2.4, 11.3, 1.2, [[("课间休息 · 5 分钟", {"size":44,"bold":True,"color":INK})]], align=PP_ALIGN.CENTER)
add_text(s, 1.0, 4.0, 11.3, 0.8, [[("回来干最爽的:用 AI 帮你造一个只听你的、专注的「数字分身」", {"size":22,"color":RED})]], align=PP_ALIGN.CENTER)

# ============================================================
#  段落 E · 动手(主菜):用你自己的问题
# ============================================================

# ===== 26 动手① Skill =====
s = new_slide(); handson_badge(s)
title(s, [("动手① 用 AI 原生法做你自己的 Skill", {"size":28,"bold":True,"color":INK})])
rrect(s, 1.0, 1.7, 11.3, 1.2, LBLUE)
add_text(s, 1.35, 1.7, 10.6, 1.2, [[("拿出你第1课的作业 —— ", {"size":18,"color":INK}),
                                     ("你为自己课题准备的那个问题。", {"size":18,"bold":True,"color":BLUE})]],
         anchor=MSO_ANCHOR.MIDDLE)
three = [("1  说","对 Claude 说:帮我做一个『…』的 skill,铁规矩是…"),
         ("2  读","读它生成的 SKILL.md —— 顺便就学会了格式"),
         ("3  改","把铁规矩 / 何时算干完 改成你要的,保存、跑")]
for i,(t,d) in enumerate(three):
    y = 3.15 + i*1.05
    rrect(s, 1.0, y, 11.3, 0.92, None, line=RED, line_w=2)
    add_text(s, 1.35, y, 10.6, 0.92, [[(t+"　", {"size":20,"bold":True,"color":RED}),
                                        (d, {"size":16,"color":INK})]], anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 6.55, 11.3, 0.5, [[("(进阶)装 skill-creator,给你的 skill 写一条测试、跑一次 A/B。", {"size":14,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ===== 27 动手② 总览 =====
s = new_slide(); handson_badge(s)
title(s, [("动手② 用 /agents 造一个专注 Agent,接上你的 Skill", {"size":25,"bold":True,"color":INK})])
rrect(s, 1.0, 1.75, 11.3, 1.5, PINK)
add_text(s, 1.35, 1.9, 10.6, 1.2, [
    [("产物:agents/ 下一个能跑的专注分身,", {"size":18,"bold":True,"color":RED})],
    [("调用你动手①的 Skill,你派它一个活,它在自己上下文专注干完、带结果回。", {"size":16,"color":INK})],
], line_spacing=1.25)
add_text(s, 1.0, 3.5, 11.3, 0.6, [[("选题 = 你自己的课题。", {"size":20,"bold":True,"color":BLUE}),
                                    ("（老师的范例:错题辅导分身;你做你自己的。）", {"size":15,"color":GRAY})]])
egs = ["错题辅导分身","背单词陪练分身","作文打磨分身","旅行规划分身","资料速读分身"]
for i,m in enumerate(egs):
    x = 1.0 + (i%3)*3.85
    y = 4.3 + (i//3)*0.95
    rrect(s, x, y, 3.6, 0.78, LGRAY)
    add_text(s, x, y, 3.6, 0.78, [[(m, {"size":15,"bold":True,"color":INK})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ===== 28 造 Agent 六步 =====
s = new_slide()
title(s, [("造 Agent · 六步(用官方 Generate with Claude)", {"size":26,"bold":True,"color":INK})])
six = [("0","先想清「输入 / 输出」","派给它什么、要它带回什么"),
       ("1","/agents → Generate with Claude","用大白话描述(把输入/输出说进去)"),
       ("2","收窄「它专注的一件事」","改生成的 description / 系统提示,别贪多"),
       ("3","让它调用你的 Skill","系统提示里点名「用 错题讲解器」"),
       ("4","选工具 / 模型","只读还是可写?用哪个模型?"),
       ("5","保存 → 派它跑 → 调","")]
for i,(n,t,d) in enumerate(six):
    y = 1.55 + i*0.82
    hi = (i==0 or i==1)
    rrect(s, 1.0, y, 0.75, 0.68, (RED if hi else BLUE))
    add_text(s, 1.0, y, 0.75, 0.68, [[(n, {"size":20,"bold":True,"color":WHITE})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 1.95, y, 10.4, 0.68, [[(t+"　", {"size":18,"bold":True,"color":INK}),
                                        (d, {"size":14,"color":GRAY})]], anchor=MSO_ANCHOR.MIDDLE)

# ===== 29 派出去调 =====
s = new_slide()
title(s, [("派出去,然后「调」", {"size":30,"bold":True,"color":INK})], y=0.5)
draw_loop(s, 1.55)
add_text(s, 1.0, 4.0, 11.3, 0.9, [
    [("派它真实的活(连输入)→ 看它在自己书桌专注干完、只端结果回。", {"size":18,"color":INK})],
    [("不满意?别重写 —— 让 Claude 帮你改 description / 收窄它专注的一件事,再派。", {"size":18,"bold":True,"color":RED})],
], line_spacing=1.3)
rrect(s, 1.0, 5.6, 11.3, 1.2, LGRAY)
add_text(s, 1.3, 5.72, 10.7, 1.0, [
    [("巡场:", {"size":15,"bold":True,"color":RED}),
     ("角色太杂→砍到一件事;　description 不准→叫不动它;", {"size":15,"color":INK})],
    [("　　　不调 skill→查写法;　高手→加多个 Skill。", {"size":15,"color":INK})],
], line_spacing=1.2)

# ===== 30 高手加餐 =====
s = new_slide()
title(s, [("高手加餐(可选)", {"size":30,"bold":True,"color":INK})])
card(s, 1.0, 1.9, 11.3, 1.5, LBLUE, "① 让你的 Agent 调用多个 Skill",
     "一个员工,一摞技能卡。", tcolor=BLUE, bcolor=INK, tsize=22, bsize=16)
card(s, 1.0, 3.7, 11.3, 1.7, PINK, "② 拆元问题 → 派多个 Agent,各专注一块",
     "主对话当总指挥 —— 这正是「会提问·拆元问题」的兑现,也摸到了「协作」的边。",
     tcolor=RED, bcolor=INK, tsize=22, bsize=16)
add_text(s, 1.0, 5.75, 11.3, 0.6, [[("你今天造的那 1 个 Agent,就是一支队伍里的 1 个成员。", {"size":18,"bold":True,"color":INK})]],
         align=PP_ALIGN.CENTER)

# ===== 31 收束错题例子(老师范例) =====
s = new_slide()
title(s, [("范例收束:Skill + Agent 怎么搭", {"size":29,"bold":True,"color":INK})])
card(s, 1.0, 1.8, 5.5, 2.6, LBLUE, "Skill「错题讲解器」",
     "可复用的讲题套路 —— 先不给答案、一次一个提示。", tcolor=BLUE, bcolor=INK, tsize=21, bsize=15)
card(s, 6.8, 1.8, 5.5, 2.6, PINK, "Agent「错题辅导分身」",
     "专注弄完一整套卷、调用那个 Skill、只把「错因小结」带回主对话。",
     tcolor=RED, bcolor=INK, tsize=21, bsize=15)
add_text(s, 1.0, 4.7, 11.3, 0.6, [[("8 道题的过程没撑爆主线 —— 这就是专注的好处。", {"size":17,"color":GRAY})]],
         align=PP_ALIGN.CENTER)
add_text(s, 1.0, 5.5, 11.3, 0.9, [[("本领(Skill)+ 专注(Agent),合起来才顺手 —— ", {"size":21,"bold":True,"color":INK}),
                                    ("而且都是 AI 帮你造的。", {"size":21,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ============================================================
#  段落 F · 学生展示 + 进阶
# ============================================================

# ===== 32 动手③ 展示 =====
s = new_slide(); handson_badge(s)
title(s, [("动手③ 展示", {"size":32,"bold":True,"color":INK})])
add_text(s, 1.0, 2.2, 11.3, 2.0, [
    [("点 2–3 位同学,当众派自己的 Agent 干一个活。", {"size":24,"color":INK})],
    [("", {"size":12,"color":INK})],
    [("「看你的专注分身自己干完、带结果回。」", {"size":26,"bold":True,"color":RED})],
], line_spacing=1.4)

# ===== 33 PK vs 收敛审计 =====
s = new_slide()
title(s, [("两种「找出错」的方法:PK  vs  收敛审计", {"size":27,"bold":True,"color":INK})])
add_text(s, 1.0, 1.4, 11.3, 0.5, [[("第1课:让 Claude vs DeepSeek 吵架、你当裁判。第2课更进一步:一队 agent 多轮互审、自动收敛。", {"size":15,"color":INK})]])
rows = [("","第1课:两模型 PK","第2课:Agent Team 收敛审计"),
        ("参与者","2 个不同大模型","一队 agent(讨论组/挑战组)"),
        ("多样性来自","不同模型(脑子不同)","不同立场(提案 vs 找茬)"),
        ("轮次","一次/少数轮","多轮自动迭代"),
        ("谁判断结束","你(当裁判)","系统自己(与上轮一致+无异议)"),
        ("控制论原理","多传感器交叉验证","反馈迭代→收敛到不动点(自动控制)")]
ry, rh = 2.05, 0.6
for i,(a,b,c) in enumerate(rows):
    head = (i==0)
    rrect(s, 1.0, ry+i*rh, 2.4, rh, (INK if head else LGRAY))
    rrect(s, 3.4, ry+i*rh, 4.4, rh, (BLUE if head else LBLUE))
    rrect(s, 7.8, ry+i*rh, 4.7, rh, (RED if head else PINK))
    add_text(s, 1.05, ry+i*rh, 2.3, rh, [[(a, {"size":12,"bold":True,"color":(WHITE if head else INK)})]], anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    add_text(s, 3.55, ry+i*rh, 4.15, rh, [[(b, {"size":(13 if head else 12),"bold":head,"color":(WHITE if head else BLUE)})]], anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 7.95, ry+i*rh, 4.45, rh, [[(c, {"size":(13 if head else 12),"bold":head,"color":(WHITE if head else RED)})]], anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 5.9, 11.5, 0.9, [
    [("收敛审计 = 自己看反馈、重新组织、收敛到稳态 = 钱学森「自动控制系统」。", {"size":15,"bold":True,"color":RED})],
    [("它也是「验证」的另一条路:不止靠工具(A/B),还能靠一队 agent 反复互审。", {"size":14,"color":GRAY})],
], line_spacing=1.2)

# ===== 34 收敛审计 Prompt =====
s = new_slide(); takeaway_badge(s)
title(s, [("Agent Team 收敛审计:用你自己的问题跑", {"size":26,"bold":True,"color":INK})])
rrect(s, 0.7, 1.45, 12.0, 5.2, WHITE, line=BLUE, line_w=1.8)
add_text(s, 0.95, 1.6, 11.5, 5.0, [
    [("【任务】对以下问题做多轮收敛审计,直到结论稳定、经得起反驳:《填入你的问题》", {"size":14,"bold":True,"color":INK})],
    [("【循环规则】重复「每一轮」,直到同时满足两个收敛条件才停止,停止时给出最终结论:", {"size":14,"color":INK})],
    [("　① 本轮『讨论组』的统一建议,与上一轮完全一致;　② 『挑战组』提不出有效反对。", {"size":13,"color":INK})],
    [("　防死循环:最多 8 轮;仍未收敛则输出当前最稳建议 + 尚存分歧。", {"size":13,"color":GRAY})],
    [("【每一轮】", {"size":14,"bold":True,"color":RED})],
    [("　1. 创建一个 agent team(用若干 subagent),分两组:讨论组(提出/打磨建议)、挑战组(对抗式审查、找漏洞)。", {"size":13,"color":INK})],
    [("　2. 本轮输入 = 上一轮『讨论组建议』+『挑战组反对』(第一轮则输入原始问题)。", {"size":13,"color":INK})],
    [("　3. 讨论组:在上一轮基础上集体讨论,产出一份『本轮统一建议』(分条列出,便于逐条对比)。", {"size":13,"color":INK})],
    [("　4. 挑战组:提出不同意见/反例,并判断讨论方向是否跑偏;若跑偏,明确指出并拉回。", {"size":13,"color":INK})],
    [("　5. 本轮小结:统一建议 / 挑战组反对 / 是否跑偏 / 与上一轮的差异。", {"size":13,"color":INK})],
    [("【最终结论】稳定建议、被驳回的选项及原因、达成共识的关键依据。", {"size":14,"bold":True,"color":BLUE})],
], line_spacing=1.22)
add_text(s, 0.7, 6.8, 12.0, 0.4, [[("老师先跑一次,看它几轮后自己稳定下来;再换成你的问题跑。", {"size":13,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ============================================================
#  段落 G · 收尾
# ============================================================

# ===== 35 大回顾 =====
s = new_slide()
title(s, [("今天其实只学了一条龙", {"size":30,"bold":True,"color":INK})])
chain = ["想做的事","拆元问题(定输入/输出)","Skill / Agent","让 AI 起草→你调","一队 agent 互审到收敛"]
for i,c in enumerate(chain):
    y = 1.8 + i*0.92
    rrect(s, 2.0, y, 9.3, 0.72, (RED if i==len(chain)-1 else LBLUE))
    add_text(s, 2.0, y, 9.3, 0.72, [[(c, {"size":18,"bold":True,"color":(WHITE if i==len(chain)-1 else BLUE)})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if i < len(chain)-1:
        arrow(s, 2.0, y+0.72, 9.3, 0.2, "↓", 16, GRAY)
add_text(s, 1.0, 6.5, 11.3, 0.6, [[("Skill 治累、Agent 治乱,底层管专注力;造法靠 AI 原生,验证靠工具 + agent 收敛。", {"size":15,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ===== 36 钱学森兑现 =====
s = new_slide()
bar(s, 0, 0, 13.333, 0.18, RED)
title(s, [("钱学森,今天兑现了三句", {"size":30,"bold":True,"color":INK})], y=0.6)
qs = [("提问 = 控制","「处理信息的能力,直接影响控制事物的能力。」",BLUE),
      ("分工 + 专注 = 系统工程","把大任务拆成专注、可控可观测的子系统。",BLUE),
      ("造工具装备自己 = 更高超","「由机器智能装备起来的人,更有作为、更高超!」",RED)]
for i,(t,d,c) in enumerate(qs):
    y = 1.7 + i*1.4
    rrect(s, 1.0, y, 11.3, 1.2, None, line=c, line_w=2)
    add_text(s, 1.35, y+0.12, 10.6, 1.0, [
        [(t, {"size":20,"bold":True,"color":c})],
        [(d, {"size":15,"color":INK})],
    ], line_spacing=1.15)
add_text(s, 1.0, 6.1, 11.3, 0.7, [[("从第1课「当裁判」,到今天「当指挥 + 当工匠」。", {"size":18,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ===== 37 划欠条 + 带走 =====
s = new_slide()
bar(s, 1.0, 0.7, 0.6, 0.12, RED)
title(s, [("划掉欠条,清点战利品", {"size":30,"bold":True,"color":INK})], y=0.9)
ck = [("✓","Skill → Agent(做掉)",GREEN),
      ("✓","一群 AI 协作(摸到边)",GREEN),
      ("○","只属于你的 AI(下次)",GRAY)]
for i,(m,t,c) in enumerate(ck):
    add_text(s, 1.1, 1.95+i*0.62, 5.4, 0.55, [[(m+"  ", {"size":20,"bold":True,"color":c}),
                                                (t, {"size":18,"color":INK})]])
add_text(s, 1.0, 3.95, 5.6, 0.5, [[("带走的战利品:", {"size":18,"bold":True,"color":BLUE})]])
loot = ["你做的一个 Skill","你用 /agents 造的一个 Agent","一套提问法(拆元问题·定输入输出)","收敛审计 Prompt"]
for i,m in enumerate(loot):
    add_text(s, 1.2, 4.55+i*0.55, 5.4, 0.5, [[("✓  "+m, {"size":15,"color":INK})]])
rrect(s, 7.0, 1.95, 5.5, 4.7, RED)
add_text(s, 7.3, 2.25, 4.9, 4.2, [
    [("下次专门干:", {"size":20,"bold":True,"color":WHITE})],
    [("·  只属于你的那一个 AI", {"size":17,"color":WHITE})],
    [("   (记忆 + 你的 Skill + 你的 Agent)", {"size":13,"color":PINK})],
    [("·  让 Agent 队伍真正跑起来", {"size":17,"color":WHITE})],
    [("·  接你真实的资料(RAG)", {"size":17,"color":WHITE})],
], line_spacing=1.5)

# ===== 38 结尾大字 =====
s = new_slide()
bar(s, 0, 0, 0.35, 7.5, RED)
add_text(s, 1.0, 1.9, 11.6, 2.6, [
    [("20 年后,AI 替每个人干活 ——", {"size":34,"bold":True,"color":INK})],
    [("区别只在:你会不会", {"size":34,"bold":True,"color":INK}),
     ("提问、指挥得动它", {"size":34,"bold":True,"color":RED}),
     ("。", {"size":34,"bold":True,"color":INK})],
], line_spacing=1.25)
add_text(s, 1.05, 5.0, 11.2, 0.9, [[("今天,你已经站在指挥位上了。", {"size":24,"bold":True,"color":BLUE})]])

print("总页数:", len(prs.slides._sldIdLst))
safe_save(prs, r"F:\work2025\AI入门\第2节-动手-学生幻灯片.pptx")

# ============================================================
#  一页 A4 带走讲义
# ============================================================
h = Presentation()
h.slide_width = Inches(8.27); h.slide_height = Inches(11.69)
hs = h.slides.add_slide(h.slide_layouts[6]); fill_bg(hs)
bar(hs, 0, 0, 8.27, 0.25, RED)
add_text(hs, 0.6, 0.45, 7.1, 1.0, [
    [("会用 AI = 会提问 + 会分工", {"size":24,"bold":True,"color":INK})],
    [("—— 亲手造你自己的 Skill 与 Agent(Claude Code 第2课)", {"size":13,"color":GRAY})],
], line_spacing=1.2)
# 一条龙
add_text(hs, 0.6, 1.65, 7.1, 0.5, [[("① 一条龙", {"size":16,"bold":True,"color":RED})]])
add_text(hs, 0.6, 2.1, 7.1, 0.9, [
    [("想做的事 → 拆元问题(定输入/输出)→ Skill / Agent → 让 AI 起草→你调 → 一队 agent 互审到收敛", {"size":12,"color":INK})],
], line_spacing=1.25)
# 两维度
add_text(hs, 0.6, 3.0, 7.1, 0.5, [[("② 两个维度(不是升级)", {"size":16,"bold":True,"color":RED})]])
rrect(hs, 0.6, 3.5, 3.45, 1.5, LBLUE)
add_text(hs, 0.8, 3.62, 3.05, 1.3, [
    [("Skill = 可复用本领", {"size":13,"bold":True,"color":BLUE})],
    [("治「累」· 用时才加载", {"size":12,"color":INK})],
    [("skills/名/SKILL.md", {"size":11,"color":GRAY})],
], line_spacing=1.2)
rrect(hs, 4.25, 3.5, 3.45, 1.5, PINK)
add_text(hs, 4.45, 3.62, 3.05, 1.3, [
    [("Agent = 专注分身", {"size":13,"bold":True,"color":RED})],
    [("治「乱」· 独立上下文", {"size":12,"color":INK})],
    [("agents/名.md", {"size":11,"color":GRAY})],
], line_spacing=1.2)
add_text(hs, 0.6, 5.05, 7.1, 0.4, [[("一个 Agent 可调用若干 Skill;两样都占上下文,别贪多。", {"size":11,"color":GRAY})]])
# 造法
add_text(hs, 0.6, 5.55, 7.1, 0.5, [[("③ AI 原生造 + 验 + 优", {"size":16,"bold":True,"color":RED})]])
add_text(hs, 0.6, 6.0, 7.1, 1.0, [
    [("· 造 Agent:/agents → Generate with Claude(描述→AI 起草→你调)", {"size":12,"color":INK})],
    [("· 造 Skill:对 Claude 说「帮我做一个…的 skill」", {"size":12,"color":INK})],
    [("· 验证:它触发了 ≠ 它做对了 —— skill-creator 写测试、A/B 盲测", {"size":12,"color":INK})],
], line_spacing=1.3)
# 收敛 prompt
add_text(hs, 0.6, 7.2, 7.1, 0.5, [[("④ 收敛审计 Prompt(带走即用)", {"size":16,"bold":True,"color":RED})]])
rrect(hs, 0.6, 7.65, 7.1, 2.5, WHITE, line=BLUE, line_w=1.2)
add_text(hs, 0.8, 7.78, 6.7, 2.3, [
    [("循环执行,直到①讨论组建议与上轮完全一致 且 ②挑战组无有效反对,才停、给最终结论(最多8轮)。", {"size":11,"color":INK})],
    [("每一轮:建一个 agent team(若干 subagent),分讨论组(提案)/挑战组(找茬+查跑偏);", {"size":11,"color":INK})],
    [("输入=上轮建议+反对;讨论组出分条统一建议;挑战组提反例并判断有没有跑偏;记与上轮的差异。", {"size":11,"color":INK})],
    [("最终结论:稳定建议 + 被驳回项及原因 + 共识依据。", {"size":11,"bold":True,"color":BLUE})],
], line_spacing=1.25)
rrect(hs, 0.6, 10.35, 7.1, 1.0, None, line=INK, line_w=1.5)
add_text(hs, 0.85, 10.45, 6.6, 0.8, [
    [("一句话带走:", {"size":14,"bold":True,"color":RED}),
     ("Skill 治累、Agent 治乱;", {"size":13,"color":INK})],
    [("会提问 + 让 AI 帮你造工具 = 更高超的人。", {"size":13,"bold":True,"color":INK})],
], line_spacing=1.2)
safe_save(h, r"F:\work2025\AI入门\第2节-带走讲义-A4.pptx")
