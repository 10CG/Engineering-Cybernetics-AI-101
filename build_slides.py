# -*- coding: utf-8 -*-
"""生成 第1节开场 学生幻灯片(.pptx)+ 一页带走讲义(.pptx)。可重复运行。
   内容里的引用一律用中文方角引号「」,避免与 Python 字符串定界符冲突。"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- 调色板 ----------
BG     = RGBColor(0xFA, 0xF8, 0xF4)
INK    = RGBColor(0x1A, 0x1A, 0x1A)
RED    = RGBColor(0xD7, 0x26, 0x3D)
BLUE   = RGBColor(0x2A, 0x4D, 0x69)
GRAY   = RGBColor(0x9A, 0x96, 0x90)
LBLUE  = RGBColor(0xDD, 0xE6, 0xED)
LGRAY  = RGBColor(0xE8, 0xE5, 0xDF)
PINK   = RGBColor(0xFF, 0xD9, 0xDE)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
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

def handson_badge(s):
    rrect(s, 11.25, 0.45, 1.65, 0.6, RED)
    add_text(s, 11.25, 0.45, 1.65, 0.6, [[("● 动手", {"size":17,"bold":True,"color":WHITE})]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

def draw_loop(slide, top_y):
    boxes = [("给目标", BLUE), ("看反馈", BLUE), ("调方向", RED)]
    bw, bh, gap, startx = 2.9, 1.2, 0.8, 1.55
    for i,(t,c) in enumerate(boxes):
        x = startx + i*(bw+gap)
        rrect(slide, x, top_y, bw, bh, None, line=c, line_w=2.5)
        add_text(slide, x, top_y, bw, bh, [[(t, {"size":26,"bold":True,"color":c})]],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if i < 2:
            add_text(slide, x+bw, top_y, gap, bh, [[("→", {"size":30,"bold":True,"color":GRAY})]],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, startx, top_y+bh+0.2, 3*bw+2*gap, 0.6,
             [[("↺  不满意?再转一圈,逼近你要的结果", {"size":16,"color":GRAY})]],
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

# ===== S1 封面 =====
s = new_slide()
bar(s, 0, 0, 0.35, 7.5, RED)
add_text(s, 1.0, 1.7, 11.9, 2.6, [
    [("20 年后回看今天,", {"size":46,"bold":True,"color":INK})],
    [("我们真的", {"size":46,"bold":True,"color":INK}),
     ("看懂 AI", {"size":46,"bold":True,"color":RED}),
     (" 了吗?", {"size":46,"bold":True,"color":INK})],
], line_spacing=1.15)
add_text(s, 1.05, 4.7, 11.2, 1.4, [
    [("借钱学森的一把尺,重新打量你天天在用的 AI", {"size":22,"bold":True,"color":BLUE})],
    [("不教你怎么用,先帮你看懂", {"size":18,"color":GRAY})],
], line_spacing=1.3)

# ===== S2 一个问题:三档寿命光谱 =====
s = new_slide()
add_text(s, 0.7, 0.7, 12.0, 0.9, [[("20 年后回头看,", {"size":34,"bold":True,"color":INK}),
                                    ("AI 会是哪一种?", {"size":34,"bold":True,"color":RED})]])
# 三张卡:(标题, [两行说明], 填充, 标题色, 说明色, 手色)
# (标题, 依赖度关键词, 举例, 填充, 标题色, 关键词色, 举例色, 手色)
cards = [("一阵风",   "一两年就忘了", "热闹过,没人再提",     LGRAY, INK,   INK,   GRAY, INK),
         ("一件好工具", "可有可无",     "有了方便,没了照样过", LBLUE, BLUE,  INK,   GRAY, BLUE),
         ("一个新时代", "再也离不开",   "像电、像网,回不去",   RED,   WHITE, WHITE, PINK, WHITE)]
cw, cgap, x0, cy, ch = 3.6, 0.57, 0.7, 1.85, 3.6
for i,(t,key,eg,fc,tc,kc,ec,hc) in enumerate(cards):
    x = x0 + i*(cw+cgap)
    rrect(s, x, cy, cw, ch, fc)
    add_text(s, x+0.2, cy+0.3,  cw-0.4, 0.8, [[(t,   {"size":24,"bold":True,"color":tc})]], align=PP_ALIGN.CENTER)
    add_text(s, x+0.2, cy+1.25, cw-0.4, 0.8, [[(key, {"size":23,"bold":True,"color":kc})]], align=PP_ALIGN.CENTER)
    add_text(s, x+0.2, cy+2.15, cw-0.4, 0.6, [[(eg,  {"size":14,"color":ec})]], align=PP_ALIGN.CENTER)
    add_text(s, x+0.2, cy+ch-0.8, cw-0.4, 0.7, [[("✋", {"size":28,"color":hc})]], align=PP_ALIGN.CENTER)
add_text(s, 0.7, cy+ch+0.15, 11.93, 0.5, [[("越往右 —— 你越离不开它   ──────►", {"size":15,"color":GRAY})]],
         align=PP_ALIGN.CENTER)
add_text(s, 0.7, 6.85, 11.93, 0.4, [[("先凭直觉选一个,记住它 —— 待会儿见分晓", {"size":15,"color":GRAY})]],
         align=PP_ALIGN.CENTER)

# ===== S3 标尺 标题 =====
s = new_slide()
bar(s, 1.0, 1.2, 0.6, 0.12, RED)
add_text(s, 1.0, 1.4, 11.3, 1.0, [[("① 先要一把尺", {"size":40,"bold":True,"color":INK})]])
add_text(s, 1.0, 2.6, 11.3, 1.0, [
    [("光靠感觉没用 —— 今天震撼,明天就麻木。", {"size":24,"color":INK})],
    [("这把尺,钱学森 1978 年就造好了。", {"size":24,"color":INK})],
], line_spacing=1.4)

# ===== S4 标尺 内容 + 技术革命时间线 =====
s = new_slide()
add_text(s, 1.0, 0.55, 11.3, 0.8, [[("一把尺,两种东西", {"size":28,"bold":True,"color":INK})]])
rrect(s, 1.0, 1.5, 5.5, 2.4, LGRAY)
add_text(s, 1.3, 1.75, 4.9, 2.0, [
    [("技术革新", {"size":28,"bold":True,"color":BLUE})],
    [("= 小改进(持续、渐进)", {"size":21,"color":INK})],
    [("手机摄像头每年清晰一点", {"size":15,"color":GRAY})],
], line_spacing=1.3)
rrect(s, 6.9, 1.5, 5.5, 2.4, RED)
add_text(s, 7.2, 1.75, 4.9, 2.0, [
    [("技术革命", {"size":28,"bold":True,"color":WHITE})],
    [("= 让生产力「飞跃」", {"size":21,"bold":True,"color":WHITE})],
    [("把社会推到一个新阶段", {"size":15,"color":PINK})],
], line_spacing=1.3)
# 从古至今的技术革命时间线
add_text(s, 1.0, 4.15, 11.3, 0.5, [[("AI 不是凭空蹦出来的 —— 它是技术革命这条线上,", {"size":18,"color":INK}),
                                      ("最新的一环", {"size":18,"bold":True,"color":RED}),(":", {"size":18,"color":INK})]])
tl = [("蒸汽机","1780s",LBLUE,BLUE,GRAY), ("电力","1880s",LBLUE,BLUE,GRAY),
      ("计算机","1940s",LBLUE,BLUE,GRAY), ("AI","今天 · 我们在这",RED,WHITE,PINK)]
tlw, tlgap, tx0, ty, tlh = 2.3, 0.67, 1.0, 4.95, 1.05
for i,(nm,yr,fc,tc,yc) in enumerate(tl):
    x = tx0 + i*(tlw+tlgap)
    rrect(s, x, ty, tlw, tlh, fc)
    add_text(s, x, ty+0.12, tlw, 0.55, [[(nm, {"size":20,"bold":True,"color":tc})]], align=PP_ALIGN.CENTER)
    add_text(s, x, ty+0.62, tlw, 0.35, [[(yr, {"size":12,"color":yc})]], align=PP_ALIGN.CENTER)
    if i < 3:
        add_text(s, x+tlw, ty, tlgap, tlh, [[("→", {"size":26,"bold":True,"color":GRAY})]],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 6.55, 11.3, 0.5, [[("(蒸汽机、电力是毛泽东举的例,计算机是钱学森讲的)", {"size":13,"color":GRAY})]])
add_text(s, 1.0, 7.0, 11.3, 0.4, [[("↑ 你开场那一票:一阵风=炒作　·　好工具=技术革新　·　新时代=技术革命",
                                     {"size":14,"color":RED})]])

# ===== 梯子 =====
RUNGS = [("①  力","机器接管 → 蒸汽机 · 电力"),
         ("②  感官","机器接管 → 传感器 · 摄像头"),
         ("③  手","机器接管 → 机械臂 · 执行机构"),
         ("④  判断 / 决策","")]
LX, LW, RUNG_H, GAP, BOTTOM_Y = 3.6, 6.1, 1.05, 0.18, 6.45

def draw_ladder(slide, active, top_override=None, top_detail=None):
    for i in range(4):
        y = BOTTOM_Y - RUNG_H - i*(RUNG_H+GAP)
        key, detail = RUNGS[i]
        if i == 3 and top_override is not None:
            key = "④  判断 / 决策"; detail = top_detail or ""
        if i < active-1:   fill, kc, dc = LBLUE, BLUE, BLUE
        elif i == active-1: fill, kc, dc = RED, WHITE, PINK
        else:              fill, kc, dc = None, GRAY, GRAY
        rrect(slide, LX, y, LW, RUNG_H, fill, line=(None if fill else LGRAY), line_w=2)
        runs0 = [(key, {"size":26,"bold":True,"color":kc})]
        if i == 3 and top_override is not None:
            runs0.append(("   ← " + top_override, {"size":26,"bold":True,"color":kc}))
        runs = [runs0]
        if detail: runs.append([(detail, {"size":15,"color":dc})])
        add_text(slide, LX+0.35, y, LW-0.7, RUNG_H, runs, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)

def ladder_slide(title_runs, active, top_override=None, top_detail=None, note=None):
    s = new_slide()
    add_text(s, 1.0, 0.55, 11.3, 1.1, title_runs, line_spacing=1.05)
    draw_ladder(s, active, top_override, top_detail)
    add_text(s, 0.7, 1.9, 2.6, 4.4, [
        [("每一次", {"size":18,"color":GRAY})],
        [("技术革命", {"size":20,"bold":True,"color":INK})],
        [("人都把一种能力", {"size":18,"color":GRAY})],
        [("交给机器 ↑", {"size":18,"color":GRAY})],
    ], line_spacing=1.4)
    if note:
        add_text(s, 1.0, 6.5, 11.5, 0.8, [[(note[0], note[1])]], line_spacing=1.2)
    return s

# ===== S5 梯子 intro(桥+规律+钱学森金句+钩子)=====
s = new_slide()
bar(s, 1.0, 0.8, 0.6, 0.12, RED)
add_text(s, 1.0, 0.95, 11.3, 0.9, [[("② 尺之外,再上一架梯子", {"size":34,"bold":True,"color":INK})]])
add_text(s, 1.0, 1.9, 11.3, 0.9, [
    [("尺,量出一项技术「有多大」;", {"size":20,"color":GRAY})],
    [("但它没回答 —— 这一次,它到底动了人的「", {"size":20,"color":GRAY}),
     ("什么", {"size":20,"bold":True,"color":RED}),
     ("」?", {"size":20,"color":GRAY})],
], line_spacing=1.35)
add_text(s, 1.0, 2.95, 11.3, 1.6, [
    [("那条线上的蒸汽机、计算机……说到底,都是人造的「机器」,替我们干活。", {"size":17,"color":GRAY})],
    [("钱学森看穿一条规律:每一次技术革命,", {"size":24,"bold":True,"color":INK})],
    [("都是把人的一种能力,", {"size":24,"bold":True,"color":INK}),("交给机器去替自己做。", {"size":24,"bold":True,"color":RED})],
], line_spacing=1.3)
rrect(s, 1.0, 4.85, 11.3, 1.3, LBLUE)
add_text(s, 1.4, 5.02, 10.5, 1.0, [
    [("「人处理信息的能力,直接影响他控制事物的能力。」", {"size":20,"bold":True,"color":BLUE})],
    [("—— 钱学森《工程控制论》序言", {"size":14,"color":GRAY})],
], line_spacing=1.2)
add_text(s, 1.0, 6.45, 11.3, 0.7, [
    [("人把能力一样一样交出去,最后还剩下什么?", {"size":19,"bold":True,"color":INK}),
     ("   ↓ 一级一级往上看", {"size":17,"color":RED})],
])

# ===== S6-S8 =====
ladder_slide([[("梯子:第一级 —— ", {"size":26,"bold":True,"color":INK}),("力", {"size":26,"bold":True,"color":RED})]], 1)
ladder_slide([[("第二级 —— ", {"size":26,"bold":True,"color":INK}),("感官", {"size":26,"bold":True,"color":RED})]], 2)
ladder_slide([[("第三级 —— ", {"size":26,"bold":True,"color":INK}),("手", {"size":26,"bold":True,"color":RED})]], 3)

# ===== S9 判断 ??? =====
ladder_slide([[("第四级 —— ", {"size":26,"bold":True,"color":INK}),
               ("判断", {"size":26,"bold":True,"color":RED}),
               (":这一格被谁补上了?", {"size":26,"bold":True,"color":INK})]],
             4, top_override="???", top_detail="1978:控制决定「还得由人直接作出」",
             note=("提问:力、感官、手都交出去了 —— 唯独「判断」还在人手里。今天呢?", {"size":17,"color":GRAY}))

# ===== S10 判断 AI =====
ladder_slide([[("第四级 —— ", {"size":26,"bold":True,"color":INK}),
               ("判断", {"size":26,"bold":True,"color":RED}),
               (",这一次轮到了 ", {"size":26,"bold":True,"color":INK}),
               ("AI", {"size":26,"bold":True,"color":RED})]],
             4, top_override="AI", top_detail="★ 我们正在经历的这一格",
             note=("判断 = 处理信息、做决定。钱学森说:谁掌握它,谁就掌握控制 —— 这一次,这把钥匙交给了 AI。", {"size":17,"color":RED}))

# ===== S11 维纳 =====
s = new_slide()
bar(s, 0, 0, 13.333, 0.18, BLUE)
add_text(s, 1.0, 0.7, 11.3, 0.7, [[("机器接管「判断」之后,人会变好还是变废?", {"size":22,"bold":True,"color":INK})]])
add_text(s, 1.0, 1.5, 11.3, 0.6, [[("1978 年,两位顶级科学家就吵起来了 —— 先听悲观的一方:", {"size":18,"color":GRAY})]])
rrect(s, 1.0, 2.5, 11.3, 3.2, LBLUE)
add_text(s, 1.6, 2.9, 10.1, 2.0, [
    [("「现在的工业革命,在于", {"size":30,"color":INK}),
     ("人脑的贬值", {"size":34,"bold":True,"color":BLUE}),(",", {"size":30,"color":INK})],
    [("常规性的判断作用,将要萎缩。」", {"size":30,"color":INK})],
], line_spacing=1.25)
add_text(s, 1.6, 5.05, 10.1, 0.6, [[("—— 维纳(控制论奠基人),1947", {"size":18,"bold":True,"color":BLUE})]])

# ===== S12 钱学森 =====
s = new_slide()
bar(s, 0, 0, 13.333, 0.18, RED)
add_text(s, 1.0, 1.1, 11.3, 0.6, [[("—— 再听乐观的一方:", {"size":18,"color":GRAY})]])
rrect(s, 1.0, 2.1, 11.3, 3.4, RED)
add_text(s, 1.6, 2.6, 10.1, 2.2, [
    [("「由计算机和机器智能", {"size":30,"color":WHITE})],
    [("装备起来的人,已经成为", {"size":30,"color":WHITE})],
    [("更有作为、更高超的人!」", {"size":36,"bold":True,"color":WHITE})],
], line_spacing=1.2)
add_text(s, 1.6, 4.95, 10.1, 0.6, [[("—— 钱学森《工程控制论》序言,1978", {"size":18,"bold":True,"color":PINK})]])

# ===== S13 收束 =====
s = new_slide()
bar(s, 1.0, 1.0, 0.6, 0.12, RED)
add_text(s, 1.0, 1.2, 11.3, 1.4, [
    [("人脑会", {"size":34,"bold":True,"color":INK}),("贬值", {"size":34,"bold":True,"color":BLUE}),
     (",还是变得", {"size":34,"bold":True,"color":INK}),("更高超", {"size":34,"bold":True,"color":RED}),
     ("?", {"size":34,"bold":True,"color":INK})],
])
add_text(s, 1.0, 2.7, 11.3, 1.0, [
    [("答案不在 AI —— ", {"size":28,"color":INK}),("取决于你怎么用它。", {"size":28,"bold":True,"color":RED})],
])
add_text(s, 1.0, 4.1, 11.3, 0.7, [[("今天两个半小时,搞清楚三件事:", {"size":22,"bold":True,"color":INK})]])
for i,(num,word,desc,c) in enumerate([
    ("1","认识","它到底是什么",BLUE),
    ("2","学习","它内部分几层",BLUE),
    ("3","使用","怎么用,做「更高超的人」",RED)]):
    x = 1.0 + i*4.0
    rrect(s, x, 5.0, 3.7, 1.6, None, line=c, line_w=2)
    add_text(s, x+0.25, 5.15, 3.2, 1.3, [
        [(num+"  ", {"size":24,"bold":True,"color":c}),(word, {"size":24,"bold":True,"color":INK})],
        [(desc, {"size":15,"color":GRAY})],
    ], line_spacing=1.2)

# ============================================================
#  0:15 – 2:30 各章节配套幻灯片(接在开场 13 页之后)
# ============================================================

# ===== S14 翻车:幻觉 =====
s = new_slide()
bar(s, 0, 0, 13.333, 0.18, BLUE)
add_text(s, 1.0, 0.9, 11.3, 0.7, [[("AI 有多蠢:它会", {"size":30,"bold":True,"color":INK}),
                                    ("一本正经地编", {"size":30,"bold":True,"color":RED})]])
rrect(s, 1.0, 2.2, 11.3, 1.7, LBLUE)
add_text(s, 1.0, 2.2, 11.3, 1.7, [[("幻觉   hallucination", {"size":40,"bold":True,"color":BLUE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 4.35, 11.3, 0.8, [[("没有答案时,它也会顺出一段「最像答案」的话 —— 不是骗你,是被设计成必须接话", {"size":18,"color":INK})]])
rrect(s, 1.0, 5.4, 11.3, 1.2, None, line=RED, line_w=2)
add_text(s, 1.0, 5.4, 11.3, 1.2, [[("铁律:事实 · 数字 · 人名 · 引用 · 链接 —— 必须自己核", {"size":24,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ===== S15 主线:控制论闭环 =====
s = new_slide()
bar(s, 1.0, 1.0, 0.6, 0.12, RED)
add_text(s, 1.0, 1.2, 11.3, 0.8, [[("用 AI 的本质 = 控制一个系统", {"size":30,"bold":True,"color":INK})]])
draw_loop(s, 2.9)
add_text(s, 1.0, 5.7, 11.3, 1.0, [[("你不是在「问」AI,你是在「控制」一个系统", {"size":26,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER)

# ===== S16 动手① 五轮 =====
s = new_slide(); handson_badge(s)
add_text(s, 1.0, 0.8, 9.5, 0.8, [[("动手① 自己转一圈", {"size":32,"bold":True,"color":INK})]])
add_text(s, 1.0, 1.7, 11.3, 0.6, [[("让它写你的自我介绍 —— 每一轮只加一个要求,看它怎么变", {"size":18,"color":GRAY})]])
rounds = [("1","帮我写一段自我介绍","光秃秃的目标"),
          ("2","我是高二学生,喜欢篮球和编程,写给新同学","加身份"),
          ("3","语气幽默点,50 字以内","加风格"),
          ("4","改成三个短句,适合发班级群","加格式"),
          ("5","你觉得还缺什么能让人记住我?给建议别直接改","让它当军师")]
for i,(n,cmd,tag) in enumerate(rounds):
    y = 2.5 + i*0.85
    add_text(s, 1.0, y, 11.3, 0.8, [[(n+"   ", {"size":20,"bold":True,"color":RED}),
                                      (cmd, {"size":19,"color":INK}),
                                      ("    （"+tag+"）", {"size":15,"color":GRAY})]])

# ===== S17 四层总览 =====
s = new_slide()
add_text(s, 1.0, 0.5, 11.3, 0.8, [[("把 AI 拆开看:四层(开一家餐厅)", {"size":30,"bold":True,"color":INK})]])
# 每层标上"它回答什么问题",harness 与 应用 的区别就一目了然
layers = [("④ 应用","那道菜(干哪件事):聊天、写代码、搜索、客服……",False),
          ("③ harness","厨房(怎么让它能干活):记忆 / 工具 / 查资料  ★今天重点",True),
          ("② 模型","厨师的本事(脑子多强):GPT、Claude、DeepSeek 这些「型号」",False),
          ("① 数据","食材(用什么练的):海量文字",False)]
for i,(k,d,hi) in enumerate(layers):
    y = 1.45 + i*1.12
    rrect(s, 2.2, y, 9.0, 0.92, RED if hi else LGRAY)
    add_text(s, 2.5, y, 8.4, 0.92, [[(k+"    ", {"size":22,"bold":True,"color":(WHITE if hi else INK)}),
                                      (d, {"size":15,"color":(PINK if hi else GRAY)})]],
             anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 6.05, 11.3, 1.2, [
    [("两层别搞混:", {"size":15,"bold":True,"color":RED}),
     ("harness = 让它「能干活」(记忆/工具);　应用 = 把能力「端到一个场景」(聊天/写代码/客服)", {"size":15,"color":INK})],
    [("同一个厨房 + 厨师,能开出风格不同的店。 ", {"size":14,"color":GRAY}),
     ("(「Claude」「ChatGPT」既是产品名、也是型号名,别和模型层搞混)", {"size":14,"color":GRAY})],
], line_spacing=1.3)

# ===== S18 数据&模型 两句 =====
s = new_slide()
add_text(s, 1.0, 0.8, 11.3, 0.8, [[("两个「原来如此」", {"size":30,"bold":True,"color":INK})]])
rrect(s, 1.0, 2.0, 11.3, 1.9, LGRAY)
add_text(s, 1.4, 2.25, 10.5, 1.5, [
    [("垃圾进,垃圾出", {"size":26,"bold":True,"color":BLUE})],
    [("数据有偏见 / 有错误,AI 就有偏见 / 有错误 —— 它是照人类的镜子", {"size":18,"color":INK})],
], line_spacing=1.3)
rrect(s, 1.0, 4.4, 11.3, 2.0, RED)
add_text(s, 1.4, 4.7, 10.5, 1.6, [
    [("创造力,和幻觉,是一回事", {"size":26,"bold":True,"color":WHITE})],
    [("它存的是「规律」不是数据库 —— 所以能写出没见过的句子,也会一本正经地编", {"size":18,"color":PINK})],
], line_spacing=1.3)

# ===== S19 harness 上下文与局限 =====
s = new_slide()
add_text(s, 1.0, 0.7, 11.3, 0.8, [[("厨房这层最关键:", {"size":28,"bold":True,"color":INK}),
                                    ("上下文 = 工作记忆", {"size":28,"bold":True,"color":RED})]])
rrect(s, 1.0, 1.9, 11.3, 1.4, LBLUE)
add_text(s, 1.0, 1.9, 11.3, 1.4, [[("强:1M ≈ 70 多万汉字 —— 一次端进好几本书", {"size":26,"bold":True,"color":BLUE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 3.7, 11.3, 0.6, [[("但工作记忆有边界 —— 这是局限,不是你不会用:", {"size":18,"color":GRAY})]])
limits = [("一关对话就忘","新开对话,它完全不认识你"),
          ("塞太满,中间会漏","上下文越满,中间越容易被忽略"),
          ("不会算、会编、有知识截止日","这些治不好,记住即可")]
for i,(a,b) in enumerate(limits):
    y = 4.5 + i*0.72
    add_text(s, 1.2, y, 11.0, 0.65, [[("·  "+a+"   ", {"size":19,"bold":True,"color":INK}),
                                       ("—— "+b, {"size":16,"color":GRAY})]])

# ===== S20 记忆三层 =====
s = new_slide()
add_text(s, 1.0, 0.7, 11.3, 0.8, [[("它怎么「记住」你?记忆三层", {"size":30,"bold":True,"color":INK})]])
mem = [("短期","上下文 —— 这次对话里的(关掉就没)",LGRAY,INK),
       ("长期","写进文件 —— 存成文件,下次还能读到   ★",RED,WHITE),
       ("按需","检索 / 联网 —— 用时去翻资料(RAG)",LGRAY,INK)]
for i,(k,d,fc,tc) in enumerate(mem):
    y = 1.9 + i*1.05
    rrect(s, 1.5, y, 10.3, 0.9, fc)
    add_text(s, 1.8, y, 9.7, 0.9, [[(k+"    ", {"size":24,"bold":True,"color":tc}),
                                     (d, {"size":18,"color":tc})]], anchor=MSO_ANCHOR.MIDDLE)
rrect(s, 1.5, 5.4, 10.3, 1.1, None, line=RED, line_w=2.5)
add_text(s, 1.5, 5.4, 10.3, 1.1, [[("AI 不是记性好,是有人帮它管理了记忆", {"size":26,"bold":True,"color":RED})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ===== S21 动手② 三连 =====
s = new_slide(); handson_badge(s)
add_text(s, 1.0, 0.8, 9.5, 0.8, [[("动手② 三连验证", {"size":32,"bold":True,"color":INK})]])
demos = [("1","1M 上下文","喂一本书 → 考细节(强)/ 问书里没有的(看它幻觉)"),
         ("2","换个脑子","CC Switch 切 Claude↔DeepSeek:同一个壳,换个模型"),
         ("3","让它记住你","改一行 CLAUDE.md → 新开对话它却认识你了")]
for i,(n,t,d) in enumerate(demos):
    y = 2.1 + i*1.5
    rrect(s, 1.0, y, 11.3, 1.25, LBLUE)
    add_text(s, 1.4, y, 10.5, 1.25, [[(n+"   ", {"size":26,"bold":True,"color":RED}),
                                       (t, {"size":24,"bold":True,"color":INK})],
                                      [(d, {"size":17,"color":BLUE})]],
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

# ===== S22 课间 =====
s = new_slide()
bar(s, 0, 3.45, 13.333, 0.05, LGRAY)
add_text(s, 1.0, 2.4, 11.3, 1.2, [[("课间休息 · 5 分钟", {"size":44,"bold":True,"color":INK})]], align=PP_ALIGN.CENTER)
add_text(s, 1.0, 4.0, 11.3, 0.8, [[("回来干最爽的:让两个 AI 吵架 + 造一个你自己的工具", {"size":22,"color":RED})]], align=PP_ALIGN.CENTER)

# ===== S23 多模型辩论 =====
s = new_slide()
add_text(s, 1.0, 0.7, 11.3, 0.8, [[("让两个 AI 吵架,你当裁判", {"size":30,"bold":True,"color":INK})]])
rrect(s, 0.8, 2.0, 5.4, 3.2, RED)
add_text(s, 1.1, 2.4, 4.8, 2.5, [
    [("Claude", {"size":28,"bold":True,"color":WHITE})],
    [("乐观派 · 钱学森", {"size":18,"color":PINK})],
    [("「AI 让人更高超」", {"size":22,"bold":True,"color":WHITE})],
], line_spacing=1.4)
rrect(s, 7.1, 2.0, 5.4, 3.2, BLUE)
add_text(s, 7.4, 2.4, 4.8, 2.5, [
    [("DeepSeek", {"size":28,"bold":True,"color":WHITE})],
    [("悲观派 · 维纳", {"size":18,"color":RGBColor(0xCF,0xDD,0xE8)})],
    [("「AI 让人脑贬值」", {"size":22,"bold":True,"color":WHITE})],
], line_spacing=1.4)
add_text(s, 6.2, 3.2, 0.9, 0.8, [[("VS", {"size":24,"bold":True,"color":GRAY})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 1.0, 5.6, 11.3, 1.0, [[("你 = 裁判", {"size":30,"bold":True,"color":RED}),
                                    (":让它们互相挑刺,你下最终判断", {"size":20,"color":INK})]],
         align=PP_ALIGN.CENTER)

# ===== S24 裁判三问 =====
s = new_slide()
add_text(s, 1.0, 0.9, 11.3, 0.8, [[("你是裁判,不是观众", {"size":30,"bold":True,"color":INK})]])
qs = [("哪一条最有说服力?","为什么?"),
      ("哪一方在编例子 / 偷换概念?","抓它的幻觉"),
      ("只能信一条,你信哪条?","你下判断")]
for i,(q,d) in enumerate(qs):
    y = 2.3 + i*1.4
    add_text(s, 1.2, y, 11.0, 1.2, [[(str(i+1)+". ", {"size":26,"bold":True,"color":RED}),
                                      (q, {"size":26,"bold":True,"color":INK})],
                                     [("    "+d, {"size":17,"color":GRAY})]], line_spacing=1.2)

# ===== S25 Skill 概念 =====
s = new_slide()
add_text(s, 1.0, 0.6, 11.3, 0.8, [[("Skill = 把好用法,固化成一个按钮", {"size":30,"bold":True,"color":INK})]])
draw_loop(s, 1.9)
add_text(s, 1.0, 4.4, 11.3, 0.6, [[("↓  你调顺手的那一套动作,写成文件", {"size":18,"color":GRAY})]], align=PP_ALIGN.CENTER)
rrect(s, 2.5, 5.1, 8.3, 1.3, RED)
add_text(s, 2.5, 5.1, 8.3, 1.3, [[("Skill = 一个可复用的「控制器」", {"size":26,"bold":True,"color":WHITE})]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ===== S26 Skill 长什么样 =====
s = new_slide()
add_text(s, 1.0, 0.7, 11.3, 0.8, [[("Skill 长什么样?就一个文件", {"size":30,"bold":True,"color":INK})]])
rrect(s, 1.0, 2.0, 11.3, 1.9, LBLUE)
add_text(s, 1.4, 2.25, 10.5, 1.5, [
    [("① 描述(上面几行)", {"size":24,"bold":True,"color":BLUE})],
    [("告诉 AI:我是谁、什么时候该用我", {"size":18,"color":INK})],
], line_spacing=1.3)
rrect(s, 1.0, 4.4, 11.3, 1.9, LGRAY)
add_text(s, 1.4, 4.65, 10.5, 1.5, [
    [("② 步骤(下面正文)", {"size":24,"bold":True,"color":INK})],
    [("告诉 AI:被叫起来之后,一步步该怎么干", {"size":18,"color":INK})],
], line_spacing=1.3)
add_text(s, 1.0, 6.5, 11.3, 0.5, [[("不是写代码 —— 是用大白话,把好用法写成说明书", {"size":18,"color":RED})]], align=PP_ALIGN.CENTER)

# ===== S27 动手③ 选题+三步 =====
s = new_slide(); handson_badge(s)
add_text(s, 1.0, 0.8, 9.5, 0.8, [[("动手③ 做一个属于你的工具", {"size":30,"bold":True,"color":INK})]])
add_text(s, 1.0, 1.8, 5.8, 0.6, [[("选一个(对你有用的):", {"size":18,"bold":True,"color":BLUE})]])
menu = ["错题讲解器(先别给答案)","英语陪练(只用我会的词)","作文教练(只点评不代写)",
        "起名助手(5 个 + 寓意)","每日总结器(口述→三条)","吐槽役 / 夸夸役"]
for i,m in enumerate(menu):
    add_text(s, 1.2, 2.5+i*0.62, 5.6, 0.55, [[("·  "+m, {"size":17,"color":INK})]])
add_text(s, 7.0, 1.8, 5.5, 0.6, [[("三步搞定:", {"size":18,"bold":True,"color":RED})]])
steps = [("1  起名 + 写描述","什么场景用我"),
         ("2  写「铁规矩」","2-3 条不可违反的"),
         ("3  写步骤","1→2→3 怎么干"),
         ("4  跑起来,不满意就调","给目标→看反馈→调方向")]
for i,(a,b) in enumerate(steps):
    y = 2.5 + i*0.95
    add_text(s, 7.2, y, 5.3, 0.9, [[(a, {"size":19,"bold":True,"color":INK})],
                                    [("    "+b, {"size":15,"color":GRAY})]], line_spacing=1.1)

# ===== S28 收尾 闭环回顾 =====
s = new_slide()
add_text(s, 1.0, 0.6, 11.3, 0.8, [[("今天其实只讲了一件事", {"size":30,"bold":True,"color":INK})]])
draw_loop(s, 1.7)
add_text(s, 1.0, 3.7, 11.3, 0.6, [[("从调一句话,到造一个工具 —— 同一个动作,越用越大", {"size":18,"color":GRAY})]], align=PP_ALIGN.CENTER)
items = [("动手①","调一句话"),("动手②","调它的记忆"),
         ("辩论","调一群 AI、自己当裁判"),("动手③","把好套路固化成工具")]
for i,(a,b) in enumerate(items):
    y = 4.5 + i*0.6
    add_text(s, 2.5, y, 9.5, 0.55, [[(a+"   ", {"size":18,"bold":True,"color":RED}),
                                      ("→   "+b, {"size":18,"color":INK})]])

# ===== S29 收尾 带走 + 钩子 =====
s = new_slide()
bar(s, 1.0, 0.7, 0.6, 0.12, RED)
add_text(s, 1.0, 0.9, 11.3, 0.8, [[("你站哪一边?", {"size":30,"bold":True,"color":INK})]])
add_text(s, 1.0, 1.9, 11.3, 0.7, [[("贬值,还是更高超 —— 不取决于 AI,取决于你是当裁判,还是当甩手掌柜", {"size":18,"color":INK})]])
add_text(s, 1.0, 2.9, 5.6, 0.6, [[("带走的战利品:", {"size":20,"bold":True,"color":BLUE})]])
loot = ["一个你造的 Skill","一页带走讲义","一个词:幻觉","一句话:AI 不是记性好…"]
for i,m in enumerate(loot):
    add_text(s, 1.2, 3.6+i*0.6, 5.4, 0.55, [[("✓  "+m, {"size":17,"color":INK})]])
rrect(s, 7.0, 2.9, 5.5, 3.3, RED)
add_text(s, 7.3, 3.25, 4.9, 2.8, [
    [("下次专门干:", {"size":20,"bold":True,"color":WHITE})],
    [("·  Skill → Agent", {"size":18,"color":WHITE})],
    [("·  一群 AI 自动协作", {"size":18,"color":WHITE})],
    [("·  只属于你的那一个 AI", {"size":18,"color":WHITE})],
], line_spacing=1.5)

print("总页数:", len(prs.slides._sldIdLst))
safe_save(prs, r"F:\work2025\AI入门\第1节-开场-学生幻灯片.pptx")

# ========== 一页 A4 带走讲义 ==========
h = Presentation()
h.slide_width = Inches(8.27); h.slide_height = Inches(11.69)
hs = h.slides.add_slide(h.slide_layouts[6]); fill_bg(hs)
bar(hs, 0, 0, 8.27, 0.25, RED)
add_text(hs, 0.6, 0.5, 7.1, 1.0, [
    [("AI 是炒作,还是技术革命?", {"size":26,"bold":True,"color":INK})],
    [("—— 用钱学森的一把尺给 AI 定位(1978→今天)", {"size":13,"color":GRAY})],
], line_spacing=1.2)
add_text(hs, 0.6, 1.7, 7.1, 0.5, [[("① 一把尺", {"size":17,"bold":True,"color":RED})]])
add_text(hs, 0.6, 2.15, 7.1, 0.9, [
    [("技术革新", {"size":15,"bold":True,"color":BLUE}),(" = 小改进(渐进)    ", {"size":14,"color":INK}),
     ("技术革命", {"size":15,"bold":True,"color":RED}),(" = 让生产力「飞跃」、把社会推向新阶段", {"size":14,"color":INK})],
    [("钱学森点名三大技术革命:核能 · 电子计算机 · 航天 —— AI 正从这条线长出来", {"size":12,"color":GRAY})],
], line_spacing=1.3)
add_text(hs, 0.6, 3.35, 7.1, 0.5, [[("② 一架梯子:每次革命,人把一项能力交给机器", {"size":17,"bold":True,"color":RED})]])
mini = [("④ 判断/决策","← AI  ★我们正经历这一格",RED,WHITE),
        ("③ 手","← 机械臂 · 执行机构",LBLUE,BLUE),
        ("② 感官","← 传感器 · 摄像头",LBLUE,BLUE),
        ("① 力","← 蒸汽机 · 电力",LBLUE,BLUE)]
for i,(k,d,fc,tc) in enumerate(mini):
    y = 3.9 + i*0.78
    rrect(hs, 0.6, y, 7.1, 0.68, fc)
    add_text(hs, 0.85, y, 6.6, 0.68, [[(k, {"size":15,"bold":True,"color":tc}),("   "+d, {"size":12,"color":tc})]],
             anchor=MSO_ANCHOR.MIDDLE)
add_text(hs, 0.6, 7.2, 7.1, 0.5, [[("③ 同一件事,两种判断(1978)", {"size":17,"bold":True,"color":RED})]])
rrect(hs, 0.6, 7.7, 3.45, 1.5, LBLUE)
add_text(hs, 0.8, 7.85, 3.05, 1.2, [
    [("维纳:", {"size":13,"bold":True,"color":BLUE})],
    [("「人脑的贬值,常规判断将萎缩」", {"size":12,"color":INK})],
], line_spacing=1.15)
rrect(hs, 4.25, 7.7, 3.45, 1.5, RED)
add_text(hs, 4.45, 7.85, 3.05, 1.2, [
    [("钱学森:", {"size":13,"bold":True,"color":WHITE})],
    [("「装备起 AI 的人,更有作为、更高超」", {"size":12,"color":WHITE})],
], line_spacing=1.15)
rrect(hs, 0.6, 9.5, 7.1, 1.5, None, line=INK, line_w=1.5)
add_text(hs, 0.85, 9.65, 6.6, 1.2, [
    [("一句话带走:", {"size":15,"bold":True,"color":RED})],
    [("AI 接管的是「判断」。把判断扔给它 → 你会贬值;", {"size":14,"color":INK})],
    [("用它把自己变强 → 你会更高超。", {"size":14,"bold":True,"color":INK})],
], line_spacing=1.25)
add_text(hs, 0.6, 11.15, 7.1, 0.4, [[("出处:钱学森《工程控制论》新版序言,1978-1979", {"size":10,"color":GRAY})]])
safe_save(h, r"F:\work2025\AI入门\第1节-带走讲义-A4.pptx")
