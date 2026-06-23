# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 这是什么

这不是软件项目,而是一套**面向年轻人/小朋友的 AI 入门课程教案**(项目名 Engineering-Cybernetics-AI-101)。核心立意:借**钱学森《工程控制论》**的视角认识 AI,而不是教"提示词技巧"。仓库里的"代码"只是用来**生成课件幻灯片**的工具。

目前完成的是**第1次课**(单次 2.5 小时"全景先导课")的完整教学包。课程设计为 3 次独立课程(认识 AI / 学习 AI / 使用 AI),目前仅第1次成形。

## 常用命令

```bash
# 重新生成幻灯片(改了 build_slides.py 后必跑)—— Windows 上必须带 PYTHONUTF8=1
PYTHONUTF8=1 PYTHONIOENCODING=utf-8 python build_slides.py

# 把幻灯片逐页导成 PNG 预览(改完用来肉眼检查)—— 调用本机 PowerPoint
PYTHONUTF8=1 PYTHONIOENCODING=utf-8 python export_png.py

# 检查 .pptx 是否被 PowerPoint 锁住(生成前先查)
find . -maxdepth 1 -name '~$*.pptx'
```

**两个致命坑(必看):**
1. **编码**:Windows 上 Python 默认按 GBK 读源码,直接 `python build_slides.py` 会 `SyntaxError`。**永远加 `PYTHONUTF8=1 PYTHONIOENCODING=utf-8`**。
2. **文件锁**:用户用 PowerPoint 打开 `.pptx` 时文件被锁,生成会失败。生成前先用上面的 `find` 检查;有 `~$*.pptx` 锁文件就**停下来请用户关闭 PowerPoint**,不要硬写。`build_slides.py` 里 `safe_save()` 会在被锁时另存为 `*-new.pptx`(已 gitignore)兜底,但正解是让用户关掉再重跑。

依赖:`python-pptx`、`pywin32`(win32com,导 PNG 用)。无 LibreOffice/Marp——导 PDF 要让用户在 PowerPoint 里"另存为 PDF"。

## 架构与工作流(关键)

**`build_slides.py` 是幻灯片的唯一事实源。** 它生成 `第1节-开场-学生幻灯片.pptx`(29 页)和 `第1节-带走讲义-A4.pptx`。
- **绝不直接编辑 `.pptx`**——下次生成会覆盖。所有视觉改动改 Python。
- 复用部件:`add_text()`(段落=`[(文本,样式dict)]` 的列表)、`rrect()` 圆角框、`bar()` 色条、`draw_ladder()`(力/感官/手/判断 的梯子)、`draw_loop()`(控制论"给目标→看反馈→调方向"闭环)、`handson_badge()`。配色常量在顶部(`RED/BLUE/INK/LGRAY/LBLUE/PINK` 等)。
- `set_font()` 通过改 XML 同时设 latin/ea/cs 字体为**微软雅黑**——中文不走它会乱。
- **中文引号一律用方角引号「」**,不要在 Python 字符串里用弯引号 ""。曾因 `""` 与字符串定界符冲突导致 `unterminated string literal`。

**逐字稿/口令稿(`第1节-*.md`)是讲师脚本,必须与幻灯片同步。** 改了某页幻灯片,要同时改对应的 `.md`(开场逐字稿覆盖 S1–S15,各 `第1节-0X-*.md` 覆盖后续段落)。这是本仓库最容易漏的一致性要求。

**改动闭环**:改 `build_slides.py`(+ 同步对应 `.md`)→ `python build_slides.py` → `python export_png.py` → Read `预览图/slide_NN.png` 肉眼验证 → 提交。`预览图/` 已 gitignore(可随时重生成)。

## 内容连贯性(改课件时务必保持)

开场(S1–S15)埋了**三条暗线,后面都要回收**,改任何一页前先确认不破坏闭环:
1. **封面"20 年后回看今天"** → 节拍1/4/5 反复回扣"你这一票 20 年后被打几分"。
2. **S2 三档投票**(一阵风/一件好工具/一个新时代,按"你越离不开它"排列)→ 暗扣 **炒作 / 技术革新 / 技术革命**,在 S4(标尺)说破回收。
3. **S5 钱学森金句**「人处理信息的能力,直接影响他控制事物的能力」→ 在梯子顶端 S10(判断←AI)兑现。

其他贯穿设定:控制论主线"目标→反馈→调方向";四层模型(数据/模型/harness/应用,**开餐厅比喻**,harness=怎么让它能干活、应用=拿它干哪件事,二者别混);上手工具是 **Claude Code + CC Switch(切模型)+ DeepSeek**(注意是 "CC Switch" 不是 "CCC")。

源文献:`钱学森工程控制论序言-最终优化.md`(及邻近目录 `../钱学森-工程控制论/`)是所有钱学森引文的出处,引用前应核对。

## Git

`origin` 配了**双 push 目标**:一次 `git push` 同时推 Forgejo 和 GitHub。提交信息用中文、约定式前缀(`feat/fix/polish/chore(范围): …`)。仅在用户要求时提交/推送。
