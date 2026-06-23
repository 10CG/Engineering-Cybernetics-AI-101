---
track-id: ai-101-session1-opening
owner-container: uni.concept.wzfq/qqq-PC
phase: D
status: active
updated-at: 2026-06-23T20:08:20Z
---

# AI 入门 (Engineering-Cybernetics-AI-101) — Session Handoff (2026-06-24) — 第1次课·开场定稿

> **Status**: Active — Ready for next session
> **Cycle period**: 2026-06-16 → 2026-06-24
> **Next session 入口**: 优先读本 doc + `CLAUDE.md` → 继续打磨课件 / 推进第2次课

---

## §0 入口 (新 session 优先读)

新 session 应:

1. 先读 `CLAUDE.md`(项目本质、命令、两个致命坑、架构铁律、内容暗线)。
2. 再读本 handoff §2 carry-forward + §6 优先级建议。
3. 注意:本仓库**不是** aria/AI-DDD 管理的子模块结构(无 UPM、无 openspec/changes),所以 `/aria:state-scanner` 不会自动 surface;以本 doc + CLAUDE.md 为准。

---

## §1 已完成 (按时间顺序)

| 时间 | 事件 | Commit |
|------|------|--------|
| 06-16 07:36 | 初始化 git 仓库 + 第1次课(2.5h 全景先导课)完整教学包 | 6c604e5 |
| 06-16 07:42 | 开场重构为"未来回看 + 正反合思辨",换主标题 | 8fa54e5 |
| 06-16 09:34→10:12 | S2 升级为"三档寿命光谱"→中间卡改"可有可无",依赖度轴 | 89a9530 / 94c8aa3 |
| 06-16 09:46 | 删钱学森重复介绍 + 加控时预案 | b3747c1 |
| 06-16 10:23→11:24 | 丰富 S5 梯子引入页 + S6–S10 对齐、顶端兑现金句 | 752ac6d / cca602c |
| 06-16 11:49 | S4 三大技术革命 → 蒸汽机到 AI 时间线 | 9b6f35a |
| 06-16 11:56 | S5 为"机器"补出处,消除名词突兀 | 5676fc1 |
| 06-16 12:13→12:37 | S17 消歧义(产品/型号)+ 讲清 harness↔应用 | e6fdb23 / b1d2ea6 |
| 06-16 12:16 | CCC Switch → CC Switch 全项目笔误更正 | 7924f44 |
| 06-24 04:04 | 新增 CLAUDE.md 项目指南 | 8c392aa |

**Cycles shipped this session**: 第1次课(2.5h 全景先导课)全套教学包成形 + 开场 S1–S15 反复打磨**定稿**。

---

## §2 未完成 / Carry-forward 清单

### 高优先级 (建议下次 session 优先评估)

| # | 项目 | scope | 来源 |
|---|------|-------|------|
| H1 | 打磨 0:15 之后的页面 | S16、S18–S29(翻车/四层细节/记忆/动手/辩论/Skill/收尾)尚未逐页精修 | 本 session 只精修了 S1–S15 |
| H2 | 第2次课方案 | 纯动手:把动手③的小 Skill 升级成真正的 Agent | 用户既定 3 次课规划 |

### 中优先级

| # | 项目 | 状态 | 备注 |
|---|------|------|------|
| M1 | 第3次课方案 | pending | 3 次课各自独立 |
| M2 | 开场 15 页连成 PDF / 长图通看 | pending | 用户提过,便于整体审阅 |

### 低优先级 / cleanup

- 把 `示例Skill-错题讲解器` 在**学生将用的同一环境**实测触发一次。
- 每节课的"课前实测清单"(翻车题 / CC Switch 切换 / CLAUDE.md 生效 / Skill 触发)单独成文。

---

## §3 关键风险 / 已知陷阱

| 风险 | 触发条件 | 缓解 / workaround |
|------|----------|-------------------|
| .pptx 生成失败 | 用户用 PowerPoint 开着文件(锁) | 生成前 `find . -maxdepth 1 -name '~$*.pptx'`,有锁就请用户关闭;safe_save 会另存 `*-new.pptx` 兜底 |
| Python SyntaxError | Windows 默认 GBK 读源码 | 命令必须带 `PYTHONUTF8=1 PYTHONIOENCODING=utf-8` |
| 讲稿与幻灯片不一致 | 改了幻灯片忘了改对应 .md | 每次改页同步对应逐字稿(开场=开场15分钟稿,后续=各 0X 稿) |
| 课件依赖现场环境 | CC Switch / DeepSeek / Claude Code 当天不可用 | 各 .md 已写降级方案;开课前实测 |

---

## §4 实战教训 (方法论沉淀)

- **中文引号用方角「」**:在 Python 字符串里用弯引号 "" 会与定界符冲突,曾致 `unterminated string literal`。所有幻灯片文案统一「」。
- **build_slides.py 是幻灯片唯一事实源**:绝不直接编辑 .pptx(会被覆盖);所有视觉改动改 Python,改完跑 build → export_png → Read PNG 肉眼验证。
- **开场结构靠"埋线—回收"**:三条暗线(20年后回看 / S2三档=炒作·革新·革命 / 钱学森金句在梯子顶兑现)是开场的骨架,改任一页前先确认不破坏闭环。
- **歧义可转成教学点**:Claude/ChatGPT 既是产品也是型号——与其回避,不如在 S17 显式点破,反而把"产品≠模型"钉牢。

---

## §5 多维度同步状态

| 维度 | 本 session 涉及? | 状态 |
|------|------------------|------|
| UPM (进度) | no | 本仓库无 UPM |
| OpenSpec | no | 无 openspec/changes |
| Skill 文件 | yes | 项目内有 2 个教学用 Skill 模板(示例+空白),非 aria skill |
| 项目文档 | yes | 新增 CLAUDE.md |
| Auto-memory | no | 本 session 0 条新 memory |
| Git remotes | yes | origin 双推 Forgejo + GitHub,已同步 |

---

## §6 Next session 入口 + 优先级建议

```bash
# 本仓库非 aria 管理,直接:
cat CLAUDE.md            # 先读项目指南
ls docs/handoff/         # 读本 handoff
```

**优先级建议**(本 session 判断,可调整):

1. ⭐ **打磨 0:15 之后页面(H1)** 或 **先出开场 PDF 通看(M2)** —— 二选一作为热身。
2. **第2次课方案(H2)** —— 纯动手把 Skill 升级成 Agent。
3. 第3次课(M1)。

**不应该做的**:
- 不要重做已定稿的开场 S1–S15(暗线已闭环)。
- 不要直接编辑 .pptx;不要忘记 `PYTHONUTF8=1` 和"生成前关 PowerPoint"。
- 不要把 CC Switch 再写成 CCC。

---

## §7 提交清单 (commit hash + multi-remote parity)

```
[Forgejo] main = 8c392aa ✅
[GitHub]  main = 8c392aa ✅   (两端 origin 双 push,git push 一次同步)
```

> 注:本 handoff 提交后 HEAD 前移,届时仍由单次 `git push` 双推到两端保持一致。
**Tags published**: 无
**PRs merged**: 无(直接提交 main)

---

## §8 Memory entries this session (0 new)

本 session 未新建 auto-memory entry,MEMORY.md 未改动。

---

## Cross-references

- [CLAUDE.md](../../CLAUDE.md) — 项目操作指南(命令/坑/架构/暗线)
- [钱学森工程控制论序言-最终优化.md](../../钱学森工程控制论序言-最终优化.md) — 所有钱学森引文出处
- 远程:`forgejo.10cg.pub/10CG/Engineering-Cybernetics-AI-101` · `github.com/10CG/Engineering-Cybernetics-AI-101`

---

**Created**: 2026-06-24 EOD
**Session duration**: 1 个 session(多轮迭代)
**Status**: Active — 第1次课开场已定稿;下一步打磨 0:15+ 页面或推进第2次课
