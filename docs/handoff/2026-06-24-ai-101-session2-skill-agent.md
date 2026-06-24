---
track-id: ai-101-session2-skill-agent
owner-container: uni.concept.wzfq/qqq-PC
phase: D
status: active
updated-at: 2026-06-24
---

# AI 入门 (Engineering-Cybernetics-AI-101) — Session Handoff (2026-06-24) — 第2次课·实操造 Skill 与 Agent

> **Status**: Active — 第2次课教学包(38 页幻灯片 + A4 + v8 大纲 + 7 份逐字稿)成形并双推。
> **Next session 入口**: 优先读本 doc + `CLAUDE.md` → 产出带走件 / 课前实测 / 推进第3次课。

---

## §0 入口 (新 session 优先读)

1. 先读 `CLAUDE.md`(项目本质、命令、两个致命坑、架构铁律、暗线)。
2. 再读本 handoff §2 carry-forward + §6 优先级。
3. 第2课**幻灯片唯一事实源 = `build_slides2.py`**;设计稿 = `第2节-设计大纲.md`(v8,T1=S1…T38=S38 已对齐)。
4. 本仓库非 aria/AI-DDD 管理(无 UPM、无 openspec/changes),以 handoff + CLAUDE.md 为准。

---

## §1 已完成 (本 session)

| 事项 | 说明 |
|------|------|
| 第2课设计大纲 v1→v8(7 轮迭代) | 并入 owner 临场框架(会提问→拆元问题→定输入/输出);修正 Agent=Claude Code **subagent**(非升级、核心=帮 LLM 专注/上下文隔离);聚光灯+干净书桌讲专注;总纲「上下文=专注力预算」+ tradeoff;官方工具(`/agents` Generate、skill-creator A/B 验证);Plugin 与真库;PK vs Agent Team 收敛审计;封面定稿「会提问,就是会控制」 |
| `build_slides2.py` | 生成 38 页学生幻灯片 + 一页 A4 带走讲义(复用第1节部件 + 新增 `draw_focus_desk`/`io_box`) |
| `export_png2.py` / `make_preview2.py` | 逐页 PNG + 总览长图(`预览图/`,gitignore) |
| 7 份逐字稿 / 口令稿 | `第2节-01…07-*.md`,对齐 T1–T38,沿用第1节体例 |
| 多轮调整 | 加 Plugin/真库页(claude-plugins-official 做安装示例);S11/13/17 点明「内置不用装」;动手改为**学生自带问题**;收敛 Prompt **去 aria**(改自带 subagent);全量重编号对齐 38 页 |

**Cycles shipped**: 第2次课(2.5h 实操课)幻灯片 + A4 + v8 大纲 + 7 逐字稿全套成形。

---

## §2 未完成 / Carry-forward

### 高优先级
| # | 项目 | scope |
|---|------|-------|
| H1 | `示例Agent-错题辅导/AGENT.md` | 演示用范例(`.claude/agents/` 格式,调用 `错题讲解器` Skill) |
| H2 | `第2节-Agent收敛审计-Prompt.md` | 镜像优化后的收敛审计 Prompt(T34,带走即用,自带 subagent 版) |
| H3 | 课前实测 | 在学生将用的同一环境跑通:`/agents → Generate with Claude`、「让 Claude 写 SKILL.md」、Agent 调用 Skill、`/plugin install skill-creator@…`、收敛审计 Prompt;并补 S11/S18 截图 |

### 中 / 低
- 第3次课方案(只属于你的 AI:记忆 + Skill + Agent;Agent 队伍;RAG)。
- (可选)`模板Agent-空白填空/AGENT.md` 对照件;逐页 PNG 再精修;第1课 0:15 后页面打磨(承 session1 H1)。

---

## §3 关键风险 / 陷阱

| 风险 | 缓解 |
|------|------|
| 编码 / 文件锁 | 命令带 `PYTHONUTF8=1 PYTHONIOENCODING=utf-8`;生成前 `find . -maxdepth 1 -name '~$*.pptx'` |
| 稿件与幻灯片不同步 | 改了 S 必同步对应 `第2节-0X-*.md` + `第2节-设计大纲.md`(T号 = S号) |
| 收敛审计依赖插件 | **已去 aria**,改用 Claude Code 自带 subagent;课堂不需装 aria |
| 官方机制随环境/版本变 | 内置 skill/agent 清单、`/agents` Generate 流程、skill-creator 可用性,课前实测 |

---

## §4 实战教训 (方法论沉淀)

- **Agent 必须对齐 Claude Code subagent**,不是宏观「智能体」:核心 = **帮 LLM 专注(独立上下文/隔离)**,正好是第1课 S19「上下文塞满会漏」的解药。
- **Skill 与 Agent 是两个正交维度,非升级**(治累 vs 治乱)——删掉早期错误的「三级台阶」框架与「自转环」视觉。
- **封面用钱学森原词「控制」而非「驾驭」**:《工程控制论》通篇是「控制/能控性/自动控制」,与第1课主线一脉相承。
- **MoE 只做一句进阶彩蛋**,不当主比喻:架构层(权重稀疏激活)≠ 上下文层(隔离),混讲会误导。
- **外部 repo / 官方命令必须核实**:用 `claude-code-guide` agent 拉官方文档(subagents/skills/commands.md);star 数等不确定信息不上幻灯片。

---

## §5 多维度同步状态

| 维度 | 涉及? | 状态 |
|------|--------|------|
| UPM / OpenSpec | no | 本仓库无 |
| Skill / Agent 文件 | 部分 | 示例Agent + 收敛 Prompt 带走件待产出(H1/H2) |
| 项目文档 | yes | 新增 `第2节-设计大纲.md` + 7 逐字稿 + 本 handoff |
| Auto-memory | no | 本 session 0 条新 memory(关键决策已沉淀于 §4) |
| Git remotes | yes | `origin` 双推 Forgejo + GitHub,已同步 |

---

## §6 Next session 入口 + 优先级建议

```bash
cat CLAUDE.md
ls docs/handoff/
# 改幻灯片闭环:
PYTHONUTF8=1 PYTHONIOENCODING=utf-8 python build_slides2.py
PYTHONUTF8=1 PYTHONIOENCODING=utf-8 python export_png2.py
PYTHONUTF8=1 PYTHONIOENCODING=utf-8 python make_preview2.py
```

1. ⭐ 产出带走件(H1 示例Agent + H2 收敛 Prompt)。
2. 课前实测官方机制(H3),补截图。
3. 第3次课方案。

**不应该做的**:不直接编辑 `.pptx`;不忘 `PYTHONUTF8=1` / 关 PowerPoint;不把 Agent 讲回「宏观智能体」;收敛审计别再绑 aria。

---

## §7 提交清单 (commit hash + multi-remote parity)

```
[已推] 5126a59  feat(第2节): 教学包(38页 deck + v8 大纲 + 脚本)   —— Forgejo + GitHub 双推 ✅
[本次] <新 HEAD>  docs(第2节): 7 份逐字稿 + session2 handoff           —— 单次 git push 双推
```

> 注:本 handoff 提交后 HEAD 前移;仍由单次 `git push origin main` 双推 Forgejo + GitHub 保持一致。

---

## §8 Memory entries this session (0 new)

未新建 auto-memory;关键决策见 §4。

---

## Cross-references

- [CLAUDE.md](../../CLAUDE.md) — 项目操作指南
- [第2节-设计大纲.md](../../第2节-设计大纲.md) — 第2课逐页设计(v8)
- [build_slides2.py](../../build_slides2.py) — 第2课幻灯片唯一事实源
- [2026-06-24-ai-101-session1-opening.md](./2026-06-24-ai-101-session1-opening.md) — 第1课开场定稿 handoff
- [钱学森工程控制论序言-最终优化.md](../../钱学森工程控制论序言-最终优化.md) — 钱学森引文出处

---

**Created**: 2026-06-24 EOD
**Status**: Active — 第2次课教学包成形;下一步带走件 + 课前实测 + 第3课
