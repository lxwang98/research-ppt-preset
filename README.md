# 科研PPT制作 · DeepSeek Harness Agent 预设

[![release](https://img.shields.io/github/v/release/lxwang98/research-ppt-preset?label=release)](https://github.com/lxwang98/research-ppt-preset/releases)
[![license](https://img.shields.io/github/license/lxwang98/research-ppt-preset)](LICENSE)
[![skills](https://img.shields.io/badge/skills-13-1f4e79)](presets/research-ppt/skills)
[![stars](https://img.shields.io/github/stars/lxwang98/research-ppt-preset?style=flat)](https://github.com/lxwang98/research-ppt-preset/stargazers)

面向**科研成果汇报**的 DSH Agent 预设：组会/进展汇报、开题与中期、毕业答辩、学术会议 talk、基金与项目评审。

它不是一个"帮我做 PPT"的提示词合集，而是一套**可执行的版式系统 + 出图规范 + 语体规范 + 渲染质检流水线**：
栅格、字号、配色写成可 import 的 Python 令牌（`deckkit.py`），图表按最终投放尺寸出图（`mpl_academic.py`），
页面文字按学术语体约束并经 `voice_lint.py` 逐页检查，每页生成后自动渲染成 PNG 跑机器审计（`deck_audit.py`），
人为审美判断退到"看联系表"这一步。

- 预设 id：`research-ppt`
- 预设名：`科研PPT制作`
- 版本：`1.1.0`
- 技能数：13
- 许可：MIT（整合的上游技能见 [SOURCES.md](presets/research-ppt/SOURCES.md)）

![示例 deck 联系表](docs/preview.png)

> 上图为 `presets/research-ppt/assets/demo/build_demo.py` 生成的 6 页示例（**示例数据，非真实结论**）：
> 封面 / 章节页 / 柱状对比 / 带置信区间的稳健性曲线 / 三线表消融 / 结论与局限。

---

## 它和"让模型直接生成 PPT"有什么不一样

| 普通对话里做 PPT | 本预设 |
|---|---|
| 一上来就排版，结构边写边改 | 先问清场合/时长/听众/核心结论，**先出逐页大纲等你确认** |
| 标题写"研究背景""结果展示" | 标题必须是**陈述句结论**（≤ 20 字、带动词、单行）；话题标签被质检判 ERROR |
| 论文原图直接贴，字号 6 pt、英文标签 | **按投放尺寸重画**：6.9 in 宽的图画布就是 6.9 in，图上字号 = 现场字号 |
| 字号靠手调，全篇不统一 | 字号阶梯是常量（正文 18 / 图注 12 / 来源 10.5 / 行动标题 26），代码里引 `TYPE[...]` |
| 配色随手选，基线和本文一个色 | 六套学术配色；本文方法永远强调色、基线永远灰（色盲友好 + 灰度可读） |
| 数字对不上，被问"这个 0.86 哪来的"答不出 | **数字必须溯源**；图注带 n 与统计含义，来源行写数据集出处与许可 |
| 生成完就交付，溢出/压字在别人机器上才暴露 | 必须渲染每页 PNG → 拼联系表 → 跑 `deck_audit.py` → 修 → **再渲染** |
| 没有讲稿，现场靠临场 | 每页备注含讲稿要点、过渡句、预演问答；答辩场景还要求备用页 |
| 文字一股"AI 味"：赋能/助力/显著提升/综上所述 | 页面语体按**学术写作**约束：断言强度分级、限定语、无排比无口号；`voice_lint.py` 逐页查 P0 营销词 |
| 只有成功叙事 | 局限页强制"限制 → 影响 → 缓解"三行 |

---

## 安装

### 方式一：DSH 插件命令（推荐）

```powershell
dsh plugin install "link:D:\dsh-bundles\research-ppt-preset" --profile desktop
```

### 方式二：在会话里让 Agent 装

```
plugin_manager  action: install_bundle
                target: "link:D:\dsh-bundles\research-ppt-preset"
```

安装后**新开一个会话**，在预设选择器里选「科研PPT制作」。
已有会话保持启动时的插件版本，不会热切换预设——这是 DSH 的既定行为，不是安装失败。

### 依赖（不影响预设加载，影响能不能出片）

| 依赖 | 用途 | 缺失时的降级 |
|---|---|---|
| Python 3.10+ | 生成 pptx、出图、审计 | 无法生成，只能给大纲与代码 |
| `python-pptx` | 生成/读取 PPTX | 同上 |
| `matplotlib` `numpy` | 出图 | 只能画原生形状图（`pptx-native-authoring`） |
| PowerPoint（COM） | 导出每页 PNG 做质检 | 退回 `soffice --convert-to pdf` + `pdftoppm`，中文可能走样 |
| `pyyaml` | 本仓库的 front matter 适配脚本 | 只影响上游技能二次适配 |

自检：`pwsh -NoProfile -File install-extra.ps1`

---

## 用法

进入预设后直接说需求，例如：

```
我要做一个 15 分钟的组会汇报，材料是这篇文章（附 PDF）和我这三个月的实验结果表，
重点是缺失率 30% 下 F1 还稳在 0.84。帮我把 PPT 做出来，中文。
```

它会：① 先问清场合/听众/核心结论 → ② 给逐页大纲等你确认 → ③ 生成骨架版看节奏 →
④ 按尺寸出图 + 写页面 → ⑤ 渲染、审计、返工 → ⑥ 语体终检（`voice_lint.py` 清零 P0）→ 交付 pptx/pdf/联系表/备注/交付说明。

### 五种场合的默认参数

| 场合 | 页数 | 时长 | 结构侧重 | 必含页 |
|---|---|---|---|---|
| 组会/进展 | 12–18 | 10–20 min | 本次进展 + 卡点 + 下一步 | 卡点与求助 |
| 开题/中期 | 12–16 | 10–15 min | 问题价值 + 可行性 + 计划 | 时间计划、风险 |
| 毕业答辩 | 20–28 | 20–30 min | 贡献 + 证据 + 局限自觉 | 创新点、局限与展望、备用页 |
| 学术会议 | 12–18 | 12–20 min | 一个结论讲透 | 方法总览、主结果、结论 |
| 基金/评审 | 10–14 | 10–15 min | 必要性 + 可行性 + 预期产出 | 路线图、指标与里程碑 |

每页 ≈ 50 秒（含过渡）；总时长 = 页数 × 50 s + 10% 缓冲。

---

## 预设里有什么

13 个技能 = 6 个自研（流程/文字/语体/版式/出图/质检）+ 1 个重写（叙事）+ 6 个整合自上游（工具手册/模板/讲稿/Beamer/流水线）。

| 技能 | 什么时候用 | 来源 |
|---|---|---|
| **research-ppt-overview** | 一接到"做 PPT"就先读：六步流程、技能分工、交付清单、10 类失败模式 | 本仓库原创 |
| **academic-deck-narrative** | 定大纲、拆页、写行动标题：五类场合配比、五幕叙事弧、16 种页面骨架 | 重写自 [academic-pptx-skill](https://github.com/gabberflast/academic-pptx-skill)（MIT） |
| **academic-voice-zh** | 写页面文字之前/之后：学术语体规范、断言强度分级、AI 腔清单（P0/P1/P2）、四类页面模板、改写对照；`scripts/voice_lint.py` | 本仓库原创 |
| **deck-copywriting-zh** | 写标题与要点：四种标题句式、动词表、中英混排、数字口径、局限措辞、备注写法 | 本仓库原创 |
| **ppt-design-system** | 版式拿不准时：栅格、字号阶梯、六套配色、三线表、页脚页码；`scripts/deckkit.py` | 本仓库原创 |
| **research-figure-spec** | 做图/改图：投放尺寸建画布、坐标轴、误差线、显著性、图上标注、图注来源；`scripts/mpl_academic.py` | 本仓库原创 |
| **slide-visual-qa** | 每次生成后：渲染 PNG、拼联系表、跑 `deck_audit.py`、三屏法、返工顺序 | 本仓库原创 |
| pptx-native-authoring | 有公式/复杂图示、要动 PPTX 结构：PptxGenJS、OMML、主题色、重叠检测 | [Noi1r/powerpoint-skill](https://github.com/Noi1r/powerpoint-skill)（MIT） |
| ppt-speech-writer | 要讲稿/答辩词/补备注：读真实 PPTX、逐页写口语稿、回写备注 | [AI272/speaker](https://github.com/AI272/speaker) |
| paper-to-deck | 素材只有一篇论文：抽取→取图→搭结构→生成→精修的五步提示词 | [paper-ppt-skill](https://github.com/lyhhyy5218-afk/paper-ppt-skill) |
| academic-deck-templates-zh | 要现成中文模板快速起版：会议/答辩/研讨会四套 python-pptx 骨架 | [claude-skill-academic-ppt](https://github.com/PHY041/claude-skill-academic-ppt) |
| beamer-academic-deck | 用户要走 LaTeX/Beamer：13 种版式、TikZ 架构图、编译链、答辩样例 | [Faust-Donf/beamer-academic](https://github.com/Faust-Donf/beamer-academic)（MIT） |
| research-slides-engine | 要另一套 deck-as-code 流水线：Node/pptxgenjs、OMML 公式、度量与 diff | [Chen-Po/research-slides-skill](https://github.com/Chen-Po/research-slides-skill)（MIT） |

### 组合（预设声明的工具面）

`cordis.patch.yml` 里是一个完整的 Agent 组合：persona（三条铁律）→ agent-instructions →
shell（按平台二选一）→ 时间上下文 → 文件系统/搜索 → 后台任务 →
技能（本 bundle 的 12 个技能挂进花名册）→ 目标 → 计划模式（隔离 realm）→
上下文压缩（隔离 realm）→ 委派与工作流（隔离 realm）→ ask-user/todo/web/present。

不在预设里声明的东西是有意的：`office` 系列的技能与工具属于部署平面（profile 层），
预设内再声明一次会撞 `tool "..." is already registered in this scope`，注册表会把**整个预设**标记 broken。

---

## 版式系统（一句话版）

- **16:9、13.333 × 7.5 in**；左右 0.85 / 上 0.55 / 下 0.30；版心 11.633 in；两栏 6.90 + 0.42 + 4.313。
- **字号**：封面 40 / 副标题 20；行动标题 26（下限 24）；章节 32；块标题与表头 20/14；正文 18（下限 16）；图注 12；来源与页码 10.5。
- **颜色**：白底 + 单一无衬线（中文 Microsoft YaHei / 思源黑体，英文 Arial）；一套配色 ≤ 3 色；本文方法强调色、基线灰；无渐变/阴影/装饰图标/标题下划线/满版背景图。
- **三线表**：顶线 1.5 pt、表头下 0.75 pt、底线 1.5 pt、无竖线；最优值加粗点强调色（自动）。
- **图**：按投放尺寸建画布；只留左/下轴；水平虚线网格；误差线/置信区间 + n；图上直接标注要点；图注 12 pt、来源 10.5 pt。
- **每页**：一页一事、要点 ≤ 3 条、每条 ≤ 20 字、正文 ≤ 40 字（末页 60）。
- **动画**：默认没有；只允许"逐条出现"控制节奏。

六套配色（primary / accent / emphasis）：

| 名称 | primary | accent | emphasis | 适用 |
|---|---|---|---|---|
| navy | `#1F4E79` | `#2E75B6` | `#C55A11` | 通用默认 |
| graphite | `#24303A` | `#4E6E8E` | `#B5651D` | 工程/计算 |
| green | `#1E4A3B` | `#2E7D5B` | `#C9A227` | 生命/农学/环境 |
| ochre | `#4A3728` | `#8C5A2B` | `#4C7A62` | 地质/考古/材料 |
| indigo | `#14213D` | `#3D5A80` | `#A23B72` | 医学/神经科学 |
| gray | `#1A1A1A` | `#6E6E6E` | `#B3261E` | 极简/黑白打印 |

---

## 语体系统（1.1.0 新增）

页面文字不是"把摘要贴上去"，也不是"把营销文案砍短"，而是**学术语体的压缩**：

```
学术语体 = 主张 + 证据 + 强度 + 范围
AI 腔   = 主张 + 形容词 × 3 + 排比
```

- **断言强度分级**（不许越级）：确证用"表明/证实"，一般用"支持/与…一致"，
  弱证据用"提示/倾向于/初步显示"，未验证用"可能/有待验证"。
- **限定三件套**：范围（在哪些数据集/样本/条件下）、条件（缺失率 > 40% 时）、口径（F1、5 折均值）。
- **P0 硬禁**（`voice_lint.py` 判 ERROR）：赋能/助力/打造/新范式/一站式等营销动词，
  "综上所述/理论意义/奠定基础"等空收尾，无数字的强断言（"显著提升"），感叹号与 emoji，冒号召唤体，
  "首先…其次…最后"三段式排比。
- **P1/P2 提醒**：连接词堆砌（然而/此外/同时连用）、破折号叙事、整齐强迫症（三条要点等长）、
  抽象名词密度过高、绝对化（显著/大幅/极大）、翻译腔（"这是非常重要的"）。
- **两套语体分工**：页面文字 = 压缩的学术语体（≤ 40 字）；备注讲稿 = 口语（可以有"然后""我们来看"）。
  两者不是同一套标准，混用是 AI 味的常见来源。

```powershell
python presets/research-ppt/skills/academic-voice-zh/scripts/voice_lint.py out\demo.pptx --max-level P1
# 退出码 0 通过 / 1 有 P0 / 2 仅 P1·P2
```

规则来源：中文"去 AI 味"写作实践（CSDN 两篇实测文章）+ 英文 [avoid-ai-writing](https://github.com/conorbronsdon/avoid-ai-writing)（MIT）的分级思路，
中文规则为本仓库原创。

---

## 代码入口

```python
# 页面
from deckkit import Deck, BODY_T, FIG_W, GUTTER, MARGIN_L, TXT_W
d = Deck(palette="navy", lang="zh", footer="报告人 ｜ 单位 · 2026")
d.cover(title="一行结论式主标题\n（需要断行时手工断）", subtitle="一句支撑数字", eyebrow="场合")
d.section("01", "结果与证据", "三条证据链")
d.content("本文方法在三个数据集上均优于基线")          # 行动标题
d.figure("figs/fig1.png", caption="图 1 ｜ …（n = 5）", source="数据来源：…")
d.bullets(["平均提升 0.11", "方向一致", "大于折间波动"], left=MARGIN_L + FIG_W + GUTTER, width=TXT_W)
d.callout("结论：增益来自缺失感知通道")                # 一句 so-what
d.three_line_table(header=[...], rows=[...], highlight_col=2)
d.notes("讲稿要点 + 过渡句 + 预演问答")
d.save("out/deck.pptx")                               # 版式预警会打印出来

# 图
import mpl_academic as mx
mx.setup(palette="navy", lang="zh")
fig, ax = mx.figure(6.9, 4.3)                          # 与 PPT 占位同尺寸
mx.style_axes(ax)
mx.bar_compare(ax, cats, {"基线": [...], "本文": [...]}, yerr={"本文": [...]}, emphasize="本文")
mx.save(fig, "figs/fig1")                              # PNG@300 + PDF，尺寸=figsize
```

跑通整条链路（含示例 pptx 与联系表）：

```powershell
cd presets\research-ppt\assets\demo
python build_demo.py
pwsh -File ..\..\skills\slide-visual-qa\scripts\render_pptx.ps1 -Pptx out\demo.pptx -OutDir out\render
python ..\..\skills\slide-visual-qa\scripts\contact_sheet.py out\render out\contact.png --cols 2 --width 940
python ..\..\skills\slide-visual-qa\scripts\deck_audit.py out\demo.pptx --expect 6
```

`deck_audit.py` 检查：画布比例、元素越界、显著重叠、非标/未设字号、行动标题启发式
（禁用词/长度/句末标点）、正文超词数、占位符残留、图片有效 dpi、备注缺失。
退出码 0 通过 / 1 有 ERROR / 2 仅 WARN。

---

## 仓库结构

```
research-ppt-preset/
├─ package.json                     # dsh.bundle.patch → cordis.patch.yml
├─ cordis.patch.yml                 # 预设声明：persona + 工具组合
├─ presets/research-ppt/
│  ├─ SOURCES.md                    # 上游来源与许可
│  ├─ assets/demo/                  # 6 页示例：build_demo.py / figs / demo-preview.pptx
│  └─ skills/                       # 13 个技能，每个一个目录一个 SKILL.md
│     ├─ research-ppt-overview/      ├─ academic-deck-narrative/   ├─ academic-voice-zh/
│     ├─ deck-copywriting-zh/        │  └─ scripts/voice_lint.py
│     ├─ ppt-design-system/          │  └─ scripts/deckkit.py
│     ├─ research-figure-spec/       │  └─ scripts/mpl_academic.py
│     ├─ slide-visual-qa/            │  └─ scripts/{render_pptx.ps1, contact_sheet.py, deck_audit.py}
│     ├─ pptx-native-authoring/      ├─ paper-to-deck/             ├─ academic-deck-templates-zh/
│     ├─ beamer-academic-deck/       ├─ ppt-speech-writer/         └─ research-slides-engine/
├─ tools/adapt-frontmatter.py        # 上游技能 → 本预设技能（幂等改写 front matter + 生成 SOURCE.md）
├─ docs/preview.png                  # 联系表
├─ install-extra.ps1                 # 安装后环境自检
└─ LICENSE
```

---

## 已知边界

- **Windows 优先**：渲染质检走 PowerPoint COM；Linux/macOS 需自行接 `soffice` 路线。
- **中文字体**：默认 Microsoft YaHei；macOS 上会回退到苹方/思源黑体，字宽略变，长标题要多留余量。
- **不做真实数据生成**：示例与占位都写明"示例数据"，预设的分支规则禁止编造实验数值。
- **上游正文保留英文**：`pptx-native-authoring`、`research-slides-engine`、`beamer-academic-deck` 的
  正文与脚本是上游英文原文，中文尺度约定以 `ppt-design-system` 为准（冲突时以后者为准）。
- **上游三个技能未声明许可证**（paper-to-deck / academic-deck-templates-zh / ppt-speech-writer）：
  已完整保留出处与作者，商用前请自行联系上游作者确认。
- **语体规则是启发式**：`voice_lint.py` 查的是词表与句式模式，不懂你的领域——术语冲突时
  （例如"范式"在某个子领域就是本词）在技能里改 `MARKETING` 词表，不要绕开检查。

## 更新日志

### 1.1.0

- 新增技能 `academic-voice-zh`（学术语体规范 + `scripts/voice_lint.py` 逐页语体检查）。
- 六步流程：交付前增加"语体终检"，把"文字像不像学术写作"变成可执行的检查项，而不是主观感觉。
- 重写 `academic-deck-narrative`：换成中文叙述的五幕结构、五类场合配比、16 种页面骨架与验收清单。
- 修复 1.0.0 的回归：`tools/adapt-frontmatter.py` 的幂等删除逻辑会把上游正文整段当作适配段删掉，
  导致 7 个技能的 `SKILL.md` 只剩标题。现已在脚本里修根因（标记行自身参与结束判定）并加两道防呆
  （正文 < 400 字符拒写、新文本比旧文本短 20% 拒写），正文按上游原文重新回填。
- `deck-copywriting-zh` 增加"汇报语言 ≠ 营销语言"一节，并与 `academic-voice-zh` 分工（语体 vs 压缩）。

### 1.0.0

- 初版：12 技能、六套配色、`deckkit.py` / `mpl_academic.py` / `deck_audit.py`、6 页示例 deck。

## 致谢

上游开源作者（Gabberflast、Chen-Po、Noi1r、lyhhyy5218-afk、PHY041、Faust-Donf、AI272）的实践与代码
构成了本预设的相当一部分。整合方式与许可见 [SOURCES.md](presets/research-ppt/SOURCES.md)。
