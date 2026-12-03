# 来源与许可

本预设整合了以下上游开源项目。**上游作者保留全部著作权**；本仓库只做中文场景适配与代码整合。
若某位作者要求下架，删除对应目录即可，不影响预设其余部分。

| 本预设技能 | 上游仓库 | 上游技能 | 许可 |
|---|---|---|---|
| `academic-deck-narrative` | [gabberflast/academic-pptx-skill](https://github.com/gabberflast/academic-pptx-skill) | `academic-pptx` | MIT（`LICENSE` 文件；上游 front matter 写 Proprietary 与 LICENSE 矛盾，此处取 LICENSE=MIT） |
| `research-slides-engine` | [Chen-Po/research-slides-skill](https://github.com/Chen-Po/research-slides-skill) | `research-slides` | MIT |
| `pptx-native-authoring` | [Noi1r/powerpoint-skill](https://github.com/Noi1r/powerpoint-skill) | `powerpoint-slides` | MIT |
| `paper-to-deck` | [lyhhyy5218-afk/paper-ppt-skill](https://github.com/lyhhyy5218-afk/paper-ppt-skill) | `paper-ppt` | 上游未声明许可证（保留出处与作者） |
| `academic-deck-templates-zh` | [PHY041/claude-skill-academic-ppt](https://github.com/PHY041/claude-skill-academic-ppt) | `academic-ppt` | 上游未声明许可证（保留出处与作者） |
| `beamer-academic-deck` | [Faust-Donf/beamer-academic](https://github.com/Faust-Donf/beamer-academic) | `beamer-academic` | MIT |
| `ppt-speech-writer` | [AI272/speaker](https://github.com/AI272/speaker) | `ppt-speech-writer` | 上游未声明许可证（保留出处与作者） |

本仓库自行编写（非上游）的部分：

| 技能 / 文件 | 说明 |
|---|---|
| `research-ppt-overview` | 总流程与技能分工，本仓库原创 |
| `academic-deck-narrative/SKILL.md` | 在上游实践要点基础上按中文科研汇报场景重写，上游英文原文与 `references/`、`assets/` 保留在同目录 |
| `deck-copywriting-zh` | 中文文字口径，本仓库原创 |
| `ppt-design-system`（含 `scripts/deckkit.py`） | 16:9 学术栅格与可执行设计令牌，本仓库原创 |
| `research-figure-spec`（含 `scripts/mpl_academic.py`） | 出图规范与 matplotlib 封装，本仓库原创 |
| `slide-visual-qa`（含 `scripts/deck_audit.py`、`render_pptx.ps1`、`contact_sheet.py`） | 渲染与视觉质检流水线，本仓库原创 |
| `academic-voice-zh`（含 `scripts/voice_lint.py`） | 学术语体规范与逐页语体检查，本仓库原创；分级思路参考 [avoid-ai-writing](https://github.com/conorbronsdon/avoid-ai-writing)（MIT）的 P0/P1/P2 严重度划分，中文规则与词表为原创 |
| `assets/demo/build_demo.py` | 6 页示例 deck（示例数据，非真实结论） |

## 语体规则的参考来源

`academic-voice-zh` 的基准语体与词表规则来自三类参考，规则本身是本仓库原创：

- **作者自有综述语料**（30 篇，72.9 万字；理工子集 10 篇 / 27.6 万字）——基准语体本身。
  用 `tools/voice-profile.py` 量化句长分位、标点密度、引注形态、标题冒号比与 8 类句式频次，
  结论写在 `academic-voice-zh/references/author-voice.md`。**语料不与仓库一同分发**：
  只保留统计结果与少量句式示例，不包含原文段落，也不含作者姓名与单位。
- 中文"去 AI 味"写作实践（CSDN 上两篇实测文章：AI 腔清单与改写手法对照）——提供现象清单，
  本仓库把它映射成页面文字的 P0/P1/P2 分级与可测模式。
- [conorbronsdon/avoid-ai-writing](https://github.com/conorbronsdon/avoid-ai-writing)（MIT，v3.41.0）——
  提供严重度分层与"Never inject"（不要为了像人而编造人味）的思路。该技能正文只校准英文，
  未在本仓库分发。

> 复现语体统计：`python tools/voice-profile.py --corpus "<你的综述目录>" --json`。
> 换成自己的语料重跑，得到的仍是同一套指标——预设的语体基准可以随作者更新。

## 整合方式

`tools/adapt-frontmatter.py` 对上游技能做三件幂等的事：

1. 重写 `SKILL.md` 的 YAML front matter，使 `name` 与技能目录同名、`description` 换成中文路由描述
   （技能目录每轮都会整段发给模型，必须短、准、互不重叠）；
2. 在 H1 之后插入「本预设适配」说明段（说明来源与本预设的尺度约定优先级）；
3. 在每个技能目录生成 `SOURCE.md`。

上游正文、参考文件与脚本**一律不改**——那是这些技能的实际价值。

## 第三方内容说明

- `academic-deck-narrative/assets/` 下是上游随仓库分发的《Academic Presentation Best Practices》（PDF）。
- `research-slides-engine/examples/` 与 `pptx-native-authoring/examples/` 下是上游的完整样例 deck（含 .pptx），
  仅作写法范例。
- `beamer-academic-deck/examples/transformer/` 含上游完整答辩 .tex 与 .pdf。

以上内容均保留原出处与许可，不用于再分发收费。
