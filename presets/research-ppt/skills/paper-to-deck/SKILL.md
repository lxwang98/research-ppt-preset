---
name: paper-to-deck
description: 论文 PDF → 汇报 PPT 的五步流水线：抽取要点、抽图取图、搭结构、生成页面、精修打磨，每步一份可复用提示词与检查点。手上只有一篇论文、要从零做汇报时读它。
version: 1.0.0
user-invocable: true
argument-hint: 论文PDF路径 [--uni 校名] [--logo logo路径] [--lang zh|en] [--theme blue|green|red]
  [--slides 25]
allowed-tools: Read, Write, Edit, Bash, Glob, Agent, TaskCreate, TaskUpdate, TaskList,
  AskUserQuestion
---
# Paper PPT Skill — 论文PDF → 学术汇报PPT生成器

> **本预设适配**：本技能整合自上游开源技能，正文保留原文；中文场合的版式尺度、配色、字体与交付验收以本预设的 `ppt-design-system`、`deck-copywriting-zh`、`slide-visual-qa` 为准，冲突时以后者为准。完整出处见同目录 `SOURCE.md`。



## 章节索引（本预设补写）

上游正文原样保留在下方，便于与原始实现对照；章节依次为：

- 触发
- 设计要点
- 调用格式
- 五阶段流水线
- 关键约束
- 色彩主题
- 输出形态
- 工具依赖
- 安装方式
- 中断恢复

中文场合的版式尺度、字号、配色与验收以 `ppt-design-system`、`slide-visual-qa` 为准；
文字语体以 `academic-voice-zh` 为准；上游正文的措辞与标题惯例多为英文，中文页面不要直译。

---

## 触发

用户说"论文PPT / 论文汇报 / 组会PPT / 做个PPT / paper ppt / academic presentation / 文献汇报"，或显式 `/paper-ppt`。

## 设计要点

**5 阶段流水线 + workdir 文件 IPC**。每个阶段读取上一阶段的输出文件，产生下一阶段的输入。全部在一个 Claude Code 会话内完成，无需多 agent。

## 调用格式

```
/paper-ppt 论文PDF路径 [--uni 校名] [--logo logo路径] [--lang zh|en] [--theme blue|green|red] [--slides 25]
```

| 参数 | 必填 | 默认值 | 说明 |
|------|------|--------|------|
| PDF路径 | 是 | - | 论文PDF文件的绝对或相对路径 |
| `--uni` | 否 | "上海海事大学" | 封面/尾页的学校名称 |
| `--logo` | 否 | 自动尝试下载 | 学校logo图片路径 |
| `--lang` | 否 | `zh` | PPT主要语言（zh中文/en英文） |
| `--theme` | 否 | `blue` | 配色主题（blue蓝白/green绿白/red红白） |
| `--slides` | 否 | `25` | 目标页数范围（如 25 或 20-30） |

## 五阶段流水线

```
EXTRACT → IMAGES → STRUCTURE → GENERATE → REFINE
```

每个阶段的工作目录为 `./paper_ppt_workdir/<论文文件名>/`。

### 反静默规则

与 patent-writer 相同：阶段之间不允许出现无工具调用的空隙。一个阶段的输出文件写完 → 立即 Read 验证 → 立即进入下一阶段。叙述文本控制在 1-2 行以内。

### Stage 1 — EXTRACT（深度提取论文内容）

**prompt 文件：** `prompts/01_extract.md`

**输入：** 论文PDF路径
**输出：** `workdir/content.md`

核心动作：
1. 用 PyMuPDF (fitz) 逐页提取全文
2. 按论文章节结构化整理（Title/Abstract/Introduction/Literature Review/Methodology/Case Study/Results/Discussion/Conclusion）
3. 提取所有表格数据（保留完整数值）
4. 记录每个 Figure/Table 在 PDF 中的页码和位置
5. 提取关键数值结论

### Stage 2 — IMAGES（提取论文配图）

**prompt 文件：** `prompts/02_images.md`

**输入：** `workdir/content.md` + PDF文件
**输出：** `workdir/figures/` 目录下的图片文件 + `workdir/figures_manifest.json`

核心动作：
1. 扫描PDF中所有嵌入图片，识别哪些是论文正式配图（Figure X）
2. 嵌入图：直接用 `fitz` 提取为 JPEG/PNG
3. 矢量渲染图：以 3x 分辨率渲染对应页面，按坐标精确裁剪（排除页眉页脚页码）
4. 对每张图记录：文件名、来源页码、图号、裁剪坐标
5. 验证每张图片的尺寸和质量

### Stage 3 — STRUCTURE（规划PPT结构）

**prompt 文件：** `prompts/03_structure.md`

**输入：** `workdir/content.md` + `workdir/figures_manifest.json`
**输出：** `workdir/outline.json`

核心动作：
1. 根据论文章节规划PPT章节结构
2. 确定每个章节的页数分配
3. 规划每页的标题、内容类型（文字/表格/图表/图文并排）、使用的配图
4. 确保所有 Figure 都有对应的幻灯片展示
5. 生成完整的 `outline.json`

标准PPT结构（参考）：
- 封面（1页）
- 汇报提纲（1页）
- 章节分隔页（每个章节1页，共约6页）
- 内容页（每章节2-4页，含图表解读）
- 感谢页（1页）

### Stage 4 — GENERATE（生成PPT）

**prompt 文件：** `prompts/04_generate.md`

**输入：** `workdir/outline.json` + `workdir/figures/` + `templates/base_template.py`
**输出：** `workdir/generate_ppt.py` → 执行生成 → 输出 `.pptx` 文件

核心动作：
1. 读取 `outline.json` 规划
2. 基于 `templates/base_template.py` 的 helper 函数库
3. 生成完整的 python-pptx 脚本
4. 执行脚本生成 PPT
5. 验证输出文件存在且页数正确

### Stage 5 — REFINE（验证微调）

**prompt 文件：** `prompts/05_refine.md`

**输入：** 生成的 `.pptx` 文件
**输出：** 验证报告 + 修正后的 PPT

核心动作：
1. 用 python-pptx 读取生成的PPT
2. 检查每页的形状数量、图片数量、文字框数量
3. 检查是否有图片超出幻灯片边界
4. 检查文字框是否被图片覆盖
5. 如发现问题，修改 `generate_ppt.py` 并重新生成
6. 输出最终 PPT 路径给用户

## 关键约束

1. **只用论文真实配图**：所有图片必须是论文中的 Figure/Table 原始内容，禁止使用页面截图（包含页眉页脚页码的整页截图不合格）
2. **图文并排**：每张配图旁必须有解读文字，解读文字放在图片右侧或下方
3. **不溢出屏幕**：所有元素（图片、文字框、形状）必须在幻灯片边界内
4. **不覆盖文字**：图片不能覆盖任何文字内容
5. **内容完整性**：必须覆盖论文的所有章节、所有表格数据、所有关键发现
6. **排版美观**：使用统一的颜色体系、一致的间距和对齐、专业的学术风格

## 色彩主题

| 主题 | 主色 | 辅色 | 强调色 |
|------|------|------|--------|
| `blue`（默认） | #1A365D 深蓝 | #3D7AB5 中蓝 | #C49A6C 金色 |
| `green` | #1A3D2E 深绿 | #3D8A5F 中绿 | #C4A06C 暖金 |
| `red` | #4A1A1A 深红 | #8A3D3D 中红 | #C49A6C 金色 |

## 输出形态

最终输出一个 `.pptx` 文件，包含：
- 25-30页完整的学术汇报PPT
- 封面：学校logo + 论文标题 + 作者信息
- 章节分隔页：深色背景 + 大号章节编号 + 章节标题
- 内容页：表格/图表/文字排版
- 图表页：论文配图 + 右侧解读文字
- 感谢页：学校logo + 论文引用信息

## 工具依赖

- Python 3.8+
- python-pptx
- PyMuPDF (fitz)
- Pillow (PIL)

## 安装方式

```bash
# 1. Clone 到 Claude Code skills 目录
git clone https://github.com/lyhhyy5218-afk/paper-ppt-skill.git ~/.claude/skills/paper-ppt

# 2. 安装 Python 依赖
pip install python-pptx PyMuPDF Pillow
```

## 中断恢复

如果会话中断，再次 `/paper-ppt --resume` 即可。Skill 会检查 `workdir/` 下的已有文件，跳过已完成的阶段，从中断处继续。
