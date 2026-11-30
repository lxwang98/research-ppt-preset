#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把整合进来的上游技能改写成本预设的技能目录约定。

做三件事（幂等，可重复运行）：
1. 重写 SKILL.md 的 YAML front matter：`name` 与技能目录同名，`description` 换成
   面向本预设的中文路由描述（技能目录每轮都会整段发给模型，必须短、准、互不重叠）。
2. 在 front matter 之后插入一段「本预设适配」，说明来源与在本预设里的调用位置。
3. 在技能目录下生成 SOURCE.md（上游仓库、原始技能名、许可状态）。

只改 front matter 与插入段，正文一律不动——上游的正文是技能的实际价值。
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

SKILLS = Path(__file__).resolve().parent.parent / "presets" / "research-ppt" / "skills"

# 目录名 -> (中文描述, 上游仓库, 上游技能名, 许可, 适配说明)
ADAPT = {
    "academic-deck-narrative": (
        "学术报告的叙事结构与页面骨架：结论式行动标题（action title）、开场—背景—缺口—方法—结果—结论的叙事弧、"
        "组会/答辩/会议/基金四类场合的页面配比与取舍、经典版式模式库。定大纲、拆页、写标题时读它。",
        "https://github.com/gabberflast/academic-pptx-skill",
        "academic-pptx",
        "MIT（见本目录 LICENSE）",
        "正文与 `references/slide-patterns.md`、`references/content-guidelines.md` 保留上游英文原文；"
        "`assets/` 下是上游随仓库分发的《Academic Presentation Best Practices》PDF。"
        "中文场合的字号、配色、字体不要照抄英文默认值，改用 `ppt-design-system`。",
    ),
    "research-slides-engine": (
        "可复现的 deck 构建引擎：Node + pptxgenjs 脚本生成原生 PPTX、OMML 原生公式、图表带数据来源、"
        "每个数字可溯源、deck 度量与版本 diff、contact sheet 审阅、构建陷阱清单。要批量或可复现地出多页幻灯片时读它。",
        "https://github.com/Chen-Po/research-slides-skill",
        "research-slides",
        "MIT（见本目录 LICENSE）",
        "`scripts/` 与 `references/` 原样保留；`examples/` 下是上游两个完整样例（含 build_deck.js 与成品 pptx），"
        "当作写法范例读，不要直接改。脚本里的 `bash` 链在 Windows 上要换成 pwsh 等价命令，"
        "或先装 Git Bash 再跑 `.sh`。",
    ),
    "pptx-native-authoring": (
        "python-pptx / PptxGenJS 原生排版手册：形状与文本框精确定位、母版与主题、原生公式与 LaTeX 渲染、"
        "图表与示意图绘制、重叠检测与缩略图脚本。要手写或大改 PPTX 结构、做精细版式时读它。",
        "https://github.com/Noi1r/powerpoint-skill",
        "powerpoint-slides",
        "MIT（见本目录 LICENSE）",
        "`SKILL.md` 与同目录的 `pptxgenjs-reference.md`、`formula-rendering.md`、`diagram-rendering.md`、"
        "`references/themes.md`、`scripts/*.py`、`examples/linear_perm_slides/` 原样保留。"
        "这是本预设里最厚的参考手册，只在真正动手排版时加载，不要用它替代 `ppt-design-system` 的尺度约定。",
    ),
    "paper-to-deck": (
        "论文 PDF → 汇报 PPT 的五步流水线：抽取要点、抽图取图、搭结构、生成页面、精修打磨，"
        "每步一份可复用提示词与检查点。手上只有一篇论文、要从零做汇报时读它。",
        "https://github.com/lyhhyy5218-afk/paper-ppt-skill",
        "paper-ppt",
        "上游未声明许可证（保留完整出处与作者，见 SOURCE.md）",
        "`prompts/01_extract.md` → `05_refine.md` 是流水线的五步，`templates/base_template.py` 是 python-pptx 起版骨架。"
        "上游默认蓝白配色与校名/logo 参数可直接用；正式汇报建议换成 `ppt-design-system` 里的学术色板，"
        "并把页面数按 `academic-deck-narrative` 的场合配比压下来（组会 12–18 页，答辩 20–28 页）。",
    ),
    "academic-deck-templates-zh": (
        "中文学术模板与配图模式：开题/中期/答辩/组会/学术会议四类 python-pptx 模板骨架、中文排版字号、"
        "图表插入与配图模式库。要用现成中文模板快速起版时读它。",
        "https://github.com/PHY041/claude-skill-academic-ppt",
        "academic-ppt",
        "上游未声明许可证（保留完整出处与作者，见 SOURCE.md）",
        "`templates/` 四个 python-pptx 模板（base_style / defense / seminar / conference）与 `figure_patterns.md` 原样保留。"
        "模板的配色常量以本预设 `ppt-design-system` 的语义色为准；中文字体缺省按本预设的字体栈替换"
        "（思源黑体 / 微软雅黑 / 苹方），不要硬编码只在本机存在的字体。",
    ),
    "beamer-academic-deck": (
        "LaTeX Beamer 学术演示路线：学术主题宏包、13 种版式注册表、TikZ 架构图与公式、编译脚本、答辩样例。"
        "公式密集、需要 PDF 原生矢量排版或现成 Beamer 主题时读它。",
        "https://github.com/Faust-Donf/beamer-academic",
        "beamer-academic",
        "MIT（见本目录 LICENSE）",
        "`assets/beamerthemeAcademic.sty`、`references/`、`scripts/`、`examples/transformer/`（完整答辩 .tex 与 .pdf）原样保留。"
        "本机需 TinyTeX/MiKTeX 才能编译；没有 LaTeX 时改走 python-pptx 或 pptxgenjs 路线，不要卡在编译上。",
    ),
    "ppt-speech-writer": (
        "讲稿与备注：读取真实 PPTX、渲染页面做视觉清点、按页写口语讲稿、控制每页时长、把讲稿写回备注页。"
        "要写组会讲稿、答辩词、排练稿，或给已有 PPT 补备注时读它。",
        "https://github.com/AI272/speaker",
        "ppt-speech-writer",
        "上游未声明许可证（保留完整出处与作者，见 SOURCE.md）",
        "`LOGIC.md` 是讲稿方法论，`scripts/` 里的 read_slides / render_slides / visual_inventory / inject_notes "
        "是可直接跑的 python 脚本（依赖 python-pptx、Pillow，本机已装）。"
        "注意 `inject_notes.py` 会写回 PPTX，动手前先备份原文件。",
    ),
}

FM_RE = re.compile(r"^---\r?\n(.*?)\r?\n---\r?\n", re.S)


def strip_block(body: str) -> str:
    """幂等：先删掉上一次插入的适配段（从标记行到含 `SOURCE.md`。的行）。

    注意：适配段常常是**一整行**（标记与 `SOURCE.md` 在同一行），所以标记行自己
    也要参与结束判定——旧版在标记行直接 continue，导致这一行永远等不到结束条件，
    把后面整篇正文全部当作适配段删掉（这正是 1.0.0 里 7 个技能正文被写坏的原因）。
    """
    out, dropping = [], False
    for line in body.splitlines():
        starts = line.startswith("> **本预设适配**")
        if starts:
            dropping = True
        if dropping:
            if "SOURCE.md" in line:
                dropping = False
            continue
        out.append(line)
    return "\n".join(out)


def rewrite(skill_dir: Path, desc: str, repo: str, upstream: str, lic: str, note: str) -> str:
    f = skill_dir / "SKILL.md"
    text = f.read_text(encoding="utf-8")
    m = FM_RE.match(text)
    if not m:
        return f"{skill_dir.name}: 没有 front matter，跳过"
    body = text[m.end():]
    # 上游正文必须真的在文件里：只剩 front matter + H1 + 适配段的文件说明曾经被写坏过。
    if len(body.strip()) < 400:
        return (f"{skill_dir.name}: 正文疑似为空（{len(body.strip())} 字符），"
                f"请先从上游恢复正文再运行本脚本")

    # 保留除 name/description 之外的上游键（version、allowed-tools、argument-hint…）
    # 上游有些 description 写成 `|` / `>` 多行块，逐行删会留下续行垃圾，所以用 yaml 解析。
    kept: list[str] = []
    try:
        import yaml
        data = yaml.safe_load(m.group(1)) or {}
        if isinstance(data, dict):
            data.pop("name", None)
            data.pop("description", None)
            if data:
                kept = yaml.safe_dump(data, allow_unicode=True, sort_keys=False,
                                      default_flow_style=False).strip().splitlines()
    except Exception:                                  # 没装 pyyaml 时退化为逐行删
        for line in m.group(1).splitlines():
            key = line.split(":", 1)[0].strip()
            if key in ("name", "description"):
                continue
            kept.append(line)

    header = [
        "---",
        f"name: {skill_dir.name}",
        f"description: {desc}",
        *kept,
        "---",
    ]
    # 正文开头的 H1 保留，适配段插在 H1 之后；没有 H1 就插在正文最前。
    block = ADAPT_OWN if skill_dir.name in HANDWRITTEN else ADAPT_BLOCK
    b = strip_block(body).lstrip("\r\n")
    if b.startswith("# "):
        nl = b.find("\n")
        head, rest = b[:nl], b[nl:]
        body = f"{head}\n\n{block}\n{rest}"
    else:
        body = f"{block}\n\n{b}"

    new_text = "\n".join(header) + "\n" + body

    # 防呆：正文一旦被写丢就是不可逆的（上游 _research 克隆不在仓库里），
    # 所以新文本比旧文本短 20% 以上就拒绝写入，让人工确认。
    if len(new_text) < len(text) * 0.8:
        return (f"{skill_dir.name}: 拒绝写入（{len(text)} -> {len(new_text)} 字符，"
                f"疑似丢失正文），请人工检查")

    f.write_text(new_text, encoding="utf-8")

    (skill_dir / "SOURCE.md").write_text(
        f"""# 来源与许可

- **上游仓库**：{repo}
- **上游技能名**：`{upstream}`
- **许可**：{lic}
- **在本预设中的适配**：{note}

本目录下的技能正文、参考文件与脚本均来自上述仓库（按原目录结构保留），
本预设只改写了 `SKILL.md` 的 front matter（`name` / `description`）并插入这段说明。
上游作者保留全部著作权；若上游作者要求下架，删除本目录即可，不影响预设其余部分。
""",
        encoding="utf-8",
    )
    return f"{skill_dir.name}: ok"


ADAPT_BLOCK = (
    "> **本预设适配**：本技能整合自上游开源技能，正文保留原文；"
    "中文场合的版式尺度、配色、字体与交付验收以本预设的 `ppt-design-system`、"
    "`deck-copywriting-zh`、`slide-visual-qa` 为准，冲突时以后者为准。"
    "完整出处见同目录 `SOURCE.md`。"
)

# 手写重写的技能（不沿用上游正文）：插入的说明段要讲清"重写"而非"保留原文"
ADAPT_OWN = (
    "> **本预设适配**：本技能在吸收上游 `academic-pptx-skill` 的实践要点后按中文科研汇报场景重写，"
    "上游英文原文与参考资料保留在 `references/`、`assets/`（见同目录 `SOURCE.md`）。"
    "版式尺度、配色、字体与验收标准以本预设的 `ppt-design-system`、`deck-copywriting-zh`、"
    "`slide-visual-qa` 为准。"
)

HANDWRITTEN = {"academic-deck-narrative"}


def main() -> int:
    for name, (desc, repo, upstream, lic, note) in ADAPT.items():
        d = SKILLS / name
        if not d.is_dir():
            print(f"missing skill dir: {d}", file=sys.stderr)
            continue
        print(rewrite(d, desc, repo, upstream, lic, note))
    # 校验描述长度（技能目录每轮都随请求发送）
    for name, (desc, *_rest) in ADAPT.items():
        if len(desc) > 300:
            print(f"WARN description 过长 ({len(desc)}): {name}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
