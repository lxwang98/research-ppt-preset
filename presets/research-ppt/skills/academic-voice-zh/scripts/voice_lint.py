#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""voice_lint.py —— 中文学术语体 / AI 腔 机械检查（学术语体 skill 的配套 lint）

只检查"能用正则判"的部分；断言强度是否越级、限定是否充分，仍要靠人读。

    python voice_lint.py deck.pptx
    python voice_lint.py deck.pptx --max-level P1     # 更严：P1 也视为失败
    python voice_lint.py deck.pptx --json             # 机器可读

退出码：0 无问题（或只有 P2）；1 存在 P0（--max-level P1 时 P1 也算）；2 仅有 P1/P2。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

try:
    from pptx import Presentation
except ImportError:  # pragma: no cover
    print("需要 python-pptx：pip install python-pptx", file=sys.stderr)
    raise SystemExit(3)

# ---------------------------------------------------------------- 词表

# 只收学术语体里基本不成立的词；"范式/闭环/生态位"在各自领域是真术语，不收
# （"新范式"是营销套话，单收）
MARKETING = ("赋能", "助力", "颠覆", "打造", "抓手", "新范式",
             "降维打击", "一站式", "全面打通", "护城河", "深度赋能")
EMPTY_END = ("综上所述", "理论意义", "实践价值", "奠定基础", "具有一定的", "发挥着重要作用")
RHETORIC = ("答案很简单", "核心只有一个", "说到底", "本质上就是", "简单来说")
ABSOLUTE = ("全部", "完全", "彻底", "必然", "毫无疑问", "众所周知", "毋庸置疑", "绝对")
# "全部（本文）"「全部来自」这类是术语或量词，不是绝对化断言 —— 后接括号/来自/为/由/是 的跳过
ABSOLUTE_RE = re.compile(
    r"(全部|完全|彻底|必然|毫无疑问|众所周知|毋庸置疑|绝对)"
    r"(?![（(]|来自|为|由|是|在)")
STRONG = ("显著", "大幅", "明显", "极大", "充分", "优异", "卓越", "非常", "巨大")
TRANSLATION = ("对于", "而言", "的背景下", "的重要性", "具有重要", "日益", "不断深入")
CONNECTORS = ("然而", "此外", "同时", "其次", "最后", "进而", "因此", "再者")
FIRST_CLAIM = ("首次", "第一次", "率先")

PARALLEL = (
    re.compile(r"不仅.{0,24}?(更|还|而且)"),
    re.compile(r"既要.{0,24}?又要"),
    re.compile(r"从.{1,12}到.{1,12}[，,]\s*从"),
    re.compile(r"既.{1,16}?又.{1,16}?[，,]?也"),
)

CJK = r"\u4e00-\u9fff"
RE_CJK_LATIN = re.compile(rf"[{CJK}][A-Za-z0-9]")
RE_HALF_PUNCT = re.compile(rf"[{CJK}][,;:!?]|[{CJK}]\(")
RE_EMOJI = re.compile("[\U0001F300-\U0001FAFF\u2600-\u27BF]")
RE_QUESTION = re.compile(r"[？?]")
# 括号引注：（Horvath 2013）／（López‑Otín et al, 2023）／(Gompertz 1825)
RE_CITE = re.compile(r"[（(][^（）()]{1,40}?(?:19|20)\d{2}[a-z]?[）)]")
# 作者语体：要点里"有谓语"的判据（动作/状态动词，不含泛化虚词）
VERBS = ("提升", "提高", "优于", "高于", "低于", "下降", "降低", "达到", "来自", "对应",
         "显示", "表明", "提示", "取决", "依赖", "导致", "覆盖", "承担", "减少", "增加",
         "维持", "保持", "支持", "一致", "优于", "接近", "超过", "缩短", "延长", "抵消",
         "解释", "替代", "替换", "转为", "降至", "升至", "翻倍", "减半", "触发", "抑制")


def cjk_len(text: str) -> int:
    return len(re.findall(f"[{CJK}]", text))


# ---------------------------------------------------------------- 工具

def sentences(text: str):
    """按句末标点与换行切句，供"无数字强断言"这类局部判定使用。"""
    for part in re.split(r"[。；！？\n\r]+", text):
        part = part.strip(" ·•-—\t")
        if part:
            yield part


def shape_texts(slide):
    """返回 [(位置标签, 文本)]，跳过空文本。"""
    out = []
    for shp in slide.shapes:
        if not getattr(shp, "has_text_frame", False):
            continue
        t = shp.text_frame.text.strip()
        if not t:
            continue
        top_in = None
        try:
            top_in = shp.top / 914400
        except Exception:
            pass
        label = "标题" if (top_in is not None and top_in < 1.6) else "正文"
        out.append((label, t))
    return out


def bullets_of(text: str):
    return [ln.strip(" ·•-—\t") for ln in text.splitlines() if ln.strip(" ·•-—\t")]


# ---------------------------------------------------------------- 检查

def lint_slide(idx: int, slide) -> list[dict]:
    issues: list[dict] = []

    def add(level, code, msg, excerpt=""):
        issues.append({"slide": idx, "level": level, "code": code,
                       "msg": msg, "excerpt": excerpt[:60]})

    blocks = shape_texts(slide)
    page = "\n".join(t for _, t in blocks)
    notes = ""
    if slide.has_notes_slide:
        notes = slide.notes_slide.notes_text_frame.text or ""

    title = next((t for lb, t in blocks if lb == "标题"), "")
    body = "\n".join(t for lb, t in blocks if lb == "正文")

    # --- P0 -----------------------------------------------------------------
    for lb, text in blocks:
        for w in MARKETING:
            if w in text:
                add("P0", "marketing", f"营销/空泛动词「{w}」：换具体机制或动作", text)
        for w in EMPTY_END:
            if w in text:
                add("P0", "empty-ending", f"空收尾表述「{w}」：结论页写机制—代价—边界", text)
        for w in RHETORIC:
            if w in text:
                add("P0", "rhetoric", f"演讲腔召唤句「{w}」：改为陈述句", text)
        for pat in PARALLEL:
            m = pat.search(text)
            if m:
                add("P0", "parallel", f"三段式排比「{m.group(0)}」：删掉修辞，留证据那一半", text)
        if "！" in text or "!" in text or RE_EMOJI.search(text):
            add("P0", "emotion", "感叹号 / emoji：页面文字不承载情绪", text)
    for sent in sentences(page):
        if any(w in sent for w in STRONG) and not re.search(r"\d", sent):
            hit = next(w for w in STRONG if w in sent)
            add("P0", "strong-no-number", f"「{hit}」没有数字或统计量支撑", sent)

    # --- P1 -----------------------------------------------------------------
    conn = [w for w in CONNECTORS if w in body]
    if len(conn) >= 3:
        add("P1", "connectors", f"连接词堆砌 {len(conn)} 个（{'/'.join(conn)}）：一页最多一转一列", body)
    if body.count("——") >= 2:
        add("P1", "emdash", f"破折号 {body.count('——')} 处：留一处，其余断句", body)
    fp = len(re.findall(r"我们|本文|笔者", page))
    if fp >= 3:
        add("P1", "first-person", f"第一人称 {fp} 次：学术语体允许无主句，删主语", page)
    for m_ in ABSOLUTE_RE.finditer(page):
        add("P1", "absolute", f"绝对化表达「{m_.group(1)}」：给条件或删掉", page)
    for w in TRANSLATION:
        if w in page:
            add("P1", "translation", f"翻译腔标记「{w}」：改为主语+动词+结果", page)
    m = RE_CJK_LATIN.search(page) or RE_HALF_PUNCT.search(page)
    if m:
        add("P1", "punct", f"中英/标点排版：`{m.group(0)}`，中文与英文数字间需空格，句读用全角", page)

    # 整齐强迫症：≥3 条要点、长度几乎一样、且换成同样的句法骨架
    for lb, text in blocks:
        if lb != "正文":
            continue
        items = bullets_of(text)
        if len(items) >= 3:
            lens = [len(i) for i in items]
            if max(lens) - min(lens) <= 2 and len(set(items)) == len(items):
                add("P2", "uniform",
                    f"{len(items)} 条要点长度差 ≤2 字（{lens}）：详略不均才是论证", text)

    # --- P1（作者语体：要点层面）-----------------------------------------------
    for lb, text in blocks:
        if lb != "正文":
            continue
        items = bullets_of(text)
        for it in items:
            n = cjk_len(it)
            if n > 24:
                add("P1", "point-too-long", f"要点 {n} 字（>24 字）：压成一行，其余移入备注", it)
        if len(items) >= 3 and not any(
                any(v in it for v in VERBS) or re.search(r"\d", it) for it in items):
            add("P1", "noun-pile",
                f"{len(items)} 条要点都没有谓语或数字：补一个动词/数字（作者语体少用名词堆叠）", text)
    if len(body) > 40 and not re.search(r"\d", body) and not RE_CITE.search(body):
        add("P1", "no-evidence", "整页无数字、无括号引注：补证据，或把判断降级为「提示/可能」", body)
    if RE_QUESTION.search(page):
        add("P1", "question", "页面出现问号（语料 0.05/千字）：改陈述句，设问只放讲稿备注", page)

    # --- P2 -----------------------------------------------------------------
    if len(title) > 24 and not title.isascii():
        add("P2", "long-title", f"标题 {len(title)} 字（>24）：可能塞了两个论点", title)
    for w in FIRST_CLAIM:
        if w in page and not re.search(r"\[\d+\]|et al\.|（\d{4}）|\(\d{4}\)", page):
            add("P2", "first-claim", f"「{w}」无引注：删掉或补对比对象", page)

    return issues


def lint(path: str) -> list[dict]:
    prs = Presentation(path)
    issues: list[dict] = []
    pages = []
    for i, slide in enumerate(prs.slides, 1):
        issues.extend(lint_slide(i, slide))
        pages.append("\n".join(t for _, t in shape_texts(slide)))
    # 整份 deck：既无括号引注、也无"来源"标注行，通常是证据链没落到页面上
    if (len(pages) >= 4 and not any(RE_CITE.search(p) for p in pages)
            and not any("来源" in p for p in pages)):
        issues.append({"slide": 0, "level": "P2", "code": "deck-no-citation",
                       "msg": "全篇没有一处（作者，年份）式引注、也没有来源行：学术汇报通常在页脚标出处",
                       "excerpt": ""})
    return issues


# ---------------------------------------------------------------- 输出

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="中文学术语体 / AI 腔检查")
    ap.add_argument("pptx")
    ap.add_argument("--max-level", default="P0", choices=["P0", "P1", "P2"],
                    help="达到该级别才算失败（默认 P0）")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)

    issues = lint(a.pptx)
    p0 = [i for i in issues if i["level"] == "P0"]
    p1 = [i for i in issues if i["level"] == "P1"]
    p2 = [i for i in issues if i["level"] == "P2"]

    if a.json:
        print(json.dumps({"file": a.pptx, "P0": p0, "P1": p1, "P2": p2},
                         ensure_ascii=False, indent=2))
    else:
        print(f"\n=== voice_lint: {os.path.basename(a.pptx)}  "
              f"P0 {len(p0)} / P1 {len(p1)} / P2 {len(p2)}")
        for level, items in (("P0", p0), ("P1", p1), ("P2", p2)):
            if not items:
                continue
            print(f"\n[{level}] {len(items)} 项")
            for it in items:
                print(f"  p{it['slide']:<2} {it['code']:<16} {it['msg']}")
                if it["excerpt"]:
                    print(f"        “{it['excerpt']}”")
        if not issues:
            print("\n✓ 未发现机械可判的语体问题（断言强度与限定仍需人工复核）")

    fail = {"P0": p0, "P1": p1, "P2": p2}
    if a.max_level == "P0":
        return 1 if p0 else (2 if p1 else 0)
    if a.max_level == "P1":
        return 1 if (p0 or p1) else (2 if p2 else 0)
    return 1 if (p0 or p1 or p2) else 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    sys.exit(main())
