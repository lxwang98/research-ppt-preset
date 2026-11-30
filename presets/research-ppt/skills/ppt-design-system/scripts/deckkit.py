# -*- coding: utf-8 -*-
"""deckkit — 科研汇报 PPT 的可执行设计系统（python-pptx）。

把 ppt-design-system/SKILL.md 里的栅格、字号阶梯、配色、三线表、页脚全部固化成函数，
调用方只需要给"论点 + 内容"，不用再算坐标。

    from deckkit import Deck
    d = Deck(palette="navy", footer="汇报人 ｜ 单位")
    d.cover(eyebrow="学位论文答辩", title="…", subtitle="…")
    d.section("02", "方法")
    d.content("双通道注意力把 F1 提升到 0.86")
    d.bullets(["要点一", "要点二"])
    d.save("out/deck.pptx")

约定：只出 16:9；字号只用 6 档；颜色只来自调色板；所有元素落在栅格内。
"""
from __future__ import annotations

import math
import os
from dataclasses import dataclass, field
from typing import Iterable, Sequence

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ---------------------------------------------------------------- 栅格与字号

SW, SH = 13.333, 7.5                 # 幻灯片尺寸（英寸）
MARGIN_L, MARGIN_R = 0.85, 0.85
MARGIN_T, MARGIN_B = 0.55, 0.30
BODY_W = SW - MARGIN_L - MARGIN_R   # 11.633
TITLE_T, TITLE_H = 0.55, 0.90
BODY_T, BODY_H = 1.72, 4.98
FOOT_T, FOOT_H = 6.85, 0.35
GUTTER = 0.42
FIG_W = 6.90
TXT_W = BODY_W - FIG_W - GUTTER     # 4.313

TYPE = {
    "cover_title": 40, "cover_sub": 20, "cover_eyebrow": 12, "cover_meta": 12,
    "h1": 26, "h2": 20, "section": 32, "body": 18, "caption": 12,
    "source": 10.5, "page": 10.5, "table_head": 14, "table_body": 12.5,
}
LINE_SPACING = 1.25

# ---------------------------------------------------------------- 配色

@dataclass
class Palette:
    name: str
    primary: str
    accent: str
    emphasis: str
    series: tuple = ()

INK = "16202B"
INK2 = "33404D"
MUTED = "6B7785"
RULE = "D8DEE6"
BG_ALT = "F5F7FA"
OK, WARN, BAD = "2E7D32", "B26A00", "B3261E"

PALETTES = {
    "navy":    Palette("深海蓝", "1F4E79", "2E75B6", "C55A11",
                       ("1F4E79", "2E75B6", "7FA6C9", "C55A11", "E8B04B")),
    "graphite": Palette("石墨", "24303A", "4E6E8E", "B5651D",
                        ("24303A", "4E6E8E", "A9B7C6", "B5651D", "D9A05B")),
    "green":   Palette("药谷绿", "1E4A3B", "2E7D5B", "C9A227",
                       ("1E4A3B", "2E7D5B", "8DBFA6", "C9A227", "E4C978")),
    "ochre":   Palette("农林赭", "4A3728", "8C5A2B", "4C7A62",
                       ("4A3728", "8C5A2B", "C49A6C", "4C7A62", "9BBF9F")),
    "indigo":  Palette("靛青", "14213D", "3D5A80", "A23B72",
                       ("14213D", "3D5A80", "8AA3C0", "A23B72", "D98BAF")),
    "gray":    Palette("打印灰阶", "1A1A1A", "6E6E6E", "B3261E",
                       ("1A1A1A", "6E6E6E", "A6A6A6", "D0D0D0", "B3261E")),
}

FONTS = {
    "zh": ("Microsoft YaHei", "Microsoft YaHei"),
    "en": ("Arial", "Arial"),
}

# plain 档位只允许一种文字颜色：正文墨色。凡出现这些"灰/次级墨色"一律压成 PLAIN_INK。
PLAIN_INK = "16202B"
PLAIN_INK_REMAP = {"1A1A1A", "33404D", "44505C", "3F4A56", "6B7785", "6B6B6B", "6E6E6E"}

# 两套版式档位（1.2.0 新增）
#   modern —— 本预设的默认现代版式：无衬线、页脚页码、图注/来源 muted、三色强调
#   plain  —— 用户本人例会 deck 的朴素版式：左上单行标题、无页脚页码无小标签、
#             图铺满版心、图下一句加粗结论、来源行只写纯引用且与正文同为墨色
PROFILES = {
    "modern": {
        "fonts": FONTS["zh"],          # (latin, ea)
        "footer": True,                # 画页脚与页码
        "left": MARGIN_L,              # 0.85
        "title_top": TITLE_T,          # 0.55
        "title_w": BODY_W,             # 11.633
        "body_w": BODY_W,
        "credit_pt": 10.5,
        "credit_color": MUTED,
        "credit_bold": False,
        "credit_y": FOOT_T,            # 6.85
        "bullet_w": FIG_W,             # 默认要点宽（左图右文）
    },
    "plain": {
        "fonts": ("Times New Roman", "楷体"),
        "footer": False,
        "left": 0.40,
        "title_top": 0.22,
        "title_w": 12.53,
        "body_w": 12.53,
        "credit_pt": 15,
        "credit_color": INK,           # 与正文同色，不用灰
        "credit_bold": True,
        "credit_y": 6.85,
        "bullet_w": 12.53,             # 朴素版式：要点占一整行
    },
}

# 来源行/引文行里不允许出现的前缀（1.2.0）
CREDIT_PREFIX = ("依据：", "依据:", "数据：", "数据:", "来源：", "来源:",
                 "资料来源", "原图取自", "图片取自", "出处：", "出处:",
                 "文献来源", "据统计", "注：")


def rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h.lstrip("#").upper())


# ---------------------------------------------------------------- 底层工具

def _apply_font(run, name: str, size: float, bold: bool = False, color: str = INK,
                ea: str | None = None):
    """同时设置 latin / ea / cs 字体，避免中文回退成宋体。

    name 是拉丁字体（Times New Roman / Arial），ea 是中文字体（楷体 / Microsoft YaHei）。
    plain 档位要的是"英文 Times New Roman + 中文楷体"，两者分开设置。
    """
    ea = ea or name
    f = run.font
    f.name = name
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:ea", ea), ("a:cs", ea)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def _set_bullet(p, char: str = "•", indent_in: float = 0.28, color: str = None):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(Emu(int(Inches(indent_in)))))
    pPr.set("indent", str(-Emu(int(Inches(indent_in)))))
    if color:
        buClr = etree.SubElement(pPr, qn("a:buClr"))
        srgb = etree.SubElement(buClr, qn("a:srgbClr"))
        srgb.set("val", color.upper())
    buFont = etree.SubElement(pPr, qn("a:buFont"))
    buFont.set("typeface", "Arial")
    buChar = etree.SubElement(pPr, qn("a:buChar"))
    buChar.set("char", char)


_TCPR_ORDER = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D",
               "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"]


def _cell_border(cell, edge: str, width_pt: float, color: str):
    """给单元格加一条实线边框；edge ∈ L/R/T/B。按 CT_TableCellProperties 顺序插入。"""
    local = {"L": "lnL", "R": "lnR", "T": "lnT", "B": "lnB"}[edge]
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("a:" + local)):
        tcPr.remove(old)
    ln = etree.Element(qn("a:" + local))
    ln.set("w", str(int(width_pt * 12700)))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    solid = etree.SubElement(ln, qn("a:solidFill"))
    srgb = etree.SubElement(solid, qn("a:srgbClr"))
    srgb.set("val", color.upper())
    pos = len(tcPr)
    for i, child in enumerate(tcPr):
        name = etree.QName(child).localname
        if name in _TCPR_ORDER and _TCPR_ORDER.index(name) > _TCPR_ORDER.index(local):
            pos = i
            break
    tcPr.insert(pos, ln)


def _textbox(slide, left, top, width, height, *, anchor=MSO_ANCHOR.TOP,
             wrap=True, inset=0.0):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    tf.vertical_anchor = anchor
    for attr in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, attr, Inches(inset))
    return tb


def est_lines(text: str, width_in: float, size_pt: float) -> int:
    """估算行数（CJK 按 1 字宽 = 1 em，西文按 0.55 em）。用于溢出预警。"""
    usable_pt = width_in * 72.0 - 2
    em_cjk = size_pt
    em_lat = size_pt * 0.55
    lines, cur = 1, 0.0
    for ch in text:
        w = em_cjk if ord(ch) > 0x2E7F else em_lat
        if cur + w > usable_pt:
            lines += 1
            cur = 0.0
        cur += w
    return lines


# ---------------------------------------------------------------- Deck

@dataclass
class Deck:
    palette: str = "navy"
    lang: str = "zh"
    footer: str = ""
    page_fmt: str = "{n} / {total}"
    profile: str = "modern"        # modern | plain（见 PROFILES）
    warn: list = field(default_factory=list)

    def __post_init__(self):
        if self.palette not in PALETTES:
            raise ValueError(f"unknown palette {self.palette!r}; choose from {list(PALETTES)}")
        if self.profile not in PROFILES:
            raise ValueError(f"unknown profile {self.profile!r}; choose from {list(PROFILES)}")
        self.pal = PALETTES[self.palette]
        self.p = PROFILES[self.profile]
        self.font_lat, self.font_ea = self.p["fonts"]
        self.prs = Presentation()
        self.prs.slide_width = Inches(SW)
        self.prs.slide_height = Inches(SH)
        self.blank = self.prs.slide_layouts[6]
        self.counted = []          # 参与页码的内容页
        self.page_slots = []       # 待回填页码的文本框
        self._section_no = 0
        self.body_left = None   # 导航轨布局时的正文左边距
        self.body_width = None

    # -- 基本页 ---------------------------------------------------------
    def _slide(self):
        return self.prs.slides.add_slide(self.blank)

    def _para(self, p, text, size, color, bold=False, align=PP_ALIGN.LEFT,
              first=False, space_after=0.0, space_before=0.0, spacing=LINE_SPACING):
        p.alignment = align
        p.line_spacing = spacing
        p.space_after = Pt(space_after)
        p.space_before = Pt(space_before)
        run = p.add_run()
        run.text = text
        _apply_font(run, self.font_lat, size, bold, color, ea=self.font_ea)
        return p

    def _fill(self, shape, color):
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(color)
        shape.line.fill.background()
        shape.shadow.inherit = False

    def _write_lines(self, tf, text: str, size, color, bold=False,
                     align=PP_ALIGN.LEFT, spacing=LINE_SPACING):
        """支持用 \\n 手工断行（避免封面/标题出现孤字），每行一个 paragraph。"""
        lines = str(text).split("\n")
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            self._para(p, line, size, color, bold=bold, align=align, spacing=spacing)
        return lines

    # -- 封面 -----------------------------------------------------------
    def cover(self, title: str, subtitle: str = "", eyebrow: str = "", meta: str = ""):
        s = self._slide()
        L = MARGIN_L
        y = 2.25
        if eyebrow:
            tb = _textbox(s, L, y - 0.55, BODY_W, 0.32)
            p = tb.text_frame.paragraphs[0]
            self._para(p, eyebrow, TYPE["cover_eyebrow"], self.pal.primary, bold=True)
            p.runs[0]._r.get_or_add_rPr().set("spc", "120")
        tb = _textbox(s, L, y, BODY_W, 1.55)
        lines = self._write_lines(tb.text_frame, title, TYPE["cover_title"], INK,
                                  bold=True, spacing=1.15)
        n = max(est_lines(t, BODY_W, TYPE["cover_title"]) for t in lines)
        if n > 1 or len(lines) > 2:
            self.warn.append(f"封面主标题疑似超宽：{title[:18]}…（{len(lines)} 行）")
        y2 = y + TYPE["cover_title"] * 1.15 / 72.0 * len(lines) + 0.42
        if subtitle:
            tb2 = _textbox(s, L, y2, BODY_W, 0.95)
            self._write_lines(tb2.text_frame, subtitle, TYPE["cover_sub"], INK2,
                              spacing=1.3)
        # 分隔线 + 元信息
        line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(L), Inches(5.72),
                                  Inches(BODY_W), Pt(0.75))
        self._fill(line, RULE)
        if meta:
            tb3 = _textbox(s, L, 5.95, BODY_W, 0.40)
            self._para(tb3.text_frame.paragraphs[0], meta, TYPE["cover_meta"], MUTED)
        return s

    def set_body(self, left=None, width=None):
        """锁定正文区几何（放左侧导航轨时用：set_body(left=2.72, width=10.2)）。"""
        if left is not None:
            self.body_left = left
        if width is not None:
            self.body_width = width
        return self

    def _geom(self, left, width, default_w_key="body_w"):
        L = left if left is not None else (
            self.body_left if self.body_left is not None else self.p["left"])
        if width is not None:
            return L, width
        base = self.p[default_w_key]
        if self.body_left is None:
            return L, base
        # 版心右移了多少，默认宽度就减多少（守卫最小宽度）
        shift = self.body_left - self.p["left"]
        W = self.body_width if self.body_width is not None else max(2.0, base - shift)
        if default_w_key != "body_w":
            W = max(2.0, base - shift)
        return L, W

    # -- 左侧章节导航（文献汇报 / 工作汇报模板的"进度轨"） ----------------
    def rail(self, sections, active: int, *, x=None, y: float = 2.10,
             w: float = 2.55, gap: float = 1.02, size: float = 14):
        """在页面左侧竖排章节名，active 那一条加粗（modern 用墨色 + 灰，plain 全墨色）。

        文献汇报/工作汇报的参考 deck 用一条常驻导航轨表示"现在讲到第几节"，
        比每页一个章节封面更省页数，听众也不会迷路。节数多时自动压缩行距，
        保证最后一条落在下边距之上（下边距 0.30 in）。
        """
        x = self.p["left"] if x is None else x
        if not 0 <= active < len(sections):
            raise ValueError(f"active 越界：{active} / {len(sections)}")
        n = len(sections)
        bottom = SH - 0.85          # 停在来源行之上，别压到下边距
        if n > 1:
            gap = min(gap, (bottom - y - 0.46) / (n - 1))
            if gap < 0.62:
                y = max(0.55, bottom - 0.46 - gap * (n - 1))
                self.warn.append(f"导航轨 {n} 节已压缩到 {gap:.2f} in 行距，建议分节或减字")
        s = self.prs.slides[-1]
        for i, name in enumerate(sections):
            tb = _textbox(s, x, y + i * gap, w, 0.46)
            color = INK if i == active else MUTED
            self._para(tb.text_frame.paragraphs[0], name, size, color, bold=(i == active))
        return s

    # -- 章节页 ---------------------------------------------------------
    def section(self, number: str, title: str, subtitle: str = "", total: int | None = None):
        s = self._slide()
        band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0,
                                  Inches(SW), Inches(SH))
        self._fill(band, self.pal.primary)
        self._section_no += 1
        tb = _textbox(s, MARGIN_L, 0.55, BODY_W, 0.35)
        label = f"{number} / {total:02d}" if total else str(number)
        self._para(tb.text_frame.paragraphs[0], label, 12, "FFFFFF", bold=True)
        tb2 = _textbox(s, MARGIN_L, 2.85, BODY_W, 1.10)
        self._para(tb2.text_frame.paragraphs[0], title, TYPE["section"], "FFFFFF", bold=True)
        if subtitle:
            tb3 = _textbox(s, MARGIN_L, 3.85, BODY_W, 0.60)
            self._para(tb3.text_frame.paragraphs[0], subtitle, TYPE["body"], "E8EEF5")
        return s

    # -- 内容页框架 -----------------------------------------------------
    def content(self, action_title: str, *, numbered: bool = True, footer: bool = True):
        s = self._slide()
        L, W = self._geom(None, None, "title_w")
        tb = _textbox(s, L, self.p["title_top"], W, TITLE_H)
        lines = self._write_lines(tb.text_frame, action_title, TYPE["h1"], INK,
                                  bold=True, spacing=1.15)
        n = max(est_lines(t, W, TYPE["h1"]) for t in lines)
        if n > 1:
            self.warn.append(f"行动标题超宽换行（>1 行/32 字）：{action_title[:18]}…")
        if numbered:
            self.counted.append(s)
        if footer and self.p["footer"]:
            self._footer(s)
        return s

    def credit(self, text: str, *, left=None, top=None, width=None):
        """来源行 / 引文行（1.2.0）。

        只写引文本体：`Singh S et al 2024, Microbiome`；多条用"；"分隔。
        不写"依据：/数据：/原图取自"，不写"仅裁取面板"这类说明——许可与图内口径进备注。
        plain 档位：15 pt 加粗、墨色、楷体＋Times New Roman；
        modern 档位：10.5 pt muted（保留下边距的脚注外观）。
        """
        left, width = self._geom(left, width, "body_w")
        size = self.p["credit_pt"]
        if any(text.startswith(pf) for pf in CREDIT_PREFIX):
            self.warn.append(f"来源行带了前缀（应只写作者 et al 年份, 期刊）：{text[:24]}")
        # 一条来源行必须在一行内（两行会压到页底）：长串先降字号，最低 11 pt
        while size > 11 and est_lines(text, width, size) > 1:
            size = max(11.0, size - 1.0)
        n = est_lines(text, width, size)
        y = top if top is not None else self.p["credit_y"]
        if n > 1 and top is None:
            y -= (n - 1) * size * 1.15 / 72.0          # 折行时整体上移，避免压到页底
        if n > 1:
            self.warn.append(f"来源行在 {size:.0f} pt 仍折行，建议删后缀或拆到备注：{text[:24]}")
        tb = _textbox(self.prs.slides[-1], left, y, width, 0.30 * n + 0.10)
        self._write_lines(tb.text_frame, text, size, self.p["credit_color"],
                          bold=self.p["credit_bold"], spacing=1.15)
        return tb

    def _footer(self, s):
        if not self.p["footer"]:          # plain 档位：没有页脚、没有页码
            return
        if self.footer:
            tb = _textbox(s, MARGIN_L, FOOT_T, 8.0, FOOT_H)
            self._para(tb.text_frame.paragraphs[0], self.footer, TYPE["source"], MUTED)
        tb2 = _textbox(s, SW - MARGIN_R - 2.0, FOOT_T, 2.0, FOOT_H)
        p = tb2.text_frame.paragraphs[0]
        self._para(p, self.page_fmt.format(n=len(self.counted), total="?"),
                   TYPE["page"], MUTED, align=PP_ALIGN.RIGHT)
        self.page_slots.append(tb2)

    # -- 文本块 ---------------------------------------------------------
    def bullets(self, items: Sequence[str], *, left=None, top=BODY_T,
                width=None, size=TYPE["body"], numbered=False, gap=14):
        left, width = self._geom(left, width, "bullet_w")
        body = "\n".join(items)
        need = sum(est_lines(t, width, size) for t in items) * (size * LINE_SPACING) / 72.0
        need += (len(items) - 1) * gap / 72.0
        if need > BODY_H:
            self.warn.append(f"要点区估算高 {need:.2f}in > {BODY_H}in，删一条或换页：{items[0][:14]}…")
        tb = _textbox(self.prs.slides[-1], left, top, width, min(need + 0.2, BODY_H))
        tf = tb.text_frame
        for i, t in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            self._para(p, t, size, INK2, space_after=gap)
            if numbered:
                _set_bullet(p, char=f"{i + 1}.", indent_in=0.34)
            else:
                _set_bullet(p, indent_in=0.28)
        return tb

    def h2(self, text: str, *, left=None, top=BODY_T, width=None):
        left = self.p["left"] if left is None else left
        width = self.p["bullet_w"] if width is None else width
        tb = _textbox(self.prs.slides[-1], left, top, width, 0.40)
        self._para(tb.text_frame.paragraphs[0], text, TYPE["h2"], self.pal.primary, bold=True)
        return tb

    def callout(self, text: str, *, left=None, top=5.72, width=None,
                color=None, size=TYPE["body"]):
        """一句 'so what' 结论条：左侧 3pt 色条 + 文字，不用底色块。"""
        left = self.p["left"] if left is None else left
        width = self.p["body_w"] if width is None else width
        color = color or self.pal.emphasis
        n = est_lines(text, width - 0.22, size)
        h = size * 1.22 / 72.0 * n
        bar = self.prs.slides[-1].shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(left), Inches(top + 0.02),
            Pt(3), Inches(h))
        self._fill(bar, color)
        tb = _textbox(self.prs.slides[-1], left + 0.18, top, width - 0.18, h + 0.1)
        self._para(tb.text_frame.paragraphs[0], text, size, INK, bold=True)
        return tb

    # -- 图 -------------------------------------------------------------
    def figure(self, path: str, *, caption="", source="", credit=None, left=None,
               top=BODY_T, width=None, max_h=BODY_H):
        left = self.p["left"] if left is None else left
        width = self.p["body_w"] if width is None else width
        from PIL import Image
        with Image.open(path) as im:
            pw, ph = im.size
        # 图注 + 来源要留出空间，别压到底部页脚带（modern 有页脚，plain 无）
        reserve = 0.0
        if caption:
            reserve += 0.10 + 0.30
        if source:
            reserve += 0.26
        if self.p["footer"] and (caption or source):
            max_h = min(max_h, FOOT_T - 0.06 - top - reserve)
        w, h = width, width * ph / pw
        if h > max_h:
            h, w = max_h, max_h * pw / ph
        l = left + (width - w) / 2
        self.prs.slides[-1].shapes.add_picture(path, Inches(l), Inches(top), Inches(w), Inches(h))
        y = top + h + 0.10
        if caption:
            tb = _textbox(self.prs.slides[-1], left, y, width, 0.46)
            cl = self._write_lines(tb.text_frame, caption, TYPE["caption"], MUTED, spacing=1.2)
            y += TYPE["caption"] * 1.2 / 72.0 * sum(
                est_lines(t, width, TYPE["caption"]) for t in cl) + 0.06
        if source:
            tb2 = _textbox(self.prs.slides[-1], left, y, width, 0.26)
            self._para(tb2.text_frame.paragraphs[0], source, TYPE["source"], MUTED)
            y += TYPE["source"] * 1.2 / 72.0
        if credit:
            self.credit(credit, left=left, width=width)
        return y + 0.12

    # -- 三线表 ---------------------------------------------------------
    def three_line_table(self, header: Sequence[str], rows: Sequence[Sequence[str]], *,
                         left=MARGIN_L, top=BODY_T, width=BODY_W,
                         col_widths=None, highlight_col: int = None,
                         highlight_values: Iterable[str] = (), caption="",
                         source="", row_h=0.34, size=TYPE["table_body"]):
        nrow, ncol = len(rows) + 1, len(header)
        h = row_h * nrow
        if top + h > FOOT_T - 0.20:
            self.warn.append(f"表格高 {h:.2f}in 超出正文区，删行或缩小 row_h：{header[0]}")
        gf = self.prs.slides[-1].shapes.add_table(
            nrow, ncol, Inches(left), Inches(top), Inches(width), Inches(h))
        tbl = gf.table
        tbl.first_row = False
        tbl.horz_banding = False
        if col_widths:
            total = sum(col_widths)
            for i, cw in enumerate(col_widths):
                tbl.columns[i].width = Emu(int(Inches(width) * cw / total))

        def _num(v):
            s = str(v).replace("+", "").replace("%", "").replace("−", "-").strip()
            try:
                return float(s)
            except ValueError:
                return None

        # 高亮：默认高亮该列最优值（学术三线表的惯例），只有指定值时才按值匹配
        hi_cells = set()
        if highlight_col is not None:
            if highlight_values:
                hi = {str(v) for v in highlight_values}
                hi_cells = {(r, highlight_col) for r, row in enumerate(rows)
                            if str(row[highlight_col]) in hi}
            else:
                pairs = [(_num(row[highlight_col]), r) for r, row in enumerate(rows)]
                pairs = [(v, r) for v, r in pairs if v is not None]
                if pairs:
                    best = max(v for v, _ in pairs)
                    hi_cells = {(r, highlight_col) for v, r in pairs if v == best}

        def _cell(cell, text, bold, color, align, size_pt):
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.background()
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = align
            p.line_spacing = 1.0
            run = p.add_run()
            run.text = str(text)
            _apply_font(run, self.font_lat, size_pt, bold, color)

        def _num_col(i):
            vals = [str(r[i]) for r in rows]
            return sum(1 for v in vals if v.replace(".", "", 1).replace("%", "")
                       .replace("−", "-").replace("-", "").replace("+", "").isdigit()) > len(vals) / 2

        aligns = [PP_ALIGN.RIGHT if _num_col(i) else PP_ALIGN.LEFT for i in range(ncol)]
        for i in range(ncol):
            c = tbl.cell(0, i)
            _cell(c, header[i], True, INK, aligns[i], TYPE["table_head"])
        for r, row in enumerate(rows, start=1):
            for i in range(ncol):
                c = tbl.cell(r, i)
                txt = str(row[i])
                is_hi = (r - 1, i) in hi_cells
                _cell(c, txt, is_hi, self.pal.emphasis if is_hi else INK2,
                      aligns[i], size)
        for r in range(nrow):
            tbl.rows[r].height = Inches(row_h)
            for i in range(ncol):
                c = tbl.cell(r, i)
                if r == 0:
                    _cell_border(c, "T", 1.5, INK)
                    _cell_border(c, "B", 0.75, INK)
                if r == nrow - 1:
                    _cell_border(c, "B", 1.5, INK)
        y = top + h + 0.08
        if caption:
            tb = _textbox(self.prs.slides[-1], left, y, width, 0.30)
            self._para(tb.text_frame.paragraphs[0], caption, TYPE["caption"], MUTED)
            y += 0.24
        if source:
            tb2 = _textbox(self.prs.slides[-1], left, y, width, 0.26)
            self._para(tb2.text_frame.paragraphs[0], source, TYPE["source"], MUTED)
            y += 0.24
        return y

    # -- 备注 / 保存 ----------------------------------------------------
    def notes(self, text: str):
        self.prs.slides[-1].notes_slide.notes_text_frame.text = text

    def _force_plain_ink(self):
        """plain 档位：把墨色/次级墨色/灰色/调色板强调色统一压成 #16202B（白字不动）。"""
        remap = set(PLAIN_INK_REMAP) | {self.pal.primary, self.pal.accent, self.pal.emphasis}

        def fix(tf):
            for para in tf.paragraphs:
                for run in para.runs:
                    try:
                        if str(run.font.color.rgb) in remap:
                            run.font.color.rgb = RGBColor.from_string(PLAIN_INK)
                    except (AttributeError, TypeError, ValueError):
                        pass
        for slide in self.prs.slides:
            for sh in slide.shapes:
                if sh.has_text_frame:
                    fix(sh.text_frame)
                if getattr(sh, "has_table", False) and sh.has_table:
                    for row in sh.table.rows:
                        for cell in row.cells:
                            fix(cell.text_frame)

    def save(self, path: str):
        total = len(self.counted)
        for i, tb in enumerate(self.page_slots, start=1):
            run = tb.text_frame.paragraphs[0].runs[0]
            run.text = self.page_fmt.format(n=i, total=total)
        if self.profile == "plain":
            self._force_plain_ink()
        out = os.path.abspath(path)
        os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
        self.prs.save(out)
        if self.warn:
            print("[deckkit] 版式预警：")
            for w in self.warn:
                print("  -", w)
        print(f"[deckkit] saved {out}  ({len(self.prs.slides)} slides, {total} numbered)")
        return out


__all__ = ["Deck", "PALETTES", "TYPE", "est_lines"]
