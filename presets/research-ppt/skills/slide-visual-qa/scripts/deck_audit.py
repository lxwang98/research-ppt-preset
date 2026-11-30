# -*- coding: utf-8 -*-
"""deck_audit — 对 .pptx 做机器可查的版式审计（视觉 QA 的第一道闸）。

    python deck_audit.py out/demo.pptx --expect 6 --profile meeting
    python deck_audit.py user_deck.pptx --profile plain      # 朴素档位：全黑文字、纯引用来源行、无页脚页码

检查项：
  1. 画布比例与页数
  2. 元素越界（页边距外）
  3. 元素重叠（文本框/图片/表格两两交叠面积 > 阈值）
  4. 字号：出现档位是否合规、正文是否 < 16 pt
  5. 行动标题启发式：长度、禁用词、是否陈述句
  6. 正文词数（CJK 字数）> 40
  7. 占位符残留（TODO/待补充/xxx/Lorem）
  8. 图片有效分辨率（按显示尺寸折算 dpi）
  9. 备注缺失
 10. 来源行/引文行格式（1.2.0）：前缀词、"作者 et al 年份, 期刊"、"许可/口径说明应进备注"
 11. 文字颜色（1.2.0）：plain 档位要求全篇只有墨色 #16202B
 12. 页脚与页码（1.2.0）：plain 档位不允许出现

退出码：0 全部通过；1 有 ERROR；2 仅 WARN。
"""
from __future__ import annotations

import argparse
import os
import re
import sys

from pptx import Presentation
from pptx.util import Emu

EMU_IN = 914400.0
ALLOWED_PT = {40, 32, 26, 20, 18, 16, 15, 14, 13.5, 13, 12.5, 12, 10.5}
MIN_BODY_PT = 16.0
BANNED_TITLE = ("研究背景", "结果展示", "结果分析", "方法介绍", "关键技术介绍", "小结",
                "概述", "谢谢聆听", "感谢聆听", "谢谢", "致谢")
PLACEHOLDER = ("todo", "待补充", "xxx", "xxxx", "lorem", "占位", "tbd", "???")
MARGIN_TOL_IN = 0.03

# ---- 来源行 / 引文行（1.2.0） -------------------------------------------------
INK_HEX = {"16202B"}
CREDIT_PREFIX = ("依据：", "依据:", "数据：", "数据:", "来源：", "来源:",
                 "资料来源", "原图取自", "图片取自", "出处：", "出处:",
                 "文献来源", "据统计", "注：")
# 目标格式：`Singh S et al 2024, Microbiome`（作者 et al 年份, 期刊）
CREDIT_OK = re.compile(r"[A-Z][A-Za-z\-\u00C0-\u024F']+\s+[A-Z]{1,3}\s+et\s+al\.?\s+\d{4},\s*\S")
# 许可与图内口径说明 —— 应该写进备注，而不是放在页面上
CREDIT_NOTE = ("CC BY", "仅裁取", "仅截取", "面板）", "面板)", "不可直接合并",
               "详见综述", "见附录", "数据来源见")
FOOTER_BAND_IN = 6.70
PAGE_NO = re.compile(r"^\s*\d+\s*[/／]\s*\d+\s*$")

# ---- 两类组会汇报的固定骨架（1.2.0） -----------------------------------------
# 章节名允许的写法差异（"研究背景和意义"/"研究背景及意义"）按关键词匹配，不要求逐字一致。
SKELETONS = {
    "lit": ["文献基本信息", "研究背景", "研究思路", "技术路线", "研究结果", "研究启示"],
    "work": ["研究背景", "技术路线", "前期进展", "近期进展", "下一步计划"],
}
# 章节名本身就是话题标签，但它出现在章节页上是合规的：允许"标签 + 极短限定"
LABEL_SUFFIX_TOL = 3


def shape_text(shp) -> str:
    if getattr(shp, "has_text_frame", False) and shp.text_frame.text.strip():
        return shp.text_frame.text.strip()
    if getattr(shp, "has_table", False):
        return " ".join(c.text for r in shp.table.rows for c in r.cells if c.text.strip())
    return ""


def is_topic_label(title: str) -> bool:
    """标题是否只是"话题标签"。章节页常叫"研究背景及意义"，这类短限定放行。"""
    t = re.sub(r"[\s：:，,。.？！!?]", "", title)
    for b in BANNED_TITLE:
        if t == b:
            return True
        if b in t and len(t) <= len(b) + LABEL_SUFFIX_TOL and t.startswith(b):
            return True
    return False


def check_skeleton(prs, kind: str, errors, warns):
    """检查文献汇报(lit)/工作汇报(work)的必备章节是否齐全、顺序是否正确。"""
    need = SKELETONS[kind]
    texts, hits = [], []
    for i, slide in enumerate(prs.slides, start=1):
        buf = []
        for shp in slide.shapes:
            t = shape_text(shp)
            if t:
                buf.append(t)
        page = "\n".join(buf)
        texts.append(page)
        for k in need:
            if k in page and (k not in [h[0] for h in hits]):
                hits.append((k, i))
    missing = [k for k in need if k not in [h[0] for h in hits]]
    if missing:
        errors.append(f"骨架缺章节：{'、'.join(missing)}（{kind} 型汇报必须有："
                      f"{' → '.join(need)}）")
    order = [h[0] for h in hits]
    if order != [k for k in need if k in order]:
        warns.append(f"章节顺序与骨架不一致：{' → '.join(order)}")
    for k, i in hits:
        if i == len(prs.slides):
            warns.append(f"「{k}」落在最后一页，之后没有正文")
    # 文献基本信息页：期刊名 / 影响因子 / 发表日期 / 期刊简介
    if kind == "lit":
        idx = dict((k, i) for k, i in hits).get("文献基本信息")
        if idx:
            page = texts[idx - 1]
            has_summary_table = any(
                getattr(shp, "has_table", False) and len(shp.table.rows) >= 6
                for shp in prs.slides[idx - 1].shapes)
            items = [
                ("期刊名", ()),                                   # 无法机判，跳过
                ("影响因子", ("影响因子", "IF", "Impact Factor")),
                ("发表日期", ("发表", "日期", "在线", "卷", "期")),
                ("期刊简介", ("简介", "出版社", "分区", "Q1", "Q2", "scope")),
            ]
            if has_summary_table:            # 主题汇报/汇总表：四项改由表头承担
                items = [it for it in items if it[0] == "影响因子"]
            lack = [name for name, keys in items
                    if keys and not any(k.lower() in page.lower() for k in keys)]
            if lack:
                warns.append("文献基本信息页缺：" + "、".join(lack) +
                             "（期刊名、影响因子、发表日期、期刊简介四项要写全，IF 与分区注明年份）")


def bbox(shp):
    return shp.left / EMU_IN, shp.top / EMU_IN, \
           (shp.left + shp.width) / EMU_IN, (shp.top + shp.height) / EMU_IN


def overlap_ratio(a, b):
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    iw = min(ax2, bx2) - max(ax1, bx1)
    ih = min(ay2, by2) - max(ay1, by1)
    if iw <= 0 or ih <= 0:
        return 0.0
    inter = iw * ih
    small = min((ax2 - ax1) * (ay2 - ay1), (bx2 - bx1) * (by2 - by1))
    return inter / small if small > 0 else 0.0


def cjk_count(s: str) -> int:
    return sum(1 for ch in s if ord(ch) > 0x2E7F)


def est_lines(text: str, width_in: float, size_pt: float) -> int:
    usable = width_in * 72.0 - 2
    lines, cur = 1, 0.0
    for ch in text:
        w = size_pt if ord(ch) > 0x2E7F else size_pt * 0.55
        if cur + w > usable:
            lines += 1
            cur = 0.0
        cur += w
    return max(lines, text.count("\n") + 1)


def first_size(shp):
    if not getattr(shp, "has_text_frame", False):
        return None
    for p in shp.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size:
                return r.font.size.pt
    return None


def text_rect(shp):
    """用字号与换行估算"文字实际占的高度"，避免把空文本框的下半截当成重叠。"""
    x1, y1, x2, y2 = bbox(shp)
    if not getattr(shp, "has_text_frame", False) or not shp.text_frame.text.strip():
        return (x1, y1, x2, y2)
    size = first_size(shp) or 18
    w = x2 - x1
    lines = est_lines(shp.text_frame.text, w, size)
    h = min(y2 - y1, lines * size * 1.25 / 72.0 + 0.04)
    return (x1, y1, x2, y1 + h)


def audit(path: str, profile: str = "meeting", expect: int | None = None,
          skeleton: str | None = None) -> int:
    prs = Presentation(path)
    sw, sh = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN
    ratio = sw / sh
    errors, warns = [], []
    if abs(ratio - 16 / 9) > 0.01:
        warns.append(f"画布 {sw:.2f}×{sh:.2f} in（{ratio:.3f}），非 16:9")
    n = len(prs.slides)
    if expect and n != expect:
        warns.append(f"页数 {n} ≠ 预期 {expect}")
    if profile == "defense" and n > 30:
        warns.append(f"答辩 deck {n} 页，建议 ≤ 28")
    if profile == "meeting" and n > 20:
        warns.append(f"会议 deck {n} 页，建议 ≤ 18")

    for idx, slide in enumerate(prs.slides, start=1):
        tag = f"P{idx}"
        shapes = [s for s in slide.shapes if s.shape_type is not None]
        slide_area = sw * sh
        boxes = []
        for shp in shapes:
            x1, y1, x2, y2 = bbox(shp)
            # 满版色块（章节页底、装饰条）不参与重叠判定
            is_bg = (x2 - x1) * (y2 - y1) >= 0.95 * slide_area
            if not is_bg:
                boxes.append((shp, text_rect(shp)))
        for shp in shapes:
            x1, y1, x2, y2 = bbox(shp)
            # 1) 越界
            if x1 < -MARGIN_TOL_IN or y1 < -MARGIN_TOL_IN or \
               x2 > sw + MARGIN_TOL_IN or y2 > sh + MARGIN_TOL_IN:
                warns.append(f"{tag} 越界：{shape_text(shp)[:14] or shp.shape_type}"
                             f" ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f})")
            # 2) 字号
            if getattr(shp, "has_text_frame", False):
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size is None:
                            warns.append(f"{tag} 未显式设字号：{r.text[:14]}")
                            continue
                        pt = r.font.size.pt
                        if abs(pt - round(pt * 2) / 2) > 0.01:
                            warns.append(f"{tag} 非标字号 {pt} pt：{r.text[:14]}")
                        if pt not in ALLOWED_PT and pt < 40:
                            warns.append(f"{tag} 字号 {pt} 不在档位表：{r.text[:14]}")
            # 3) 占位符
            t = shape_text(shp)
            low = t.lower()
            for bad in PLACEHOLDER:
                if bad in low:
                    errors.append(f"{tag} 占位符残留 '{bad}'：{t[:24]}")
            # 4) 图片有效 dpi
            if getattr(shp, "shape_type", None) == 13 and getattr(shp, "image", None):
                px = shp.image.size[0]
                inw = shp.width / EMU_IN
                dpi = px / inw if inw else 0
                if dpi < 150:
                    warns.append(f"{tag} 图片有效 {dpi:.0f} dpi（< 150），放大后发虚")
        # 5) 重叠：只报文本框/图片/表格之间的显著交叠
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i][1], boxes[j][1]
                r = overlap_ratio(a, b)
                if r > 0.22:
                    ta = shape_text(boxes[i][0])[:12] or "shape"
                    tb = shape_text(boxes[j][0])[:12] or "shape"
                    warns.append(f"{tag} 元素重叠 {r:.0%}：「{ta}」×「{tb}」")
        # 6) 标题启发式 + 正文词数
        title = ""
        for shp in shapes:
            if shp.top / EMU_IN < 1.6 and shape_text(shp):
                title = shape_text(shp)
                break
        if title:
            plain = title.replace("\n", "")
            if is_topic_label(plain):
                errors.append(f"{tag} 标题是话题标签不是结论：{plain[:20]}")
            if cjk_count(plain) > 24:
                warns.append(f"{tag} 标题 {cjk_count(plain)} 字（> 24），可能换行")
            if plain.endswith(("。", "；")) or plain.endswith("."):
                warns.append(f"{tag} 标题带句末标点：{plain[:20]}")
        body = 0
        for shp in shapes:
            if shp.top / EMU_IN < 1.6:
                continue
            if not getattr(shp, "has_text_frame", False):
                continue
            size = first_size(shp)
            if not size or size < MIN_BODY_PT:
                continue
            # 粗体单行（结论条 callout）不计入"正文词数"，它属于标题层的论点
            runs = [r for p in shp.text_frame.paragraphs for r in p.runs if r.text.strip()]
            if len(shp.text_frame.paragraphs) == 1 and runs and all(r.font.bold for r in runs):
                continue
            body += cjk_count(shp.text_frame.text)
        limit = 60 if idx == n else 40          # 末页（结论）允许 60 字
        page_txt = "".join(shape_text(x) for x in shapes)
        if "文献基本信息" in page_txt:           # 元数据卡片，天然字多
            limit = 140
        if body > limit:
            warns.append(f"{tag} 正文 {body} 字（> {limit}），听众会在读字")
        # 8) 来源行格式 / 文字颜色 / 页脚页码（1.2.0）
        plain = (profile == "plain")
        for shp in shapes:
            t = shape_text(shp)
            if not t:
                continue
            if plain and getattr(shp, "has_text_frame", False):
                bad = set()
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        try:
                            col = str(r.font.color.rgb).upper()
                        except Exception:
                            col = ""
                        if col and col not in INK_HEX:
                            bad.add(col)
                if bad:
                    errors.append(f"{tag} 文字颜色 {sorted(bad)}（plain 档位要求全篇墨色 #16202B）：{t[:14]}")
            hit = [pf for pf in CREDIT_PREFIX if pf in t]
            looks_bib = (" et al" in t) or bool(re.search(r"\d{4},", t))
            if hit and looks_bib:
                msg = f"{tag} 来源行带了前缀 {hit[0]!r}（只写作者 et al 年份, 期刊）：{t[:24]}"
                (errors if plain else warns).append(msg)
            hit2 = [k for k in CREDIT_NOTE if k in t]
            if hit2:
                warns.append(f"{tag} 许可/图内口径说明应进备注，不放在页面上：{t[:24]}")
            if " et al" in t and not CREDIT_OK.search(t):
                warns.append(f"{tag} 引文格式不规范（要 作者 et al 年份, 期刊）：{t[:30]}")
            if plain:
                if PAGE_NO.match(t):
                    errors.append(f"{tag} 出现页码「{t.strip()}」（plain 档位不要页脚页码）")
                elif shp.top / EMU_IN > FOOTER_BAND_IN and "et al" not in t:
                    warns.append(f"{tag} 版心下方有脚注文字（plain 档位只留来源行）：{t[:20]}")
        # 7) 备注
        if not (slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()):
            warns.append(f"{tag} 没有讲稿备注")

    if skeleton:
        check_skeleton(prs, skeleton, errors, warns)

    print(f"\n=== deck_audit: {os.path.basename(path)}  {n} 页 {sw:.2f}×{sh:.2f} in")
    if errors:
        print(f"\n[ERROR] {len(errors)} 项（必修）")
        for e in errors:
            print("  ✗", e)
    if warns:
        print(f"\n[WARN] {len(warns)} 项（需人工确认）")
        for w in warns:
            print("  !", w)
    if not errors and not warns:
        print("\n✓ 全部通过")
    return 1 if errors else (2 if warns else 0)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--profile", default="meeting",
                    choices=["meeting", "defense", "group", "grant", "plain"])
    ap.add_argument("--expect", type=int, default=None)
    ap.add_argument("--skeleton", default=None, choices=["lit", "work"],
                    help="检查组会汇报的固定骨架：lit=文献汇报 6 节，work=工作汇报 5 节")
    a = ap.parse_args()
    sys.exit(audit(a.pptx, a.profile, a.expect, a.skeleton))

