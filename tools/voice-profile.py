"""综述语体测量：把作者本人的综述语料量化成可写进文档的画像。

只读 docx 文本，不做任何写回，不上传语料。

    python tools/voice-profile.py --corpus "D:\\...\\桌面\\p"
    python tools/voice-profile.py --corpus "..." --glob "*综述（期刊版）.docx" --json > profile.json

统计项（对应 references/author-voice.md 的表格）：
  句长分位、标点密度、数字句占比、引用形态、段落长度、人称与连接词频、
  高频句式（这一X / 并非…而是 / 把X写成 / 问题在于 / 提示表明）、
  负向词频（赋能 / 打造 / 综上所述 / 感叹号 / 首先其次最后）。
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import re
import statistics
import sys
from collections import Counter

CJK = re.compile(r"[\u4e00-\u9fff]")
SENT_SPLIT = re.compile(r"(?<=[。！？；])")
PATTERNS = {
    "这一X（承接推进）": r"这一[^，。]{1,6}",
    "并非/而非/不是…而是（对比否定）": r"(?:并非|而非|而不是|不是[^，。]{0,20}而是)",
    "把X写成/变成（操作化）": r"把[^，。]{1,16}(?:变成|写成|还原为|拆成|压缩为|提升为)",
    "问题在于/难点在于（问题前置）": r"(?:问题|困难|难点|风险|代价)(?:在于|是)",
    "提示/表明/说明（推断强度）": r"(?:提示|暗示|表明|说明)",
    "由此可见（承接总结）": r"(?:因此|由此|所以|换言之|也就是说|这意味着)",
    "首次/第一次": r"(?:首次|第一次)",
    "未必/尚不清楚（限定）": r"(?:未必|不一定|仍不清楚|尚不清楚|尚不明确|有待)",
}
NEGATIVE = {
    "赋能": "赋能", "助力": "助力", "打造": "打造", "颠覆": "颠覆",
    "综上所述": "综上所述", "理论意义": "理论意义", "奠定基础": "奠定基础",
    "首先": "首先", "其次": "其次", "最后": "最后",
    "我们": "我们", "本文": "本文",
}


def cjk_len(s: str) -> int:
    return len(CJK.findall(s))


def doc_body(txt: str, min_para: int = 60) -> str:
    """丢掉标题、关键词、表格前的短行，只留正文段落。"""
    return "\n".join(ln.strip() for ln in txt.splitlines() if len(ln.strip()) >= min_para)


def profile(paths: list[str]) -> dict:
    try:
        import docx
    except ImportError:  # pragma: no cover
        raise SystemExit("需要 python-docx：pip install python-docx")

    chunks = []
    for p in paths:
        d = docx.Document(p)
        chunks.append("\n".join(x.text.strip() for x in d.paragraphs if x.text.strip()))
    text = "\n".join(doc_body(c) for c in chunks)
    total = len(text) or 1

    paras = [p for p in text.splitlines() if p.strip()]
    plen = [cjk_len(p) for p in paras]
    sents = [s.strip() for s in SENT_SPLIT.split(text) if cjk_len(s) >= 5]
    slen = sorted(cjk_len(s) for s in sents)

    def per_1000(ch: str) -> float:
        return round(text.count(ch) / total * 1000, 2)

    def q(pct: int) -> int:
        return slen[min(len(slen) - 1, len(slen) * pct // 100)]

    cites_full = len(re.findall(r"（[A-Z][A-Za-z\-\s.]+(?:\s+et\s+al)?[,，]?\s*\d{4}[a-z]?）", text))
    cites_half = len(re.findall(r"\([A-Z][A-Za-z\-\s.]+(?:\s+et\s+al)?[,，]?\s*\d{4}[a-z]?\)", text))
    heads = [ln for ln in "\n".join(chunks).splitlines()
             if re.match(r"^\d+(\.\d+)*\s", ln.strip()) and len(ln.strip()) <= 40]

    return {
        "documents": len(paths),
        "chars": total,
        "paragraphs": len(paras),
        "paragraph_cjk_median": statistics.median(plen) if plen else 0,
        "sentence_count": len(sents),
        "sentence_cjk": {"p25": q(25), "p50": q(50), "p75": q(75), "p95": q(95)},
        "punctuation_per_1000": {
            ch: per_1000(ch) for ch in ["，", "。", "；", "：", "——", "（", "？", "！"]
        },
        "digits_sentence_ratio": round(sum(1 for s in sents if re.search(r"\d", s)) / max(len(sents), 1), 3),
        "citations": {"full_width": cites_full, "half_width": cites_half,
                      "per_10k": round((cites_full + cites_half) / total * 10000, 1)},
        "headings": {"count": len(heads),
                     "colon_ratio": round(sum(1 for h in heads if "：" in h) / max(len(heads), 1), 2)},
        "markers_per_10k": {k: round(len(re.findall(v, text)) / total * 10000, 1)
                            for k, v in PATTERNS.items()},
        "negative_counts": {k: text.count(v) for k, v in NEGATIVE.items()},
        "exclamation": text.count("！") + text.count("!"),
    }


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="综述语体测量（只读）")
    ap.add_argument("--corpus", required=True, help="综述所在目录（递归）")
    ap.add_argument("--glob", default="*综述（期刊版）.docx")
    ap.add_argument("--limit", type=int, default=0, help="只取前 N 个文件（0 = 全部）")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)

    paths = sorted(glob.glob(os.path.join(a.corpus, "**", a.glob), recursive=True))
    paths = [p for p in paths if not os.path.basename(p).startswith("~$")]
    if a.limit:
        paths = paths[: a.limit]
    if not paths:
        raise SystemExit(f"没有匹配到文件：{a.corpus}\\**\\{a.glob}")

    out = profile(paths)
    if a.json:
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return 0

    print(f"文档 {out['documents']} 篇 / {out['chars']:,} 字 / {out['paragraphs']} 段")
    print(f"句长（中文字数）: P25 {out['sentence_cjk']['p25']} · P50 {out['sentence_cjk']['p50']} · "
          f"P75 {out['sentence_cjk']['p75']} · P95 {out['sentence_cjk']['p95']}")
    print("标点 / 千字: " + " · ".join(f"{k}{v}" for k, v in out["punctuation_per_1000"].items()))
    print(f"数字句占比 {out['digits_sentence_ratio']:.0%} · 引注 {out['citations']['full_width']} 全角 / "
          f"{out['citations']['half_width']} 半角 · 标题 {out['headings']['count']} 条"
          f"（{out['headings']['colon_ratio']:.0%} 带冒号）")
    print("句式 / 万字: " + " · ".join(f"{k} {v}" for k, v in out["markers_per_10k"].items()))
    print("负向词计数: " + " · ".join(f"{k} {v}" for k, v in out["negative_counts"].items())
          + f" · 感叹号 {out['exclamation']}")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
