# -*- coding: utf-8 -*-
"""mpl_academic — 科研汇报图表的 matplotlib 规范层。

解决四件在 PPT 里最容易翻车的事：
1. 图上字号被缩放：按"最终投放尺寸"建画布（figsize = PPT 上的英寸数），字号即所见。
2. 中文字体与负号：统一字体栈，去掉方框。
3. 学术外观：三线式坐标轴、无上/右边框、仅水平网格、色盲友好配色。
4. 交付格式：同时出 PDF（矢量，投稿）与 PNG@300（PPT 安全）。

    import mpl_academic as mx
    mx.setup(palette="navy", lang="zh")
    fig, ax = mx.figure(6.9, 4.2)          # 与 PPT 上占位同宽
    mx.style_axes(ax)
    mx.bar_compare(ax, ["A", "B", "C"], {"基线": [.72, .68, .75], "本文": [.86, .81, .88]})
    mx.save(fig, "figs/fig3_method")
"""
from __future__ import annotations

import os
from typing import Sequence

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator

INK = "#16202B"
INK2 = "#33404D"
MUTED = "#6B7785"
RULE = "#D8DEE6"

SERIES = {
    "navy":     ["#1F4E79", "#2E75B6", "#7FA6C9", "#C55A11", "#E8B04B"],
    "graphite": ["#24303A", "#4E6E8E", "#A9B7C6", "#B5651D", "#D9A05B"],
    "green":    ["#1E4A3B", "#2E7D5B", "#8DBFA6", "#C9A227", "#E4C978"],
    "ochre":    ["#4A3728", "#8C5A2B", "#C49A6C", "#4C7A62", "#9BBF9F"],
    "indigo":   ["#14213D", "#3D5A80", "#8AA3C0", "#A23B72", "#D98BAF"],
    "gray":     ["#1A1A1A", "#6E6E6E", "#A6A6A6", "#D0D0D0", "#B3261E"],
}

# 强调色（"本文方法"专用）与基线灰：基线永远退到灰，读者一眼看到贡献。
EMPHASIS = {"navy": "#C55A11", "graphite": "#B5651D", "green": "#C9A227",
            "ochre": "#4C7A62", "indigo": "#A23B72", "gray": "#B3261E"}
NEUTRAL = ["#A6ADB5", "#C8CFD6", "#7C8794"]
_emphasis = EMPHASIS["navy"]

ZH_FONTS = ["Microsoft YaHei", "Source Han Sans CN", "Noto Sans CJK SC", "SimHei", "PingFang SC"]
EN_FONTS = ["Arial", "Helvetica", "Inter", "DejaVu Sans"]

BASE_PT = 10.5          # 轴标签/刻度；对应 PPT 里 10.5–12 pt
DPI = 300


def setup(palette: str = "navy", lang: str = "zh", base_pt: float = BASE_PT,
          transparent: bool = False):
    """一次性设定 rcParams。整个会话调用一次即可。"""
    global _emphasis
    _emphasis = EMPHASIS.get(palette, EMPHASIS["navy"])
    fonts = ZH_FONTS if lang == "zh" else EN_FONTS
    plt.rcParams.update({
        "font.family": "sans-serif",
        "font.sans-serif": fonts + EN_FONTS,
        "axes.unicode_minus": False,          # 中文字体没有 U+2212 时避免方框
        "font.size": base_pt,
        "axes.titlesize": base_pt + 2,
        "axes.labelsize": base_pt,
        "xtick.labelsize": base_pt - 0.5,
        "ytick.labelsize": base_pt - 0.5,
        "legend.fontsize": base_pt - 1,
        "figure.dpi": 120,
        "savefig.dpi": DPI,
        # bbox 必须为 standard：tight 会让导出图比 figsize 更大（或更小），
        # 于是 PPT 里按宽定高时占位失真、图注位置全错。用 tight_layout 控制留白。
        "savefig.bbox": "standard",
        "savefig.pad_inches": 0.0,
        "savefig.transparent": transparent,
        "axes.linewidth": 0.8,
        "axes.prop_cycle": matplotlib.cycler(color=SERIES.get(palette, SERIES["navy"])),
        "lines.linewidth": 1.6,
        "lines.markersize": 4.5,
        "patch.linewidth": 0.6,
        "xtick.direction": "out",
        "ytick.direction": "out",
        "xtick.major.width": 0.8,
        "ytick.major.width": 0.8,
        "xtick.major.size": 3,
        "ytick.major.size": 3,
        "legend.frameon": False,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
    })


def figure(width_in: float = 6.9, height_in: float = 4.2):
    """按 PPT 上的实际占位尺寸建画布（英寸）。字号即最终字号，不再缩放。"""
    return plt.subplots(figsize=(width_in, height_in))


def style_axes(ax, *, grid: str = "y", spines: Sequence[str] = ("left", "bottom")):
    for side in ("top", "right", "left", "bottom"):
        ax.spines[side].set_visible(side in spines)
        if side in spines:
            ax.spines[side].set_color(MUTED)
            ax.spines[side].set_linewidth(0.8)
    if grid in ("y", "both"):
        ax.yaxis.grid(True, color=RULE, linewidth=0.5, linestyle=(0, (4, 3)))
        ax.set_axisbelow(True)
    if grid in ("x", "both"):
        ax.xaxis.grid(True, color=RULE, linewidth=0.5, linestyle=(0, (4, 3)))
        ax.set_axisbelow(True)
    ax.tick_params(colors=INK2, labelcolor=INK2)
    for lbl in ax.get_xticklabels() + ax.get_yticklabels():
        lbl.set_color(INK2)
    if grid == "y":
        ax.yaxis.set_major_locator(MaxNLocator(nbins=5))
    return ax


def bar_compare(ax, categories: Sequence[str], series: dict, *, width: float = 0.34,
                yerr: dict | None = None, emphasize: str | None = None,
                value_labels: bool = True, fmt: str = "{:.3f}",
                ylabel: str = "", xlabel: str = "", headroom: float = 0.10):
    """分组柱状对比。emphasize 指定的系列用强调色，其余退到灰（学术汇报惯例）。"""
    import numpy as np
    n = len(categories)
    x = np.arange(n)
    names = list(series)
    offsets = (np.arange(len(names)) - (len(names) - 1) / 2) * width
    base_cols = plt.rcParams["axes.prop_cycle"].by_key()["color"]
    bars = []
    for i, name in enumerate(names):
        own = name == emphasize
        col = _emphasis if own else (NEUTRAL[i % len(NEUTRAL)] if emphasize else base_cols[i])
        kw = dict(width=width, color=col, label=name, zorder=3)
        if yerr and name in yerr:
            kw.update(yerr=yerr[name], error_kw=dict(ecolor=INK2, lw=0.9, capsize=3,
                                                     capthick=0.9, zorder=4))
        b = ax.bar(x + offsets[i], series[name], **kw)
        bars.append(b)
        if value_labels:
            errs = (yerr or {}).get(name) or [0] * len(series[name])
            for rect, v, e in zip(b, series[name], errs):
                ax.annotate(fmt.format(v),
                            (rect.get_x() + rect.get_width() / 2, v + e),
                            xytext=(0, 3), textcoords="offset points",
                            ha="center", va="bottom", fontsize=BASE_PT - 1.5,
                            color=INK2, zorder=5)
    ax.set_xticks(x)
    ax.set_xticklabels(categories)
    if ylabel:
        ax.set_ylabel(ylabel, color=INK2, labelpad=6)
    if xlabel:
        ax.set_xlabel(xlabel, color=INK2, labelpad=6)
    # 图例放坐标区上方（不侵占数据区，也不会压到显著性括号）
    ax.legend(loc="lower left", bbox_to_anchor=(0, 1.02), ncol=min(len(names), 4),
              handlelength=1.1, columnspacing=1.4, frameon=False)
    top = 0.0
    for k, v in series.items():
        errs = (yerr or {}).get(k) or [0] * len(v)
        top = max(top, max(vv + ee for vv, ee in zip(v, errs)))
    ax.set_ylim(0, top * (1 + headroom) if top > 0 else 1.0)
    return ax


def line_with_ci(ax, x, y, lo=None, hi=None, *, label: str = "", color: str = None,
                 marker: str = "o"):
    color = color or plt.rcParams["axes.prop_cycle"].by_key()["color"][0]
    ax.plot(x, y, marker=marker, color=color, label=label,
            markeredgecolor="white", markeredgewidth=0.8, zorder=4)
    if lo is not None and hi is not None:
        ax.fill_between(x, lo, hi, color=color, alpha=0.16, linewidth=0, zorder=2)
    return ax


def significance(ax, x1, x2, y, text: str = "", *, drop: float = 0.02, color: str = INK2):
    """显著性括号（跨组比较）。y 为括号顶端所在数据坐标。"""
    ax.plot([x1, x1, x2, x2], [y - drop, y, y, y - drop], lw=0.9, color=color, clip_on=False)
    if text:
        ax.annotate(text, ((x1 + x2) / 2, y), xytext=(0, 2), textcoords="offset points",
                    ha="center", va="bottom", fontsize=BASE_PT - 1, color=color)


def annotate_peak(ax, x, y, text: str, *, color: str = "#C55A11", dx: float = 0.0, dy: float = 10.0):
    """在图上直接标出"要看这里"——学术汇报里最有效的一笔。"""
    ax.annotate(text, (x, y), xytext=(dx, dy), textcoords="offset points",
                ha="center", fontsize=BASE_PT - 0.5, color=color, fontweight="bold",
                arrowprops=dict(arrowstyle="-|>", color=color, lw=0.9,
                                shrinkA=2, shrinkB=3))


def save(fig, path_no_ext: str, *, also_pdf: bool = True, dpi: int = DPI, pad: float = 0.45):
    """输出 PNG（PPT 用）+ PDF（矢量存档），**尺寸严格等于 figure() 给的英寸数**。

    pad 是 tight_layout 的留白（英寸）。这样图在 PPT 里按宽度定高时占位可预测，
    图注/来源/结论条的位置才不会算错。
    """
    base, _ = os.path.splitext(path_no_ext)
    os.makedirs(os.path.dirname(os.path.abspath(base)) or ".", exist_ok=True)
    if pad is not None:
        fig.tight_layout(pad=pad)
    out = []
    fig.savefig(base + ".png", dpi=dpi, facecolor="white")
    out.append(base + ".png")
    if also_pdf:
        fig.savefig(base + ".pdf", facecolor="white")
        out.append(base + ".pdf")
    plt.close(fig)
    return out


__all__ = ["setup", "figure", "style_axes", "bar_compare", "line_with_ci",
           "significance", "annotate_peak", "save", "SERIES", "BASE_PT"]
