# -*- coding: utf-8 -*-
"""示例：用 deckkit + mpl_academic 生成一份合规的科研汇报 deck（6 页）。

    python build_demo.py            # 生成 out/demo.pptx 与 figs/*.png

在 D:\\dsh-bundles\\research-ppt-preset\\presets\\research-ppt\\assets\\demo 下运行。
内容为**合成数据**，仅用于展示版式与图表规范，不代表任何真实研究结论。
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SK = os.path.join(HERE, "..", "..", "skills")
sys.path.insert(0, os.path.join(SK, "ppt-design-system", "scripts"))
sys.path.insert(0, os.path.join(SK, "research-figure-spec", "scripts"))

import mpl_academic as mx                                        # noqa: E402
from deckkit import BODY_T, FIG_W, GUTTER, MARGIN_L, TXT_W, Deck  # noqa: E402

FIGDIR = os.path.join(HERE, "figs")
OUT = os.path.join(HERE, "out")

mx.setup(palette="navy", lang="zh")

# ---------------------------------------------------------------- 图 1：对比
fig, ax = mx.figure(6.9, 4.3)
mx.style_axes(ax)
mx.bar_compare(ax, ["数据集 A", "数据集 B", "数据集 C"],
               {"基线（GAT）": [0.72, 0.68, 0.75], "本文（双通道）": [0.86, 0.81, 0.88]},
               yerr={"本文（双通道）": [0.02, 0.03, 0.02]},
               emphasize="本文（双通道）", ylabel="F1 分数", headroom=0.16)
mx.significance(ax, 0.83, 1.17, 0.945, "p < 0.01 vs 基线")
fig1 = mx.save(fig, os.path.join(FIGDIR, "fig1_compare"))[0]

# ---------------------------------------------------------------- 图 2：稳健性
fig, ax = mx.figure(6.9, 3.50)
mx.style_axes(ax)
xs = [0, 10, 20, 30, 40]
mx.line_with_ci(ax, xs, [0.88, 0.87, 0.86, 0.84, 0.78],
                [0.86, 0.85, 0.84, 0.81, 0.73], [0.90, 0.89, 0.88, 0.87, 0.83],
                label="本文（双通道）")
mx.line_with_ci(ax, xs, [0.79, 0.74, 0.68, 0.61, 0.52],
                [0.77, 0.71, 0.65, 0.58, 0.48], [0.81, 0.77, 0.71, 0.64, 0.56],
                label="基线（GAT）", color="#A6ADB5")
mx.annotate_peak(ax, 30, 0.84, "缺失 30% 时仍达 0.84", dy=14)
ax.set_xlabel("数据缺失率（%）")
ax.set_ylabel("F1 分数")
ax.set_ylim(0.4, 1.0)
ax.set_yticks([0.4, 0.5, 0.6, 0.7, 0.8, 0.9])
ax.legend(loc="lower left")
fig2 = mx.save(fig, os.path.join(FIGDIR, "fig2_robust"))[0]

# ---------------------------------------------------------------- deck
d = Deck(palette="navy", lang="zh", footer="示例作者 ｜ 示例单位 · 2026")

d.cover(eyebrow="示例 · 学术会议报告",
        title="双通道注意力提升高维稀疏生物数据\n的预测稳健性",
        subtitle="缺失率 30% 时 F1 仍为 0.84，基线降至 0.61",
        meta="示例作者 · 示例单位 · 2026 年 11 月　（示例数据，非真实结论）")
d.notes("开场 20 秒：一句话给结论（F1 0.84 vs 0.61），一句话给代价（参数量 +27%），"
        "然后说'下面用三页证据支撑这一句'。不要念标题。")

d.section("01", "结果与证据", "三条证据链：精度、稳健性、机制归因")
d.notes("章节页只停 5 秒，说出三条证据的次序，让听众知道后面有几页。")

d.content("三个数据集上的 F1 一致高于基线")
d.figure(fig1, caption="图 1 ｜ 三个数据集上的 F1 对比（误差线为 5 折标准差）",
         source="数据来源：示例合成实验（n = 5）", top=BODY_T, width=FIG_W)
d.bullets(["平均提高 0.11（0.72→0.86）", "提升方向在三个数据集上一致",
           "折间标准差 0.02–0.03，小于组间差"],
          left=MARGIN_L + FIG_W + GUTTER, width=TXT_W)
d.notes("先说平均 +0.11，再点出三组方向一致；如果被问'提升是否只是折间波动'，"
        "指向误差线：5 折标准差 0.02–0.03，小于 0.11。过渡句'那么缺失率上来以后呢？'")

d.content("缺失率升高时，差距扩大而非收缩")
d.figure(fig2, caption="图 2 ｜ F1 随数据缺失率的变化（阴影为 95% 置信区间）",
         source="数据来源：示例合成实验", top=BODY_T, width=FIG_W)
d.bullets(["缺失 30% 时领先 0.23", "缺失 40% 时两条曲线仍未相交", "95% 置信区间不重叠"],
          left=MARGIN_L + FIG_W + GUTTER, width=TXT_W)
d.callout("这一差异表明，增益来自缺失补偿，而非参数量增加", top=5.95, width=FIG_W)
d.notes("这页是防守核心：38/40 处交叉阴影，说明不是偶然领先。"
        "被追问'是不是参数量多所以强'时，翻到下一页消融。")

d.content("消融实验：增益集中在缺失感知通道")
d.three_line_table(
    header=["模型变体", "参数量（M）", "F1", "相对基线"],
    rows=[["基线（GAT）", "1.24", "0.72", "—"],
          ["＋对齐通道", "1.51", "0.78", "+0.06"],
          ["＋缺失感知通道", "1.58", "0.86", "+0.14"],
          ["全部（本文）", "1.58", "0.86", "+0.14"]],
    width=6.7, col_widths=[2.15, 1.25, 0.95, 1.0], row_h=0.48, size=14,
    highlight_col=2, caption="表 1 ｜ 逐项消融（5 折均值）",
    source="数据来源：示例合成实验")
d.callout("这一对照表明：+0.14 全部来自缺失感知通道", top=4.80, width=6.7)
d.bullets(["增量集中在缺失感知通道", "参数量只增 27%", "两通道叠加无额外收益"],
          left=MARGIN_L + 6.7 + GUTTER, width=TXT_W - 0.1, top=BODY_T + 0.12)
d.notes("读法：先指行（基线 → +对齐 → +缺失感知），再指 F1 列的高亮。"
        "关键一句'多加一个通道并没有额外收益'，说明两个通道不是简单堆叠。过渡句'所以代价是什么？'")

d.content("结论：增益可归因，代价可计量")
d.bullets(["F1 提高 0.11–0.14，三个数据集方向一致",
           "缺失率 30% 以内保持稳健，超过 40% 需引入插补",
           "迁移性有待在真实队列上验证"], numbered=True, width=9.6, size=20)
d.callout("边界：仅在三个合成数据集上验证，外部效度尚不清楚", top=4.35)
d.notes("三条结论各 8 秒；最后停在局限条上，主动交代边界——这一句通常能挡掉一半追问。"
        "留 5 秒静默再进入提问。")

d.save(os.path.join(OUT, "demo.pptx"))
print("figs:", fig1, fig2)
