# Stage 3: STRUCTURE — 规划PPT结构

## 目标

根据论文内容和可用图片，规划完整的PPT结构（章节、页数、每页内容分配）。

## 输入

- `workdir/content.md`（结构化论文内容）
- `workdir/figures_manifest.json`（可用图片）

## 输出

- `workdir/outline.json`（PPT结构规划）

## 标准PPT结构模板

学术论文汇报PPT的标准结构如下（25-30页）：

```
1.  封面 Cover
2.  汇报提纲 Outline
3.  章节分隔页：研究背景
4.  研究背景 - 核心挑战
5.  研究背景 - 研究空白与创新贡献
6.  章节分隔页：文献综述
7.  文献综述 - 领域研究现状（表格）
8.  文献综述 - 关键概念/分类/风险因素
9.  章节分隔页：模型与方法
10. 方法 - 模型框架图（Figure 1）+ 解读
11. 方法 - 符号定义/参数说明
12. 方法 - 目标函数/核心公式
13. 方法 - 约束条件
14. 方法 - 求解算法
15. 方法 - 其他机制（如谈判/两阶段）
16. 章节分隔页：案例/实验
17. 案例 - 数据概览（表格）
18. 案例 - 主要实验结果（表格+数据）
19. 案例 - 敏感性分析/消融实验
20. 案例 - 关键结果图（Figure 2）+ 解读
21. 章节分隔页：讨论
22. 讨论 - 方法对比（表格）
23. 讨论 - 对比可视化图（Figure 3）+ 解读
24. 讨论 - 趋势/变化图（Figure 4）+ 解读
25. 章节分隔页：结论
26. 结论 - 主要发现
27. 结论 - 管理启示与未来方向
28. 感谢页 Thank You
```

## 执行步骤

### 1. 分析论文章节结构

从 `content.md` 中提取论文章节层次：
- 一级标题：Introduction, Literature Review, Methodology, Case Study, Discussion, Conclusion
- 二级标题：各子节
- 确定每个章节的重要程度（按页数分配权重）

### 2. 分配页数

根据目标页数（`--slides` 参数）和章节重要性分配：

| 章节 | 典型页数 | 说明 |
|------|----------|------|
| 封面+提纲 | 2页 | 固定 |
| 研究背景 | 2-3页 | 含1个章节分隔页 |
| 文献综述 | 2-3页 | 含1个章节分隔页 |
| 方法 | 4-6页 | 含1个章节分隔页，核心内容 |
| 案例/实验 | 4-5页 | 含1个章节分隔页，展示数据 |
| 讨论 | 2-4页 | 含1个章节分隔页，每个Figure1页 |
| 结论 | 2-3页 | 含1个章节分隔页 |
| 感谢 | 1页 | 固定 |

### 3. 规划每页内容

对每一页确定：

```json
{
  "page_number": 10,
  "slide_type": "content_with_figure",
  "section": "方法论",
  "title": "研究方法 — SSPS两阶段模型框架",
  "subtitle": "The Structure of the Proposed SSPS Model (Figure 1)",
  "layout": "left_image_right_text",
  "content": {
    "figure": {
      "figure_number": 1,
      "image_path": "figures/fig1.png",
      "max_height_inches": 5.4
    },
    "text_blocks": [
      {"type": "heading", "text": "Figure 1 解读"},
      {"type": "body", "text": "阶段一：数据驱动采购优化..."}
    ]
  }
}
```

### 4. 确定页面布局类型

每种布局类型的参数：

| 布局类型 | 说明 | 参数 |
|----------|------|------|
| `cover` | 封面页，左色块+右内容 | uni_name, logo_path, title, authors |
| `outline` | 提纲页，3x2网格卡片 | sections列表 |
| `section_divider` | 章节分隔页，深色背景 | section_number, title_cn, title_en |
| `content_text` | 纯文字内容页 | 标题+列表/段落 |
| `content_table` | 表格数据页 | 表头+行数据 |
| `content_with_figure` | 图文并排页 | figure+解读文字 |
| `content_two_column` | 双栏文字页 | 左右两组列表 |
| `thank_you` | 感谢页 | uni_name, logo_path |

### 5. 确保所有图表都有页

遍历 `figures_manifest.json`，确保每个 Figure 都至少有一页使用它。
遍历 `content.md` 中的表格，确保所有重要表格都有页展示。

### 6. 输出 outline.json

```json
{
  "paper_info": {
    "title_cn": "...",
    "title_en": "...",
    "authors": "...",
    "journal": "...",
    "doi": "..."
  },
  "theme": {
    "name": "blue",
    "colors": { ... }
  },
  "branding": {
    "uni_name": "上海海事大学",
    "uni_name_en": "Shanghai Maritime University",
    "logo_path": "figures/logo.png"
  },
  "total_pages": 28,
  "slides": [
    { "page_number": 1, "slide_type": "cover", ... },
    { "page_number": 2, "slide_type": "outline", ... },
    ...
  ]
}
```

## 关键约束

1. **每个Figure必须有独立页**：不能把图片塞在文字密集的页面里
2. **图文并排时解读文字在右侧**：图片占左半部分（约7英寸宽），解读占右半部分（约5英寸宽）
3. **表格页不加图片**：避免信息过载
4. **章节分隔页保持简洁**：只有章节号+标题，不要放其他内容
5. **页数控制**：在目标范围内（默认25页），不超过30页

## 写入文件

将完整的PPT结构规划写入 `workdir/outline.json`。
