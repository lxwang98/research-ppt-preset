# Stage 4: GENERATE — 生成PPT

## 目标

基于 `outline.json` 和图片资源，生成完整的 python-pptx 脚本并执行，输出最终的 `.pptx` 文件。

## 输入

- `workdir/outline.json`
- `workdir/figures/` 目录
- `templates/base_template.py`（helper 函数库）

## 输出

- `workdir/generate_ppt.py`（生成的脚本）
- `输出目录/论文汇报.pptx`（最终PPT文件）

## 执行步骤

### 1. 读取模板函数

读取 `templates/base_template.py`，将其内容作为脚本头部引入。这个模板提供了所有通用的 helper 函数：
- `bg()` — 设置背景色
- `rect()` / `rrect()` — 绘制矩形/圆角矩形
- `txt()` / `mtxt()` — 添加文字/多行文字
- `pic()` — 添加图片（自动检查文件存在）
- `header()` — 绘制标准页头
- `section_divider()` — 绘制章节分隔页
- `make_table()` — 绘制表格
- `topbar()` / `botbar()` / `snum()` — 导航元素

### 2. 读取 outline.json

解析结构规划，按 slide_type 分发到对应的生成逻辑。

### 3. 生成脚本

根据 outline.json 中的每一页，生成对应的 python-pptx 代码。

#### 封面页 (`cover`)

```python
s = prs.slides.add_slide(prs.slide_layouts[6])
bg(s, W)
# 左侧色块
rect(s, Inches(0), Inches(0), Inches(5.0), SH, NAVY)
# Logo
pic(s, logo_path, Inches(1.1), Inches(0.6), w=Inches(2.8))
# 分隔线 + 文献汇报标签
# 右侧：期刊信息 + 标题 + 作者 + 单位
```

#### 提纲页 (`outline`)

```python
# 3x2 网格卡片布局
for i, section in enumerate(sections):
    col, row = i % 3, i // 3
    x = Inches(0.6) + col * Inches(4.2)
    y = Inches(1.5) + row * Inches(2.8)
    rrect(s, x, y, Inches(3.9), Inches(2.5), VL)
    # 卡片头部 + 内容
```

#### 章节分隔页 (`section_divider`)

```python
bg(s, NAVY)
# 大号数字（Georgia字体）
# 金色分隔线
# 中文标题 + 英文标题
```

#### 图文并排页 (`content_with_figure`)

```python
header(s, title, subtitle)
# 左侧：图片（控制最大高度 h=Inches(5.2)）
pic(s, figure_path, Inches(0.5), Inches(1.45), h=Inches(5.2))
# 右侧：解读文字（从 x=Inches(7.5) 开始）
# 标题 + 金线分隔 + 正文段落
```

#### 表格页 (`content_table`)

```python
header(s, title, subtitle)
make_table(s, left, top, col_widths, headers, rows)
# 底部可能加高亮总结框
```

#### 感谢页 (`thank_you`)

```python
bg(s, NAVY)
# 金色顶底装饰线
# Logo
# "感谢聆听" 大标题
# 论文引用信息
```

### 4. 图片尺寸控制

关键：图片不能溢出幻灯片边界。

```python
# 幻灯片尺寸：13.333" x 7.5"
# 图文页图片最大尺寸：
#   高度 ≤ 5.4 英寸（留出header 1.3" + bottom 0.8"）
#   宽度 ≤ 7.0 英寸（留给右侧解读文字 5.5 英寸）
# 如果图片原始宽高比超出限制，等比缩放
```

### 5. 文字内容控制

```python
# 标题区：header 占 top 0-1.3 英寸
# 内容区：1.3 - 6.8 英寸（可用高度 5.5 英寸）
# 底部导航：6.8 - 7.5 英寸
# 所有文字框高度不超过可用区域
```

### 6. 执行脚本

```bash
cd workdir && python3 generate_ppt.py
```

检查输出：
- PPT文件存在
- 页数与 outline.json 一致
- 文件大小 > 100KB（确保有图片）

## 关键约束

1. **图片不超出边界**：所有 `add_picture` 调用的 left+width ≤ 13.333, top+height ≤ 7.5
2. **文字不被覆盖**：图片和文字的矩形区域不能重叠
3. **颜色一致性**：所有颜色值从 theme 对象读取，不硬编码
4. **字体统一**：中文用"微软雅黑"，英文/数字用默认或"Georgia"
5. **页码准确**：每页右下角的页码与实际页数一致

## 写入文件

- 生成脚本 → `workdir/generate_ppt.py`
- PPT文件 → 用户指定的输出路径（或与PDF同目录）
