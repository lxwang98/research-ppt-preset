# Stage 2: IMAGES — 提取论文配图

## 目标

从PDF中提取所有论文正式配图（Figure X），保存为高质量图片文件。

## 输入

- `workdir/content.md`（含图表位置索引）
- 原始PDF文件

## 输出

- `workdir/figures/` 目录下的图片文件
- `workdir/figures_manifest.json`

## 执行步骤

### 1. 识别所有 Figure 位置

从 `content.md` 的图表位置索引中读取每个 Figure 的页码和位置信息。

同时用以下方法补充定位：

```python
import fitz
doc = fitz.open(pdf_path)

for page_num in range(len(doc)):
    page = doc[page_num]
    # 方法1: 搜索 "Figure N." 文本定位
    text_instances = page.search_for("Figure ")
    # 方法2: 提取嵌入图片
    images = page.get_images(full=True)
    # 方法3: 获取所有文本块的y坐标，辅助裁剪定位
    blocks = page.get_text("dict")["blocks"]
```

### 2. 分类提取策略

对每个 Figure，判断其类型：

**A. 嵌入图片（JPEG/PNG 格式嵌入在PDF中）**

```python
# 直接提取嵌入图片
for img_index, img in enumerate(page.get_images(full=True)):
    xref = img[0]
    base_image = doc.extract_image(xref)
    image_bytes = base_image["image"]
    image_ext = base_image["ext"]
    # 保存为 fig{N}_embedded.{ext}
    with open(f"workdir/figures/fig{N}.{image_ext}", "wb") as f:
        f.write(image_bytes)
```

判断标准：嵌入图片的宽高通常 > 500px，且与 "Figure N." 文本在同一个页面上。

**B. 矢量渲染图（由PDF绘制指令生成的图）**

```python
# 以3x分辨率渲染整个页面
mat = fitz.Matrix(3, 3)  # 3倍缩放
pix = page.get_pixmap(matrix=mat)
pix.save(f"workdir/figures/page{page_num+1}_full.png")

# 然后精确裁剪：从"Figure N."文本上方开始，到下一个文本块或页面底部结束
from PIL import Image
img = Image.open(f"workdir/figures/page{page_num+1}_full.png")
# crop_box = (left, top, right, bottom)
cropped = img.crop(crop_box)
cropped.save(f"workdir/figures/fig{N}.png")
```

### 3. 裁剪坐标精确定位

对于矢量渲染图，需要精确确定裁剪区域：

1. 找到 "Figure N." 标题文本的 y 坐标 → 图片底部边界
2. 找到图片上方的第一个文本块 → 图片顶部边界
3. 排除页眉（通常在 y < 80px @ 3x scale）和页码
4. 左右边界取页面边距（通常 x=50 到 x=页面宽度-50）

```python
def find_figure_bounds(page, figure_num, scale=3):
    """精确定位 Figure N 的裁剪区域"""
    # 找标题
    title_instances = page.search_for(f"Figure {figure_num}.")
    if title_instances:
        title_y_bottom = title_instances[0].y1 * scale
    else:
        title_y_bottom = page.rect.height * scale - 50

    # 找上方内容
    blocks = page.get_text("dict")["blocks"]
    # ... 根据文本块位置确定上边界

    # 排除页眉（通常 y < 80px @ 3x）
    top_y = max(content_top_y, 80)

    return (left, top_y, right, title_y_bottom)
```

### 4. 质量验证

对每张提取的图片进行质量检查：

```python
from PIL import Image

img = Image.open(figure_path)
width, height = img.size

# 检查最小尺寸
assert width >= 500, f"图片太窄: {width}px"
assert height >= 300, f"图片太矮: {height}px"

# 检查不是纯色图片（可能是裁剪错误）
from collections import Counter
pixels = list(img.getdata())
if len(Counter(pixels).most_common(1)) / len(pixels) > 0.95:
    print(f"警告: {figure_path} 可能是纯色图片，裁剪区域可能有误")
```

### 5. 生成 manifest 文件

```json
{
  "figures": [
    {
      "figure_number": 1,
      "caption": "The structure of the proposed SSPS model",
      "file_path": "figures/fig1.png",
      "source_page": 10,
      "extraction_method": "render_crop",
      "dimensions": {"width": 1767, "height": 1380},
      "crop_coordinates": {"left": 50, "top": 90, "right": 1817, "bottom": 1470}
    },
    {
      "figure_number": 2,
      "caption": "Supplier negotiation result",
      "file_path": "figures/fig2.jpeg",
      "source_page": 17,
      "extraction_method": "embedded",
      "dimensions": {"width": 1910, "height": 1807}
    }
  ]
}
```

### 6. 备选：下载学校Logo

如果用户未提供 `--logo` 参数，尝试根据 `--uni` 参数下载学校官方logo：

```python
# 搜索 "{学校名} 官网 logo"
# 尝试常见路径：/assets/logo.png, /images/logo.png, /_upload/site/...
```

## 关键约束

1. **禁止使用页面截图**：不能把整页PDF渲染作为配图（会包含页眉页脚页码）
2. **裁剪精度**：矢量图的裁剪必须精确排除页眉（顶部80px@3x）和页脚
3. **嵌入图优先**：如果PDF中存在高分辨率嵌入图片，优先直接提取，不需要渲染裁剪
4. **质量门槛**：所有输出图片宽高均须 ≥ 500px

## 写入文件

- 图片文件 → `workdir/figures/`
- 元数据 → `workdir/figures_manifest.json`
