# Stage 5: REFINE — 验证微调

## 目标

验证生成的PPT质量，检查常见问题并自动修复。

## 输入

- 生成的 `.pptx` 文件

## 输出

- 验证报告 `workdir/validation_report.md`
- 修正后的 PPT（如需要）

## 执行步骤

### 1. 结构验证

```python
from pptx import Presentation
from pptx.util import Inches, Emu

prs = Presentation(pptx_path)
SW = prs.slide_width   # 幻灯片宽度
SH = prs.slide_height  # 幻灯片高度

issues = []

for i, slide in enumerate(prs.slides, 1):
    for shape in slide.shapes:
        # 检查形状是否超出边界
        right = shape.left + shape.width
        bottom = shape.top + shape.height

        if right > SW + Inches(0.1):
            issues.append(f"Page {i}: shape '{shape.name}' exceeds right boundary by {right - SW}")
        if bottom > SH + Inches(0.1):
            issues.append(f"Page {i}: shape '{shape.name}' exceeds bottom boundary by {bottom - SH}")
```

### 2. 图片质量检查

```python
    # 检查图片页
    images = [s for s in slide.shapes if s.shape_type == 13]
    textboxes = [s for s in slide.shapes if s.has_text_frame]

    for img in images:
        # 图片不能太小
        if img.width < Inches(2) and img.height < Inches(2):
            issues.append(f"Page {i}: image too small ({img.width}, {img.height})")
```

### 3. 重叠检查

```python
    # 检查图片和文字框是否重叠
    for img in images:
        img_rect = (img.left, img.top, img.left + img.width, img.top + img.height)
        for tb in textboxes:
            tb_rect = (tb.left, tb.top, tb.left + tb.width, tb.top + tb.height)
            # 检查矩形重叠
            if (img_rect[0] < tb_rect[2] and img_rect[2] > tb_rect[0] and
                img_rect[1] < tb_rect[3] and img_rect[3] > tb_rect[1]):
                issues.append(f"Page {i}: image overlaps with textbox")
```

### 4. 内容完整性检查

```python
# 检查是否有空白页（无文字无图片的页面）
for i, slide in enumerate(prs.slides, 1):
    if len(list(slide.shapes)) == 0:
        issues.append(f"Page {i}: empty slide")

# 检查图片文件是否存在
for i, slide in enumerate(prs.slides, 1):
    for shape in slide.shapes:
        if shape.shape_type == 13:  # Picture
            try:
                blob = shape.image.blob
                if len(blob) < 1000:
                    issues.append(f"Page {i}: image is too small ({len(blob)} bytes)")
            except:
                pass
```

### 5. 生成验证报告

```markdown
# PPT 验证报告

## 基本信息
- 文件: xxx.pptx
- 总页数: 28
- 图片数量: 4
- 问题数量: 0

## 检查结果
- [x] 边界检查：所有元素在幻灯片范围内
- [x] 重叠检查：无图片覆盖文字
- [x] 图片质量：所有图片 ≥ 500px
- [x] 内容完整性：无空白页
- [x] 页数正确：28/28 页

## 问题列表
（如有问题，列出详情和建议修复方案）
```

### 6. 自动修复

如果发现可自动修复的问题（如图片超出边界），修改 `generate_ppt.py` 中的坐标参数并重新生成：

```python
# 常见修复：
# 1. 图片超出底部 → 减小 h 参数
# 2. 图片超出右侧 → 减小 w 参数或调整 left 位置
# 3. 文字框与图片重叠 → 调整文字框的 left 坐标到图片右侧
```

修复后重新执行 `python3 generate_ppt.py`，再次验证。

### 7. 最终输出

向用户报告：
1. PPT 文件路径
2. 总页数
3. 包含的图片数量
4. 是否有问题被修复
5. 每页的简要内容概览

## 质量标准

| 检查项 | 标准 |
|--------|------|
| 页数 | 在目标范围内（默认 25±5 页） |
| 图片数量 | ≥ 论文中的 Figure 数量 |
| 边界 | 所有元素 left+width ≤ SW, top+height ≤ SH |
| 重叠 | 无图片覆盖文字框 |
| 空白页 | 无完全空白的页面 |
| 文件大小 | > 100KB（含图片） |
