# Stage 1: EXTRACT — 深度提取论文内容

## 目标

从PDF论文中提取完整的结构化内容，作为后续所有阶段的基础。

## 输入

- 论文PDF路径（来自用户参数）

## 输出

- `workdir/content.md`：结构化的论文内容

## 执行步骤

### 1. 检查依赖

```python
try:
    import fitz  # PyMuPDF
except ImportError:
    # 尝试安装
    subprocess.run(["pip", "install", "PyMuPDF"], check=True)
    import fitz
```

### 2. 逐页提取全文

使用 PyMuPDF 逐页提取文本，按页码标记分隔。

```python
doc = fitz.open(pdf_path)
for page_num in range(len(doc)):
    text = doc[page_num].get_text()
    # 记录每页文本
```

### 3. 结构化整理

按以下结构整理提取的文本：

```markdown
# 论文信息
- 标题（中文 + 英文）
- 作者列表（含单位）
- 期刊/会议信息（名称、卷号、页码、DOI）
- 关键词

# 摘要
（完整摘要内容）

# 1. Introduction
（完整内容，保留所有段落）

# 2. Literature Review
（完整内容）

## 2.1 子章节标题
（内容）

# 3. Methodology
（完整内容，含公式描述）

## 3.x 每个子节
（内容）

# 4. Case Study / Experiments
（完整内容）

# 5. Results & Discussion
（完整内容）

# 6. Conclusion
（完整内容）
```

### 4. 提取表格数据

对于论文中的每个表格：
- 记录表格编号（Table 1, Table 2, ...）
- 记录所在页码
- 提取完整的表格数据（列名 + 所有行）
- 保留所有数值精度

以 Markdown 表格格式保存到 content.md 的对应章节。

### 5. 记录图表位置

在 content.md 中记录每个 Figure 和 Table 的位置信息：

```markdown
## 图表位置索引
- Figure 1: 第X页, y坐标范围 xxx-xxx
- Figure 2: 第X页, 嵌入图片
- Table 1: 第X页
- Table 2: 第X页
```

### 6. 提取关键数值

在 content.md 末尾添加关键数值摘要：

```markdown
## 关键数值
- 样本量/数据规模: xxx
- 核心结果: xxx
- 性能提升/改善幅度: xxx
- 对比方法数量: xxx
```

## 质量检查

提取完成后：
1. 检查 content.md 的字节数，确保不为空
2. 检查是否包含所有主要章节
3. 检查所有 Figure/Table 是否都已记录位置
4. 如果某页提取的文本过短（< 100字符），可能需要特殊处理（如扫描页面）

## 写入文件

将结构化内容写入 `workdir/content.md`。
