---
name: md-to-word
description: This skill converts Markdown files to Word documents with proper Chinese formatting. Use it when the user asks to "convert markdown to word", "generate word from md", "export markdown as docx", "MD转Word", "markdown转word文档", or discusses document format conversion.
version: 1.0.0
---

# Markdown to Word Converter

将 Markdown 文件转换为格式化的 Word 文档，专为中文文档优化。

## 使用场景

当需要将 Markdown 格式的文档（特别是技术方案、投标文档等）转换为 Word 格式时使用。

## 实施步骤

1. 确保安装了依赖：
   ```bash
   pip install -r requirements.txt
   ```

2. 运行转换脚本：
   ```bash
   python scripts/md_to_word.py <markdown文件路径> [-o 输出文件路径]
   ```

## 转换格式特性

### 页面设置
- A4 纸张
- 页边距：上下左右各 2.5cm

### 字体样式
- **一级标题**：黑体，二号（22磅）
- **二级标题**：黑体，三号（16磅）
- **三级标题**：黑体，小三号（15磅）
- **四级标题**：宋体，小四号（12磅）
- **五级标题**：宋体，小四号（12磅）
- **正文**：宋体，小四号（12磅），首行缩进2字符

### 行距设置
- 标题行距：1.2倍
- 正文行距：1.5倍

### 支持的 Markdown 语法
- 标题（H1-H5）
- 粗体、斜体、删除线
- 链接
- 有序列表、无序列表
- 表格（带表头样式）

## 参数说明

- `input`: (必需) 输入的 Markdown 文件路径
- `-o`, `--output`: (可选) 输出的 Word 文件路径，默认与输入文件同名

## 示例

### 基本用法
```bash
python scripts/md_to_word.py 技术方案.md
```
生成 `技术方案.docx`

### 指定输出文件
```bash
python scripts/md_to_word.py 技术方案.md -o 输出文件.docx
```

## 表格样式

- **表头行**：黑体小四号，居中对齐，灰色背景（#D9D9D9）
- **数据行**：宋体五号（10.5磅）
- 自动应用表格样式：Light Grid Accent 1

## 注意事项

- 确保输入的 Markdown 文件使用 UTF-8 编码
- 表格必须使用标准的 Markdown 表格语法（`|` 分隔）
- 连续空行会被自动合并为单个空行
- 转换后会保留文档的基本结构，但某些复杂格式可能需要手动调整

## 适用场景

- 投标文档格式化
- 技术方案文档转换
- 中文公文格式输出
- Markdown 文档的 Word 格式归档
