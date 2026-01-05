#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import re
import argparse
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import parse_xml


def set_cell_background_color(cell, color):
    """设置单元格背景色"""
    tcPr = cell._element.get_or_add_tcPr()
    shading_elm = parse_xml(f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:fill="{color}"/>')
    tcPr.append(shading_elm)


def set_paragraph_background(paragraph, color):
    """设置段落背景色"""
    pPr = paragraph._element.get_or_add_pPr()
    shading_elm = parse_xml(f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:fill="{color}"/>')
    pPr.append(shading_elm)


def setup_document_styles(doc):
    """设置文档样式"""

    # 页面设置
    section = doc.sections[0]
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    # 正文样式：宋体小四号（12磅）
    normal_style = doc.styles['Normal']
    normal_style.font.name = '宋体'
    normal_style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    normal_style.font.size = Pt(12)
    normal_style.paragraph_format.line_spacing = 1.5
    normal_style.paragraph_format.first_line_indent = Cm(0.74)  # 首行缩进2字符
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(0)

    # 一级标题：黑体二号（22磅）
    h1_style = doc.styles['Heading 1']
    h1_style.font.name = '黑体'
    h1_style._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    h1_style.font.size = Pt(22)
    h1_style.font.bold = True
    h1_style.font.color.rgb = RGBColor(0, 0, 0)
    h1_style.paragraph_format.line_spacing = 1.2
    h1_style.paragraph_format.space_before = Pt(24)
    h1_style.paragraph_format.space_after = Pt(12)

    # 二级标题：黑体三号（16磅）
    h2_style = doc.styles['Heading 2']
    h2_style.font.name = '黑体'
    h2_style._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    h2_style.font.size = Pt(16)
    h2_style.font.bold = True
    h2_style.font.color.rgb = RGBColor(0, 0, 0)
    h2_style.paragraph_format.line_spacing = 1.2
    h2_style.paragraph_format.space_before = Pt(18)
    h2_style.paragraph_format.space_after = Pt(6)

    # 三级标题：黑体小三号（15磅）
    h3_style = doc.styles['Heading 3']
    h3_style.font.name = '黑体'
    h3_style._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    h3_style.font.size = Pt(15)
    h3_style.font.bold = True
    h3_style.font.color.rgb = RGBColor(0, 0, 0)
    h3_style.paragraph_format.line_spacing = 1.2
    h3_style.paragraph_format.space_before = Pt(12)
    h3_style.paragraph_format.space_after = Pt(6)

    # 四级标题：宋体小四号（12磅）
    h4_style = doc.styles['Heading 4']
    h4_style.font.name = '宋体'
    h4_style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    h4_style.font.size = Pt(12)
    h4_style.font.bold = True
    h4_style.font.color.rgb = RGBColor(0, 0, 0)
    h4_style.paragraph_format.line_spacing = 1.2
    h4_style.paragraph_format.space_before = Pt(6)
    h4_style.paragraph_format.space_after = Pt(3)

    # 五级标题：宋体小四号（12磅）
    h5_style = doc.styles['Heading 5']
    h5_style.font.name = '宋体'
    h5_style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    h5_style.font.size = Pt(12)
    h5_style.font.bold = True
    h5_style.font.color.rgb = RGBColor(0, 0, 0)
    h5_style.paragraph_format.line_spacing = 1.2

    # 列表样式
    for list_style in ['List Bullet', 'List Number']:
        style = doc.styles[list_style]
        style.font.name = '宋体'
        style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        style.font.size = Pt(12)
        style.paragraph_format.line_spacing = 1.5


def add_inline_formatting(paragraph, text):
    """添加内联格式（粗体、斜体、链接等）"""
    parts = re.split(r'(\*\*.*?\*\*|__.*?__|_.*?_|\*.*?\*|~~.*?~~|\[.*?\]\(.*?\))', text)

    for part in parts:
        if not part:
            continue

        if part.startswith('**') or part.startswith('__'):
            # 粗体
            text_content = part[2:-2]
            run = paragraph.add_run(text_content)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = Pt(12)
            run.bold = True
        elif part.startswith('~~'):
            # 删除线
            text_content = part[2:-2]
            run = paragraph.add_run(text_content)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = Pt(12)
            run.font.strike = True
        elif part.startswith('[') and '](' in part:
            # 链接
            match = re.match(r'\[(.*?)\]\((.*?)\)', part)
            if match:
                text_content = match.group(1)
                url = match.group(2)
                run = paragraph.add_run(text_content)
                run.font.name = '宋体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)
                run.font.color.rgb = RGBColor(0, 0, 255)
                run.font.underline = True
        elif part.startswith('_') or part.startswith('*'):
            # 斜体
            text_content = part[1:-1]
            run = paragraph.add_run(text_content)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.font.size = Pt(12)
            run.italic = True
        else:
            # 普通文本
            if part.strip():
                run = paragraph.add_run(part)
                run.font.name = '宋体'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)


def convert_markdown_to_word(md_file, output_file=None):
    """将 Markdown 文件转换为 Word 文档"""

    # 读取 Markdown 文件
    with open(md_file, 'r', encoding='utf-8') as f:
        md_content = f.read()

    # 创建 Word 文档
    doc = Document()

    # 设置文档样式
    setup_document_styles(doc)

    # 解析 Markdown 并转换
    lines = md_content.split('\n')
    prev_empty = False  # 用于跳过连续空行
    in_code_block = False  # 代码块状态

    for line in lines:
        line = line.rstrip()

        # 处理代码块标记
        if line.startswith('```'):
            in_code_block = not in_code_block
            continue

        # 如果在代码块内，作为代码块处理
        if in_code_block:
            # 代码块内的空行也保留
            paragraph = doc.add_paragraph()
            if line.strip():  # 非空行
                # 不使用样式，直接设置格式
                run = paragraph.add_run(line)
                run.font.name = 'Consolas'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Consolas')
                run.font.size = Pt(9)  # 小五号
            # 段落格式：无首行缩进，行距1.0
            paragraph.paragraph_format.line_spacing = 1.0
            paragraph.paragraph_format.first_line_indent = Cm(0)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            # 设置浅灰色背景
            set_paragraph_background(paragraph, 'F5F5F5')
            # 设置左右缩进，突出显示
            paragraph.paragraph_format.left_indent = Cm(0.5)
            paragraph.paragraph_format.right_indent = Cm(0.5)
            continue

        # 处理空行（跳过连续的空行）
        if not line:
            if not prev_empty:
                prev_empty = True
            else:
                continue
            continue

        prev_empty = False

        # 标题处理
        if line.startswith('# '):
            doc.add_heading(line[2:], level=1)
        elif line.startswith('## '):
            doc.add_heading(line[3:], level=2)
        elif line.startswith('### '):
            doc.add_heading(line[4:], level=3)
        elif line.startswith('#### '):
            doc.add_heading(line[5:], level=4)
        elif line.startswith('##### '):
            doc.add_heading(line[6:], level=5)

        # 表格处理
        elif line.startswith('|') and line.endswith('|'):
            cells = [cell.strip() for cell in line.split('|')[1:-1]]

            if not hasattr(doc, '_current_table'):
                table = doc.add_table(rows=1, cols=len(cells))
                table.style = 'Light Grid Accent 1'
                table.autofit = False
                doc._current_table = table
                doc._table_row = 0

            if doc._table_row == 0:
                # 表头行：黑体小四号，居中，灰色背景
                row = doc._current_table.rows[0]
                for i, cell_text in enumerate(cells):
                    cell = row.cells[i]
                    cell_para = cell.paragraphs[0]
                    cell_para.text = cell_text
                    cell_para.runs[0].font.name = '黑体'
                    cell_para.runs[0]._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                    cell_para.runs[0].font.size = Pt(12)
                    cell_para.runs[0].bold = True
                    cell_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cell_para.paragraph_format.line_spacing = 1.0
                    set_cell_background_color(cell, 'D9D9D9')
            else:
                # 数据行：宋体五号
                row = doc._current_table.add_row()
                for i, cell_text in enumerate(cells):
                    cell = row.cells[i]
                    cell_para = cell.paragraphs[0]
                    cell_para.text = cell_text
                    cell_para.runs[0].font.name = '宋体'
                    cell_para.runs[0]._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                    cell_para.runs[0].font.size = Pt(10.5)
                    cell_para.paragraph_format.line_spacing = 1.0

            doc._table_row += 1

        else:
            # 退出表格模式
            if hasattr(doc, '_current_table'):
                delattr(doc, '_current_table')
                delattr(doc, '_table_row')

            # 列表处理
            if re.match(r'^\d+\.\s', line):
                match = re.match(r'^(\d+)\.\s+(.*)', line)
                if match:
                    content = match.group(2)
                    paragraph = doc.add_paragraph(style='List Number')
                    add_inline_formatting(paragraph, content)
            elif line.startswith('- ') or line.startswith('* '):
                content = line[2:]
                paragraph = doc.add_paragraph(style='List Bullet')
                add_inline_formatting(paragraph, content)

            # 普通段落
            else:
                paragraph = doc.add_paragraph()
                add_inline_formatting(paragraph, line)

    # 设置文档属性
    doc.core_properties.title = "技术方案"
    doc.core_properties.author = "招投标项目组"

    # 确定输出文件名
    if output_file is None:
        output_file = md_file.rsplit('.', 1)[0] + '.docx'

    # 保存文档
    doc.save(output_file)

    return output_file


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description='将 Markdown 文件转换为 Word 文档'
    )
    parser.add_argument(
        'input',
        help='输入的 Markdown 文件路径'
    )
    parser.add_argument(
        '-o', '--output',
        help='输出的 Word 文件路径（默认与输入文件同名）'
    )

    args = parser.parse_args()

    # 转换文件
    output_file = convert_markdown_to_word(args.input, args.output)

    print(f"✓ Word文档已生成: {output_file}")
    print(f"\n格式设置:")
    print(f"  • 页面：A4，页边距2.5cm")
    print(f"  • 标题：黑体（一级22磅，二级16磅，三级15磅）")
    print(f"  • 正文：宋体小四号（12磅），首行缩进2字符")
    print(f"  • 标题行距：1.2倍")
    print(f"  • 正文行距：1.5倍")


if __name__ == '__main__':
    main()
