#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Markdown 转 Word 文档转换工具
支持企业公文排版规范，从外部配置文件读取样式
"""

import argparse
import os
import re
from collections import OrderedDict

import markdown
from docx import Document
from docx.shared import (
    Inches, Pt, Cm, Twips, RGBColor
)
from docx.enum.text import (
    WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
)
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
import yaml


class StyleConfig:
    """样式配置类"""
    
    def __init__(self, config_file=None):
        self.defaults = self._get_default_config()
        self.config = self.defaults.copy()
        
        if config_file and os.path.exists(config_file):
            self._load_config(config_file)
    
    def _get_default_config(self):
        """默认配置"""
        return {
            'page': {
                'margin_top': 2.54,
                'margin_bottom': 2.54,
                'margin_left': 3.17,
                'margin_right': 3.17,
                'page_width': 21,
                'page_height': 29.7
            },
            'title': {
                'font': '黑体',
                'font_size': 22,
                'bold': True,
                'alignment': 'center',
                'space_before': 12,
                'space_after': 12,
                'line_spacing': 1.5
            },
            'headings': {
                'heading_1': {
                    'font': '黑体',
                    'font_size': 16,
                    'bold': True,
                    'numbering': True,
                    'numbering_format': 'decimal',
                    'alignment': 'left',
                    'space_before': 12,
                    'space_after': 12,
                    'line_spacing': 1.5,
                    'first_line_indent': 0
                },
                'heading_2': {
                    'font': '黑体',
                    'font_size': 14,
                    'bold': True,
                    'numbering': True,
                    'numbering_format': 'decimal',
                    'alignment': 'left',
                    'space_before': 12,
                    'space_after': 12,
                    'line_spacing': 1.5,
                    'first_line_indent': 0
                },
                'heading_3': {
                    'font': '楷体_GB2312',
                    'font_size': 14,
                    'bold': True,
                    'numbering': True,
                    'numbering_format': 'decimal',
                    'alignment': 'left',
                    'space_before': 12,
                    'space_after': 12,
                    'line_spacing': 1.5,
                    'first_line_indent': 0
                }
            },
            'body': {
                'font': '仿宋_GB2312',
                'font_size': 14,
                'bold': False,
                'alignment': 'left',
                'space_before': 0,
                'space_after': 0,
                'line_spacing': 1.5,
                'first_line_indent': 2,
                'first_line_indent_unit': 'character'
            },
            'lists': {
                'ordered': {
                    'font': '仿宋_GB2312',
                    'font_size': 14,
                    'bold': False,
                    'alignment': 'left',
                    'space_before': 0,
                    'space_after': 0,
                    'line_spacing': 1.5,
                    'first_line_indent': 0,
                    'left_indent': 1.27,
                    'hanging_indent': 0.74
                },
                'bullet': {
                    'font': '仿宋_GB2312',
                    'font_size': 14,
                    'bold': False,
                    'alignment': 'left',
                    'space_before': 0,
                    'space_after': 0,
                    'line_spacing': 1.5,
                    'first_line_indent': 0,
                    'left_indent': 1.27,
                    'hanging_indent': 0.74
                }
            },
            'table': {
                'font': '仿宋_GB2312',
                'font_size': 12,
                'bold': False,
                'alignment': 'center',
                'cell_margin': 0.1,
                'header_bold': True,
                'header_alignment': 'center'
            }
        }
    
    def _load_config(self, config_file):
        """加载配置文件"""
        try:
            with open(config_file, 'r', encoding='utf-8') as f:
                user_config = yaml.safe_load(f)
            
            if user_config:
                self._merge_config(self.config, user_config)
        except Exception as e:
            print(f"警告: 加载配置文件时出错: {e}，使用默认配置")
    
    def _merge_config(self, base, user):
        """合并用户配置到基础配置"""
        for key, value in user.items():
            if key in base and isinstance(value, dict) and isinstance(base[key], dict):
                self._merge_config(base[key], value)
            else:
                base[key] = value
    
    def get(self, *keys, default=None):
        """获取配置值"""
        result = self.config
        for key in keys:
            if isinstance(result, dict) and key in result:
                result = result[key]
            else:
                return default
        return result


class MarkdownParser:
    """Markdown 解析器"""
    
    def __init__(self):
        self.md = markdown.Markdown(
            extensions=['tables', 'def_list', 'sane_lists'],
            output_format='html'
        )
    
    def parse(self, md_text):
        """解析 Markdown 文本，返回结构化元素列表"""
        lines = md_text.split('\n')
        elements = []
        i = 0
        
        # 跟踪列表状态
        list_stack = []
        
        while i < len(lines):
            line = lines[i]
            
            # 标题
            if line.startswith('#'):
                level = len(line) - len(line.lstrip('#'))
                text = line.lstrip('#').strip()
                elements.append({
                    'type': 'heading',
                    'level': level,
                    'text': text
                })
                i += 1
                continue
            
            # 检查是否是列表项
            ordered_match = re.match(r'^(\d+)\.\s+(.*)', line)
            bullet_match = re.match(r'^([\*\-\+])\s+(.*)', line)
            
            if ordered_match or bullet_match:
                list_type = 'ordered' if ordered_match else 'bullet'
                level = self._get_list_level(line)
                
                # 处理列表内容
                content = (ordered_match.group(2) if ordered_match else bullet_match.group(2)).strip()
                
                # 收集后续行（如果是多行列表项）
                while i + 1 < len(lines):
                    next_line = lines[i + 1]
                    next_level = self._get_list_level(next_line)
                    
                    # 检查是否是同一级或更深的列表项
                    if re.match(r'^(\d+\.\s+|[\*\-\+]\s+)', next_line.strip()):
                        break
                    
                    # 检查是否是空行
                    if next_line.strip() == '':
                        break
                    
                    # 检查缩进是否足够
                    if next_level >= level:
                        content += ' ' + next_line.strip()
                        i += 1
                    else:
                        break
                
                elements.append({
                    'type': 'list_item',
                    'list_type': list_type,
                    'level': level,
                    'text': content
                })
                i += 1
                continue
            
            # 检查表格
            if self._is_table_separator(line):
                # 找到表格起始位置（表头行在分隔行之前）
                table_start = i - 1
                
                # 收集表格行：从表头行开始到表格结束
                table_rows = []
                
                # 先添加表头行（分隔行之前的一行）
                if table_start >= 0 and '|' in lines[table_start]:
                    table_rows.append(lines[table_start])
                
                # 然后添加从当前行（分隔行）开始的所有表格行
                current_i = i
                while current_i < len(lines) and (
                    lines[current_i].strip() == '' or 
                    '|' in lines[current_i] or 
                    self._is_table_separator(lines[current_i])
                ):
                    if lines[current_i].strip() != '':
                        table_rows.append(lines[current_i])
                    current_i += 1
                
                # 更新 i 到表格结束位置
                i = current_i
                
                if table_rows:
                    elements.append({
                        'type': 'table',
                        'rows': table_rows
                    })
                continue
            
            # 普通段落
            if line.strip():
                # 收集连续的文本行
                paragraph_text = line.strip()
                while i + 1 < len(lines):
                    next_line = lines[i + 1]
                    if next_line.strip() == '':
                        break
                    if re.match(r'^(#+\s+|\d+\.\s+|[\*\-\+]\s+)', next_line.lstrip()):
                        break
                    if self._is_table_separator(next_line):
                        break
                    paragraph_text += ' ' + next_line.strip()
                    i += 1
                
                elements.append({
                    'type': 'paragraph',
                    'text': paragraph_text
                })
            
            i += 1
        
        return elements
    
    def _get_list_level(self, line):
        """计算列表项的缩进级别"""
        stripped = line.lstrip()
        indent = len(line) - len(stripped)
        return indent // 4  # 假设4个空格为一级
    
    def _is_table_separator(self, line):
        """检查是否是表格分隔行"""
        stripped = line.strip()
        if not stripped:
            return False
        # 检查是否只包含 |、- 和可能的冒号
        return all(c in '|:- ' for c in stripped) and '-' in stripped


class DocxGenerator:
    """Word 文档生成器"""
    
    def __init__(self, style_config):
        self.config = style_config
        self.doc = Document()
        self._setup_page()
        self._create_custom_styles()
        self._setup_numbering()
        
        # 跟踪当前列表编号
        self.ordered_list_counters = {}
        self.bullet_list_counters = {}
    
    def _setup_page(self):
        """设置页面布局"""
        page_config = self.config.get('page', default={})
        
        for section in self.doc.sections:
            if 'margin_top' in page_config:
                section.top_margin = Cm(page_config['margin_top'])
            if 'margin_bottom' in page_config:
                section.bottom_margin = Cm(page_config['margin_bottom'])
            if 'margin_left' in page_config:
                section.left_margin = Cm(page_config['margin_left'])
            if 'margin_right' in page_config:
                section.right_margin = Cm(page_config['margin_right'])
            if 'page_width' in page_config:
                section.page_width = Cm(page_config['page_width'])
            if 'page_height' in page_config:
                section.page_height = Cm(page_config['page_height'])
    
    def _create_custom_styles(self):
        """创建自定义样式"""
        # 这里可以创建更多自定义样式
        pass
    
    def _setup_numbering(self):
        """设置编号样式"""
        # 创建自定义编号样式用于标题
        pass
    
    def _apply_paragraph_style(self, paragraph, style_config):
        """应用段落样式"""
        # 字体设置
        for run in paragraph.runs:
            if 'font' in style_config:
                run.font.name = style_config['font']
                # 对于中文字体需要额外设置
                run._element.rPr.rFonts.set(qn('w:eastAsia'), style_config['font'])
            if 'font_size' in style_config:
                run.font.size = Pt(style_config['font_size'])
            if 'bold' in style_config:
                run.font.bold = style_config['bold']
        
        # 段落对齐
        alignment_map = {
            'left': WD_ALIGN_PARAGRAPH.LEFT,
            'center': WD_ALIGN_PARAGRAPH.CENTER,
            'right': WD_ALIGN_PARAGRAPH.RIGHT,
            'justify': WD_ALIGN_PARAGRAPH.JUSTIFY
        }
        if 'alignment' in style_config:
            paragraph.alignment = alignment_map.get(
                style_config['alignment'], WD_ALIGN_PARAGRAPH.LEFT
            )
        
        # 段落间距
        if 'space_before' in style_config:
            paragraph.paragraph_format.space_before = Pt(style_config['space_before'])
        if 'space_after' in style_config:
            paragraph.paragraph_format.space_after = Pt(style_config['space_after'])
        
        # 行距
        if 'line_spacing' in style_config:
            ls = style_config['line_spacing']
            # 设置行间距规则为多倍行距
            paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            # 设置行间距值
            paragraph.paragraph_format.line_spacing = ls
        
        # 首行缩进
        if 'first_line_indent' in style_config:
            indent_value = style_config['first_line_indent']
            indent_unit = style_config.get('first_line_indent_unit', 'character')
            
            if indent_unit == 'character':
                # 按字符数计算缩进（假设每个字符宽度约为0.35厘米）
                font_size = style_config.get('font_size', 14)
                # 使用 Word 的字符单位
                paragraph.paragraph_format.first_line_indent = Pt(indent_value * font_size)
            else:
                paragraph.paragraph_format.first_line_indent = Cm(indent_value)
        
        # 左缩进
        if 'left_indent' in style_config:
            paragraph.paragraph_format.left_indent = Cm(style_config['left_indent'])
        
        # 悬挂缩进
        if 'hanging_indent' in style_config:
            paragraph.paragraph_format.first_line_indent = -Cm(style_config['hanging_indent'])
            # 确保左缩进足够大
            if 'left_indent' not in style_config:
                paragraph.paragraph_format.left_indent = Cm(style_config['hanging_indent'])
    
    def add_heading(self, text, level=1):
        """添加标题"""
        heading_config = self.config.get('headings', f'heading_{level}', default={})
        if not heading_config:
            # 使用默认正文样式
            heading_config = self.config.get('body', default={})
        
        # 处理编号
        if heading_config.get('numbering', False):
            # 生成编号前缀
            number_format = heading_config.get('numbering_format', 'decimal')
            # 简单的编号实现
            pass
        
        paragraph = self.doc.add_paragraph()
        paragraph.style = f'Heading {level}'
        
        run = paragraph.add_run(text)
        # 清除现有样式，应用自定义样式
        for run in paragraph.runs:
            run.font.name = heading_config.get('font', '黑体')
            run._element.rPr.rFonts.set(qn('w:eastAsia'), heading_config.get('font', '黑体'))
            run.font.size = Pt(heading_config.get('font_size', 16))
            run.font.bold = heading_config.get('bold', True)
        
        self._apply_paragraph_style(paragraph, heading_config)
        
        return paragraph
    
    def add_paragraph(self, text):
        """添加普通段落"""
        body_config = self.config.get('body', default={})
        
        paragraph = self.doc.add_paragraph()
        run = paragraph.add_run(text)
        
        # 应用字体样式
        run.font.name = body_config.get('font', '仿宋_GB2312')
        run._element.rPr.rFonts.set(qn('w:eastAsia'), body_config.get('font', '仿宋_GB2312'))
        run.font.size = Pt(body_config.get('font_size', 14))
        run.font.bold = body_config.get('bold', False)
        
        self._apply_paragraph_style(paragraph, body_config)
        
        return paragraph
    
    def add_list_item(self, text, list_type='bullet', level=0):
        """添加列表项"""
        list_config = self.config.get('lists', list_type, default={})
        
        paragraph = self.doc.add_paragraph()
        
        # 添加列表符号或编号
        if list_type == 'bullet':
            # 项目符号
            bullet_char = '●'
            run = paragraph.add_run(f'{bullet_char} ')
        else:
            # 有序列表编号
            if level not in self.ordered_list_counters:
                self.ordered_list_counters[level] = 1
            else:
                self.ordered_list_counters[level] += 1
            
            number = self.ordered_list_counters[level]
            run = paragraph.add_run(f'{number}. ')
        
        # 应用列表项样式
        run.font.name = list_config.get('font', '仿宋_GB2312')
        run._element.rPr.rFonts.set(qn('w:eastAsia'), list_config.get('font', '仿宋_GB2312'))
        run.font.size = Pt(list_config.get('font_size', 14))
        run.font.bold = list_config.get('bold', False)
        
        # 添加文本内容
        text_run = paragraph.add_run(text)
        text_run.font.name = list_config.get('font', '仿宋_GB2312')
        text_run._element.rPr.rFonts.set(qn('w:eastAsia'), list_config.get('font', '仿宋_GB2312'))
        text_run.font.size = Pt(list_config.get('font_size', 14))
        text_run.font.bold = list_config.get('bold', False)
        
        # 应用段落样式，根据级别调整缩进
        modified_config = list_config.copy()
        # 每增加一级缩进，增加额外的缩进量
        base_left_indent = list_config.get('left_indent', 1.27)
        additional_indent = level * 0.74  # 每级增加0.74厘米
        modified_config['left_indent'] = base_left_indent + additional_indent
        
        self._apply_paragraph_style(paragraph, modified_config)
        
        return paragraph
    
    def add_table(self, rows):
        """添加表格"""
        table_config = self.config.get('table', default={})
        
        # 解析表格行
        parsed_rows = []
        for row in rows:
            # 分割单元格，处理首尾的 |
            cells = [cell.strip() for cell in row.strip().strip('|').split('|')]
            parsed_rows.append(cells)
        
        if not parsed_rows:
            return None
        
        # 创建表格
        num_cols = len(parsed_rows[0])
        num_rows = len([r for r in parsed_rows if not all(c == '' and '-' in c for c in r)])
        
        table = self.doc.add_table(rows=0, cols=num_cols)
        table.style = 'Table Grid'
        
        # 设置表格对齐
        alignment_map = {
            'left': WD_TABLE_ALIGNMENT.LEFT,
            'center': WD_TABLE_ALIGNMENT.CENTER,
            'right': WD_TABLE_ALIGNMENT.RIGHT
        }
        table.alignment = alignment_map.get(
            table_config.get('alignment', 'center'), WD_TABLE_ALIGNMENT.CENTER
        )
        
        # 添加行
        is_header = True
        for row_data in parsed_rows:
            # 跳过分隔行
            if all('-' in cell or cell == '' for cell in row_data):
                is_header = False
                continue
            
            row_cells = table.add_row().cells
            
            for i, cell_text in enumerate(row_data):
                if i < len(row_cells):
                    cell = row_cells[i]
                    # 清除默认段落和现有内容
                    if cell.paragraphs:
                        p = cell.paragraphs[0]
                        # 清除所有现有 runs
                        p.clear()
                    else:
                        p = cell.add_paragraph()
                    
                    run = p.add_run(cell_text)
                    
                    # 应用字体样式
                    font_name = table_config.get('font', '仿宋_GB2312')
                    font_size = table_config.get('font_size', 12)
                    bold = table_config.get('header_bold', True) if is_header else table_config.get('bold', False)
                    
                    run.font.name = font_name
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
                    run.font.size = Pt(font_size)
                    run.font.bold = bold
                    
                    # 单元格对齐
                    cell_alignment = table_config.get('header_alignment', 'center') if is_header else table_config.get('alignment', 'center')
                    p.alignment = alignment_map.get(cell_alignment, WD_ALIGN_PARAGRAPH.CENTER)
        
        return table
    
    def save(self, filepath):
        """保存文档"""
        self.doc.save(filepath)


class MdToDocxConverter:
    """Markdown 到 Word 转换器"""
    
    def __init__(self, config_file=None):
        self.style_config = StyleConfig(config_file)
        self.parser = MarkdownParser()
        self.generator = DocxGenerator(self.style_config)
    
    def convert(self, md_text, output_path):
        """转换 Markdown 到 Word"""
        # 解析 Markdown
        elements = self.parser.parse(md_text)
        
        # 生成文档
        for element in elements:
            if element['type'] == 'heading':
                self.generator.add_heading(element['text'], element['level'])
            elif element['type'] == 'paragraph':
                self.generator.add_paragraph(element['text'])
            elif element['type'] == 'list_item':
                self.generator.add_list_item(
                    element['text'],
                    element['list_type'],
                    element['level']
                )
            elif element['type'] == 'table':
                self.generator.add_table(element['rows'])
        
        # 保存文档
        self.generator.save(output_path)
        print(f"文档已保存到: {output_path}")


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description='Markdown 转 Word 文档转换工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  python md_to_docx.py input.md output.docx
  python md_to_docx.py input.md output.docx -c style_config.yaml
        '''
    )
    
    parser.add_argument('input', help='输入的 Markdown 文件路径')
    parser.add_argument('output', help='输出的 Word 文档路径')
    parser.add_argument('-c', '--config', help='样式配置文件路径 (YAML格式)')
    parser.add_argument('-v', '--verbose', action='store_true', help='显示详细转换信息')
    
    args = parser.parse_args()
    
    # 检查输入文件
    if not os.path.exists(args.input):
        print(f"错误: 输入文件不存在: {args.input}")
        return 1
    
    # 读取 Markdown 文件
    try:
        with open(args.input, 'r', encoding='utf-8') as f:
            md_text = f.read()
    except Exception as e:
        print(f"错误: 读取输入文件时出错: {e}")
        return 1
    
    # 创建转换器并执行转换
    try:
        converter = MdToDocxConverter(args.config)
        converter.convert(md_text, args.output)
        return 0
    except Exception as e:
        print(f"错误: 转换过程中出错: {e}")
        import traceback
        traceback.print_exc()
        return 1


if __name__ == '__main__':
    exit(main())
