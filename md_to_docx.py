#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Markdown 转 Word 文档转换工具
支持企业公文排版规范，从外部配置文件读取样式
实现真正的Word多级列表编号和标题自动编号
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
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.numbering import CT_Numbering
import yaml


class StyleUtils:
    """样式工具类 - 抽取公共函数"""
    
    @staticmethod
    def set_run_font(run, font_name, font_size=None, bold=None):
        """设置run的字体样式（包括中文字体）"""
        if font_name:
            run.font.name = font_name
            run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
        
        if font_size is not None:
            run.font.size = Pt(font_size)
        
        if bold is not None:
            run.font.bold = bold
    
    @staticmethod
    def set_paragraph_format(paragraph, style_config):
        """设置段落格式"""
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
        
        if 'space_before' in style_config:
            paragraph.paragraph_format.space_before = Pt(style_config['space_before'])
        
        if 'space_after' in style_config:
            paragraph.paragraph_format.space_after = Pt(style_config['space_after'])
        
        if 'line_spacing' in style_config:
            ls = style_config['line_spacing']
            paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            paragraph.paragraph_format.line_spacing = ls
        
        if 'first_line_indent' in style_config:
            indent_value = style_config['first_line_indent']
            indent_unit = style_config.get('first_line_indent_unit', 'character')
            
            if indent_unit == 'character':
                font_size = style_config.get('font_size', 14)
                paragraph.paragraph_format.first_line_indent = Pt(indent_value * font_size)
            else:
                paragraph.paragraph_format.first_line_indent = Cm(indent_value)
        
        if 'left_indent' in style_config:
            paragraph.paragraph_format.left_indent = Cm(style_config['left_indent'])
        
        if 'hanging_indent' in style_config:
            paragraph.paragraph_format.first_line_indent = -Cm(style_config['hanging_indent'])
            if 'left_indent' not in style_config:
                paragraph.paragraph_format.left_indent = Cm(style_config['hanging_indent'])


class NumberingManager:
    """Word编号管理器 - 实现真正的多级列表编号"""
    
    def __init__(self, doc, style_config):
        self.doc = doc
        self.style_config = style_config
        self.numbering_part = None
        self._init_numbering_part()
        
        self.ordered_num_id = None
        self.bullet_num_id = None
        self.heading_num_id = None
        
        self._create_ordered_numbering()
        self._create_bullet_numbering()
        self._create_heading_numbering()
    
    def _init_numbering_part(self):
        """初始化编号部件"""
        try:
            self.numbering_part = self.doc.part.numbering_part
            if not hasattr(self.numbering_part, '_element') or self.numbering_part._element is None:
                self.numbering_part._element = CT_Numbering.new()
        except Exception as e:
            print(f"警告: 初始化numbering部件时使用备用方案: {e}")
            from docx.opc.constants import RELATIONSHIP_TYPE as RT
            from docx.opc.part import PartFactory
            
            partname = '/word/numbering.xml'
            content_type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'
            element = CT_Numbering.new()
            
            numbering_part = PartFactory(
                partname, content_type, element, self.doc.part.package
            )
            self.doc.part.relate_to(numbering_part, RT.NUMBERING)
            self.numbering_part = numbering_part
    
    def _get_next_num_id(self):
        """获取下一个可用的numId"""
        max_id = 0
        if hasattr(self.numbering_part._element, 'num_lst'):
            for num in self.numbering_part._element.num_lst:
                if num.numId > max_id:
                    max_id = num.numId
        return max_id + 1
    
    def _create_abstract_num(self, levels_config, font_name=None, font_size=None):
        """创建抽象编号定义"""
        abstractNumId = self._get_next_abstract_num_id()
        
        abstract_num_xml = f'''
<w:abstractNum xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:abstractNumId="{abstractNumId}">
'''
        
        for level, config in enumerate(levels_config):
            num_fmt = config.get('numFmt', 'decimal')
            lvl_text = config.get('lvlText', f'%{level + 1}.')
            lvl_jc = config.get('lvlJc', 'left')
            start = config.get('start', 1)
            indent = config.get('indent', 0.74 * (level + 1))
            hanging = config.get('hanging', 0.74)
            
            if num_fmt == 'bullet':
                lvl_text = '●'
            
            font_xml = ''
            if font_name or font_size:
                font_xml_parts = []
                if font_name:
                    font_xml_parts.append(f'<w:rFonts w:ascii="{font_name}" w:eastAsia="{font_name}" w:hAnsi="{font_name}"/>')
                if font_size:
                    font_xml_parts.append(f'<w:sz w:val="{int(font_size * 2)}"/>')
                    font_xml_parts.append(f'<w:szCs w:val="{int(font_size * 2)}"/>')
                if font_xml_parts:
                    font_xml = '<w:rPr>' + ''.join(font_xml_parts) + '</w:rPr>'
            
            level_xml = f'''
  <w:lvl w:ilvl="{level}">
    <w:start w:val="{start}"/>
    <w:numFmt w:val="{num_fmt}"/>
    <w:lvlText w:val="{lvl_text}"/>
    <w:lvlJc w:val="{lvl_jc}"/>
    <w:pPr>
      <w:ind w:left="{int(Cm(indent).twips)}" w:hanging="{int(Cm(hanging).twips)}"/>
    </w:pPr>
'''
            if font_xml:
                level_xml += f'    {font_xml}\n'
            level_xml += '  </w:lvl>\n'
            abstract_num_xml += level_xml
        
        abstract_num_xml += '</w:abstractNum>'
        
        abstract_num = parse_xml(abstract_num_xml)
        self.numbering_part._element.insert(0, abstract_num)
        
        return abstractNumId
    
    def _get_next_abstract_num_id(self):
        """获取下一个可用的abstractNumId"""
        max_id = 0
        for abstractNum in self.numbering_part._element.findall(qn('w:abstractNum')):
            aid = int(abstractNum.get(qn('w:abstractNumId')))
            if aid > max_id:
                max_id = aid
        return max_id + 1
    
    def _create_num(self, abstractNumId):
        """创建编号实例"""
        numId = self._get_next_num_id()
        
        num_xml = f'''
<w:num xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:numId="{numId}">
  <w:abstractNumId w:val="{abstractNumId}"/>
</w:num>
'''
        num = parse_xml(num_xml)
        self.numbering_part._element.append(num)
        
        return numId
    
    def _create_ordered_numbering(self):
        """创建有序列表多级编号 - 从配置文件读取缩进"""
        list_config = self.style_config.get('lists', 'ordered', default={})
        base_indent = list_config.get('left_indent', 1.27)
        hanging_indent = list_config.get('hanging_indent', 0.74)
        font_name = list_config.get('font', '仿宋_GB2312')
        font_size = list_config.get('font_size', 14)
        
        def build_lvl_text(level_idx):
            parts = [f'%{i + 1}' for i in range(level_idx + 1)]
            return '.'.join(parts) + '.'
        
        levels = []
        for level_idx in range(9):
            level_indent = base_indent + level_idx * hanging_indent
            lvl_text = build_lvl_text(level_idx)
            
            levels.append({
                'numFmt': 'decimal',
                'lvlText': lvl_text,
                'indent': level_indent,
                'hanging': hanging_indent
            })
        
        abstractNumId = self._create_abstract_num(levels, font_name, font_size)
        self.ordered_num_id = self._create_num(abstractNumId)
        
        self._list_indents = {
            'ordered': base_indent,
            'ordered_hanging': hanging_indent,
            'bullet': base_indent,
            'bullet_hanging': hanging_indent,
        }
    
    def _create_bullet_numbering(self):
        """创建无序列表多级编号 - 从配置文件读取缩进"""
        list_config = self.style_config.get('lists', 'bullet', default={})
        base_indent = list_config.get('left_indent', 1.27)
        hanging_indent = list_config.get('hanging_indent', 0.74)
        font_name = list_config.get('font', '仿宋_GB2312')
        font_size = list_config.get('font_size', 14)
        
        bullet_symbols = ['●', '○', '■', '□', '◆', '◇', '●', '○', '■']
        
        levels = []
        for level_idx in range(9):
            level_indent = base_indent + level_idx * hanging_indent
            symbol = bullet_symbols[level_idx % len(bullet_symbols)]
            
            levels.append({
                'numFmt': 'bullet',
                'lvlText': symbol,
                'indent': level_indent,
                'hanging': hanging_indent
            })
        
        abstractNumId = self._create_abstract_num(levels, font_name, font_size)
        self.bullet_num_id = self._create_num(abstractNumId)
    
    def _create_heading_numbering(self):
        """创建标题自动编号 - 从配置文件读取格式"""
        levels = []
        
        for level_idx in range(5):
            heading_level = level_idx + 1
            heading_config = self.style_config.get('headings', f'heading_{heading_level}', default={})
            
            numbering_format = heading_config.get('numbering_format', 'decimal')
            font_name = heading_config.get('font', '黑体')
            font_size = heading_config.get('font_size', 16)
            
            def build_lvl_text(lvl):
                if lvl == 0:
                    return '%1.'
                parts = [f'%{i + 1}' for i in range(lvl + 1)]
                return '.'.join(parts)
            
            lvl_text = build_lvl_text(level_idx)
            
            levels.append({
                'numFmt': numbering_format,
                'lvlText': lvl_text,
                'indent': 0,
                'hanging': 0
            })
        
        abstractNumId = self._create_abstract_num(levels, font_name, font_size)
        self.heading_num_id = self._create_num(abstractNumId)
    
    def get_list_indent_for_level(self, list_type, level):
        """根据列表类型和层级获取缩进值（从配置计算）"""
        list_config = self.style_config.get('lists', list_type, default={})
        base_indent = list_config.get('left_indent', 1.27)
        hanging_indent = list_config.get('hanging_indent', 0.74)
        return base_indent + level * hanging_indent, hanging_indent
    
    def apply_list_numbering(self, paragraph, list_type, level):
        """应用列表编号到段落"""
        if list_type == 'ordered':
            num_id = self.ordered_num_id
        else:
            num_id = self.bullet_num_id
        
        pPr = paragraph._element.pPr
        if pPr is None:
            pPr = OxmlElement('w:pPr')
            paragraph._element.insert(0, pPr)
        
        numPr = pPr.find(qn('w:numPr'))
        if numPr is None:
            numPr = OxmlElement('w:numPr')
            pPr.append(numPr)
        
        ilvl = numPr.find(qn('w:ilvl'))
        if ilvl is None:
            ilvl = OxmlElement('w:ilvl')
            numPr.append(ilvl)
        ilvl.set(qn('w:val'), str(level))
        
        numId = numPr.find(qn('w:numId'))
        if numId is None:
            numId = OxmlElement('w:numId')
            numPr.append(numId)
        numId.set(qn('w:val'), str(num_id))
        
        indent, hanging = self.get_list_indent_for_level(list_type, level)
        
        ind = pPr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            pPr.append(ind)
        
        ind.set(qn('w:left'), str(int(Cm(indent).twips)))
        ind.set(qn('w:hanging'), str(int(Cm(hanging).twips)))
    
    def apply_heading_numbering(self, paragraph, level):
        """应用标题编号到段落"""
        if self.heading_num_id is None:
            return
        
        pPr = paragraph._element.pPr
        if pPr is None:
            pPr = OxmlElement('w:pPr')
            paragraph._element.insert(0, pPr)
        
        numPr = pPr.find(qn('w:numPr'))
        if numPr is None:
            numPr = OxmlElement('w:numPr')
            pPr.append(numPr)
        
        ilvl = numPr.find(qn('w:ilvl'))
        if ilvl is None:
            ilvl = OxmlElement('w:ilvl')
            numPr.append(ilvl)
        ilvl.set(qn('w:val'), str(level - 1))
        
        numId = numPr.find(qn('w:numId'))
        if numId is None:
            numId = OxmlElement('w:numId')
            numPr.append(numId)
        numId.set(qn('w:val'), str(self.heading_num_id))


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
                },
                'heading_4': {
                    'font': '仿宋_GB2312',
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
                'alignment': 'justify',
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
        
        while i < len(lines):
            line = lines[i]
            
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
            
            ordered_match = re.match(r'^(\d+)\.\s+(.*)', line.lstrip())
            bullet_match = re.match(r'^([\*\-\+])\s+(.*)', line.lstrip())
            
            if ordered_match or bullet_match:
                list_type = 'ordered' if ordered_match else 'bullet'
                level = self._get_list_level(line)
                content = (ordered_match.group(2) if ordered_match else bullet_match.group(2)).strip()
                
                while i + 1 < len(lines):
                    next_line = lines[i + 1]
                    next_stripped = next_line.lstrip()
                    
                    if re.match(r'^(\d+\.\s+|[\*\-\+]\s+)', next_stripped):
                        break
                    
                    if next_line.strip() == '':
                        break
                    
                    next_level = self._get_list_level(next_line)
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
            
            if self._is_table_separator(line):
                table_rows = []
                
                if i - 1 >= 0 and '|' in lines[i - 1]:
                    table_rows.append(lines[i - 1])
                
                current_i = i
                while current_i < len(lines) and (
                    lines[current_i].strip() == '' or 
                    '|' in lines[current_i] or 
                    self._is_table_separator(lines[current_i])
                ):
                    if lines[current_i].strip() != '':
                        table_rows.append(lines[current_i])
                    current_i += 1
                
                i = current_i
                
                if table_rows:
                    elements.append({
                        'type': 'table',
                        'rows': table_rows
                    })
                continue
            
            if line.strip():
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
        return indent // 4
    
    def _is_table_separator(self, line):
        """检查是否是表格分隔行 - 严谨判断"""
        stripped = line.strip()
        if not stripped:
            return False
        
        if '|' not in stripped:
            return False
        
        cells = [c.strip() for c in stripped.strip('|').split('|')]
        
        if not cells:
            return False
        
        valid_cell_count = 0
        for cell in cells:
            if not cell:
                continue
            if re.match(r'^:?-+:?$', cell) and '-' in cell:
                valid_cell_count += 1
            else:
                return False
        
        return valid_cell_count >= 1


class DocxGenerator:
    """Word 文档生成器"""
    
    def __init__(self, style_config):
        self.config = style_config
        self.doc = Document()
        self._setup_page()
        self.numbering_manager = NumberingManager(self.doc, self.config)
        
        self.heading_counters = {}
    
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
    
    def add_heading(self, text, level=1):
        """添加标题 - 支持自动编号"""
        heading_config = self.config.get('headings', f'heading_{level}', default={})
        if not heading_config:
            heading_config = self.config.get('body', default={})
        
        paragraph = self.doc.add_paragraph()
        paragraph.style = f'Heading {level}'
        
        if heading_config.get('numbering', False):
            if level not in self.heading_counters:
                self.heading_counters[level] = 1
            else:
                self.heading_counters[level] += 1
            
            for l in range(level + 1, 10):
                if l in self.heading_counters:
                    self.heading_counters[l] = 0
            
            self.numbering_manager.apply_heading_numbering(paragraph, level)
        
        run = paragraph.add_run(text)
        
        font_name = heading_config.get('font', '黑体')
        font_size = heading_config.get('font_size', 16)
        bold = heading_config.get('bold', True)
        
        StyleUtils.set_run_font(run, font_name, font_size, bold)
        
        StyleUtils.set_paragraph_format(paragraph, heading_config)
        
        return paragraph
    
    def add_paragraph(self, text):
        """添加普通段落"""
        body_config = self.config.get('body', default={})
        
        paragraph = self.doc.add_paragraph()
        run = paragraph.add_run(text)
        
        font_name = body_config.get('font', '仿宋_GB2312')
        font_size = body_config.get('font_size', 14)
        bold = body_config.get('bold', False)
        
        StyleUtils.set_run_font(run, font_name, font_size, bold)
        
        StyleUtils.set_paragraph_format(paragraph, body_config)
        
        return paragraph
    
    def add_list_item(self, text, list_type='bullet', level=0):
        """添加列表项 - 使用真正的Word多级列表编号"""
        list_config = self.config.get('lists', list_type, default={})
        
        paragraph = self.doc.add_paragraph()
        
        self.numbering_manager.apply_list_numbering(paragraph, list_type, level)
        
        run = paragraph.add_run(text)
        
        font_name = list_config.get('font', '仿宋_GB2312')
        font_size = list_config.get('font_size', 14)
        bold = list_config.get('bold', False)
        
        StyleUtils.set_run_font(run, font_name, font_size, bold)
        
        correct_indent, hanging_indent = self.numbering_manager.get_list_indent_for_level(list_type, level)
        
        modified_config = list_config.copy()
        modified_config['left_indent'] = correct_indent
        modified_config['hanging_indent'] = hanging_indent
        
        StyleUtils.set_paragraph_format(paragraph, modified_config)
        
        return paragraph
    
    def add_table(self, rows):
        """添加表格"""
        table_config = self.config.get('table', default={})
        
        parsed_rows = []
        for row in rows:
            cells = [cell.strip() for cell in row.strip().strip('|').split('|')]
            parsed_rows.append(cells)
        
        if not parsed_rows:
            return None
        
        num_cols = len(parsed_rows[0])
        
        table = self.doc.add_table(rows=0, cols=num_cols)
        table.style = 'Table Grid'
        
        alignment_map = {
            'left': WD_TABLE_ALIGNMENT.LEFT,
            'center': WD_TABLE_ALIGNMENT.CENTER,
            'right': WD_TABLE_ALIGNMENT.RIGHT
        }
        table.alignment = alignment_map.get(
            table_config.get('alignment', 'center'), WD_TABLE_ALIGNMENT.CENTER
        )
        
        is_header = True
        for row_data in parsed_rows:
            if all('-' in cell or cell == '' for cell in row_data):
                is_header = False
                continue
            
            row_cells = table.add_row().cells
            
            for i, cell_text in enumerate(row_data):
                if i < len(row_cells):
                    cell = row_cells[i]
                    
                    if cell.paragraphs:
                        p = cell.paragraphs[0]
                        p.clear()
                    else:
                        p = cell.add_paragraph()
                    
                    run = p.add_run(cell_text)
                    
                    font_name = table_config.get('font', '仿宋_GB2312')
                    font_size = table_config.get('font_size', 12)
                    bold = table_config.get('header_bold', True) if is_header else table_config.get('bold', False)
                    
                    StyleUtils.set_run_font(run, font_name, font_size, bold)
                    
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
        elements = self.parser.parse(md_text)
        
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
    
    if not os.path.exists(args.input):
        print(f"错误: 输入文件不存在: {args.input}")
        return 1
    
    try:
        with open(args.input, 'r', encoding='utf-8') as f:
            md_text = f.read()
    except Exception as e:
        print(f"错误: 读取输入文件时出错: {e}")
        return 1
    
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
