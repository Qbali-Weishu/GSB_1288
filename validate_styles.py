#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
样式验证工具
用于验证生成的Word文档样式是否与配置文件一致
"""

import argparse
import os
import sys
from collections import OrderedDict

from docx import Document
from docx.shared import Cm, Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import yaml


class StyleValidator:
    """样式验证器"""
    
    def __init__(self, config_file):
        self.config = self._load_config(config_file)
        self.results = []
        self.passed = 0
        self.failed = 0
    
    def _load_config(self, config_file):
        """加载配置文件"""
        if not os.path.exists(config_file):
            print(f"错误: 配置文件不存在: {config_file}")
            return None
        
        try:
            with open(config_file, 'r', encoding='utf-8') as f:
                return yaml.safe_load(f)
        except Exception as e:
            print(f"错误: 加载配置文件时出错: {e}")
            return None
    
    def _add_result(self, category, item, expected, actual, passed, message=""):
        """添加验证结果"""
        result = {
            'category': category,
            'item': item,
            'expected': expected,
            'actual': actual,
            'passed': passed,
            'message': message
        }
        self.results.append(result)
        
        if passed:
            self.passed += 1
        else:
            self.failed += 1
    
    def validate_page_settings(self, doc):
        """验证页面设置"""
        print("\n" + "=" * 60)
        print("验证页面设置")
        print("=" * 60)
        
        page_config = self.config.get('page', {})
        
        for section in doc.sections:
            # 验证上边距
            expected = page_config.get('margin_top', 2.54)
            actual = round(section.top_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '上边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            # 验证下边距
            expected = page_config.get('margin_bottom', 2.54)
            actual = round(section.bottom_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '下边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            # 验证左边距
            expected = page_config.get('margin_left', 3.17)
            actual = round(section.left_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '左边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            # 验证右边距
            expected = page_config.get('margin_right', 3.17)
            actual = round(section.right_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '右边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            # 验证页面宽度
            expected = page_config.get('page_width', 21)
            actual = round(section.page_width.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '页面宽度',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            # 验证页面高度
            expected = page_config.get('page_height', 29.7)
            actual = round(section.page_height.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '页面高度',
                f"{expected} cm", f"{actual} cm",
                passed
            )
        
        # 显示页面设置验证结果
        self._print_category_results('页面设置')
    
    def _get_font_info(self, run):
        """获取字体信息"""
        info = {
            'name': None,
            'size': None,
            'bold': None
        }
        
        # 获取字体名称
        if run.font.name:
            info['name'] = run.font.name
        
        # 尝试从XML中获取中文字体名称
        try:
            rpr = run._element.rPr
            if rpr is not None:
                rFonts = rpr.rFonts
                if rFonts is not None:
                    # 尝试获取中文字体
                    east_asia = rFonts.get(qn('w:eastAsia'))
                    if east_asia:
                        info['name'] = east_asia
        except:
            pass
        
        # 获取字号
        if run.font.size:
            info['size'] = run.font.size.pt
        
        # 获取加粗状态
        info['bold'] = run.font.bold
        
        return info
    
    def validate_paragraph_styles(self, doc):
        """验证段落样式"""
        print("\n" + "=" * 60)
        print("验证段落样式")
        print("=" * 60)
        
        body_config = self.config.get('body', {})
        headings_config = self.config.get('headings', {})
        
        # 统计不同类型的段落
        heading_counts = {}
        body_count = 0
        list_count = 0
        
        # 分析前几个段落的样式
        sample_paragraphs = []
        
        for i, para in enumerate(doc.paragraphs):
            # 判断段落类型
            style_name = para.style.name if para.style else ''
            
            if style_name.startswith('Heading'):
                level = style_name.split()[-1] if len(style_name.split()) > 1 else '1'
                heading_counts[level] = heading_counts.get(level, 0) + 1
                
                if heading_counts[level] <= 2:  # 每个级别取前2个样本
                    sample_paragraphs.append({
                        'type': f'heading_{level}',
                        'paragraph': para,
                        'index': i
                    })
            elif para.text and (para.text.startswith('●') or 
                                 any(c in para.text for c in '●○■□') or
                                 (len(para.text) > 2 and para.text[0].isdigit() and para.text[1] == '.')):
                list_count += 1
            elif para.text.strip():
                body_count += 1
                if body_count <= 5:  # 取前5个正文段落
                    sample_paragraphs.append({
                        'type': 'body',
                        'paragraph': para,
                        'index': i
                    })
        
        # 验证正文样式
        print(f"\n【正文段落统计】共找到 {body_count} 个正文段落")
        
        body_samples = [p for p in sample_paragraphs if p['type'] == 'body']
        for sample in body_samples[:3]:
            para = sample['paragraph']
            print(f"\n--- 段落 {sample['index'] + 1}: \"{para.text[:50]}...\" ---")
            
            for run in para.runs:
                font_info = self._get_font_info(run)
                
                # 验证字体名称
                expected_font = body_config.get('font', '仿宋_GB2312')
                actual_font = font_info['name']
                if actual_font:
                    passed = actual_font == expected_font or actual_font in [expected_font, 'SimSun']
                    self._add_result(
                        '正文样式', '字体名称',
                        expected_font, actual_font,
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                # 验证字号
                expected_size = body_config.get('font_size', 14)
                actual_size = font_info['size']
                if actual_size:
                    passed = actual_size == expected_size
                    self._add_result(
                        '正文样式', '字号',
                        f"{expected_size} pt", f"{actual_size} pt",
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                # 验证加粗
                expected_bold = body_config.get('bold', False)
                actual_bold = font_info['bold']
                if actual_bold is not None:
                    passed = actual_bold == expected_bold
                    self._add_result(
                        '正文样式', '加粗',
                        str(expected_bold), str(actual_bold),
                        passed, f"段落 {sample['index'] + 1}"
                    )
            
            # 验证行间距
            expected_ls = body_config.get('line_spacing', 1.5)
            actual_ls = para.paragraph_format.line_spacing
            if actual_ls:
                passed = actual_ls == expected_ls or abs(float(actual_ls) - expected_ls) < 0.1
                self._add_result(
                    '正文样式', '行间距',
                    str(expected_ls), str(actual_ls),
                    passed, f"段落 {sample['index'] + 1}"
                )
        
        # 验证标题样式
        print(f"\n【标题段落统计】")
        for level, count in heading_counts.items():
            print(f"  - Heading {level}: {count} 个")
        
        heading_samples = [p for p in sample_paragraphs if p['type'].startswith('heading_')]
        for sample in heading_samples:
            para = sample['paragraph']
            level = sample['type'].split('_')[1]
            heading_config = headings_config.get(f'heading_{level}', {})
            
            print(f"\n--- {sample['type'].upper()} 段落 {sample['index'] + 1}: \"{para.text[:50]}...\" ---")
            
            for run in para.runs:
                font_info = self._get_font_info(run)
                
                # 验证字体名称
                expected_font = heading_config.get('font', '黑体')
                actual_font = font_info['name']
                if actual_font:
                    passed = actual_font == expected_font
                    self._add_result(
                        f'标题样式 (H{level})', '字体名称',
                        expected_font, actual_font,
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                # 验证字号
                expected_size = heading_config.get('font_size', 16)
                actual_size = font_info['size']
                if actual_size:
                    passed = actual_size == expected_size
                    self._add_result(
                        f'标题样式 (H{level})', '字号',
                        f"{expected_size} pt", f"{actual_size} pt",
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                # 验证加粗
                expected_bold = heading_config.get('bold', True)
                actual_bold = font_info['bold']
                if actual_bold is not None:
                    passed = actual_bold == expected_bold
                    self._add_result(
                        f'标题样式 (H{level})', '加粗',
                        str(expected_bold), str(actual_bold),
                        passed, f"段落 {sample['index'] + 1}"
                    )
        
        # 显示段落样式验证结果
        self._print_category_results('正文样式')
        for level in ['1', '2', '3', '4']:
            self._print_category_results(f'标题样式 (H{level})')
    
    def validate_table_styles(self, doc):
        """验证表格样式"""
        print("\n" + "=" * 60)
        print("验证表格样式")
        print("=" * 60)
        
        table_config = self.config.get('table', {})
        
        table_count = len(doc.tables)
        print(f"\n【表格统计】共找到 {table_count} 个表格")
        
        for table_idx, table in enumerate(doc.tables):
            print(f"\n--- 表格 {table_idx + 1} ---")
            
            # 统计行数和列数
            row_count = len(table.rows)
            col_count = len(table.columns) if row_count > 0 else 0
            print(f"  行数: {row_count}, 列数: {col_count}")
            
            # 验证表头样式
            if row_count > 0:
                header_row = table.rows[0]
                print(f"\n  【表头行】")
                
                for cell_idx, cell in enumerate(header_row.cells[:3]):  # 只检查前3个单元格
                    for para in cell.paragraphs:
                        for run in para.runs:
                            font_info = self._get_font_info(run)
                            
                            # 验证表头加粗
                            expected_bold = table_config.get('header_bold', True)
                            actual_bold = font_info['bold']
                            if actual_bold is not None:
                                passed = actual_bold == expected_bold
                                self._add_result(
                                    '表格样式', '表头加粗',
                                    str(expected_bold), str(actual_bold),
                                    passed, f"表格 {table_idx + 1}, 表头单元格 {cell_idx + 1}"
                                )
                            
                            # 验证字号
                            expected_size = table_config.get('font_size', 12)
                            actual_size = font_info['size']
                            if actual_size:
                                passed = actual_size == expected_size
                                self._add_result(
                                    '表格样式', '表格字号',
                                    f"{expected_size} pt", f"{actual_size} pt",
                                    passed, f"表格 {table_idx + 1}, 表头单元格 {cell_idx + 1}"
                                )
            
            # 验证数据行样式
            if row_count > 1:
                data_row = table.rows[1]
                print(f"\n  【数据行】")
                
                for cell_idx, cell in enumerate(data_row.cells[:3]):  # 只检查前3个单元格
                    for para in cell.paragraphs:
                        for run in para.runs:
                            font_info = self._get_font_info(run)
                            
                            # 验证字号
                            expected_size = table_config.get('font_size', 12)
                            actual_size = font_info['size']
                            if actual_size:
                                passed = actual_size == expected_size
                                self._add_result(
                                    '表格样式', '表格字号',
                                    f"{expected_size} pt", f"{actual_size} pt",
                                    passed, f"表格 {table_idx + 1}, 数据行单元格 {cell_idx + 1}"
                                )
        
        # 显示表格样式验证结果
        self._print_category_results('表格样式')
    
    def validate_list_styles(self, doc):
        """验证列表样式"""
        print("\n" + "=" * 60)
        print("验证列表样式")
        print("=" * 60)
        
        lists_config = self.config.get('lists', {})
        ordered_config = lists_config.get('ordered', {})
        bullet_config = lists_config.get('bullet', {})
        
        # 查找列表项
        list_paragraphs = []
        
        for i, para in enumerate(doc.paragraphs):
            text = para.text.strip()
            if not text:
                continue
            
            # 排除标题段落
            style_name = para.style.name if para.style else ''
            if style_name.startswith('Heading'):
                continue
            
            # 检查是否是有序列表项 (以数字.开头且不是标题)
            is_ordered = False
            # 检查是否以 "数字. " 开头（真正的列表项格式）
            if len(text) > 2 and text[0].isdigit() and text[1] == '.':
                # 进一步确认：检查是否有项目符号字符或缩进
                is_ordered = True
            
            # 检查是否是无序列表项 (包含项目符号)
            is_bullet = any(c in text for c in '●○■□◆◇')
            
            if is_ordered or is_bullet:
                list_paragraphs.append({
                    'index': i,
                    'paragraph': para,
                    'type': 'ordered' if is_ordered else 'bullet',
                    'text': text
                })
        
        print(f"\n【列表统计】共找到 {len(list_paragraphs)} 个列表段落")
        
        # 验证有序列表
        ordered_samples = [p for p in list_paragraphs if p['type'] == 'ordered'][:5]
        if ordered_samples:
            print(f"\n【有序列表样本】")
            for sample in ordered_samples[:3]:
                print(f"\n--- 有序列表项 {sample['index'] + 1}: \"{sample['text'][:40]}...\" ---")
                
                for run in sample['paragraph'].runs:
                    font_info = self._get_font_info(run)
                    
                    # 验证字体
                    expected_font = ordered_config.get('font', '仿宋_GB2312')
                    actual_font = font_info['name']
                    if actual_font:
                        passed = actual_font == expected_font
                        self._add_result(
                            '列表样式', '有序列表字体',
                            expected_font, actual_font,
                            passed, f"列表项 {sample['index'] + 1}"
                        )
                    
                    # 验证字号
                    expected_size = ordered_config.get('font_size', 14)
                    actual_size = font_info['size']
                    if actual_size:
                        passed = actual_size == expected_size
                        self._add_result(
                            '列表样式', '有序列表字号',
                            f"{expected_size} pt", f"{actual_size} pt",
                            passed, f"列表项 {sample['index'] + 1}"
                        )
        
        # 验证无序列表
        bullet_samples = [p for p in list_paragraphs if p['type'] == 'bullet'][:5]
        if bullet_samples:
            print(f"\n【无序列表样本】")
            for sample in bullet_samples[:3]:
                print(f"\n--- 无序列表项 {sample['index'] + 1}: \"{sample['text'][:40]}...\" ---")
                
                for run in sample['paragraph'].runs:
                    font_info = self._get_font_info(run)
                    
                    # 验证字体
                    expected_font = bullet_config.get('font', '仿宋_GB2312')
                    actual_font = font_info['name']
                    if actual_font:
                        passed = actual_font == expected_font
                        self._add_result(
                            '列表样式', '无序列表字体',
                            expected_font, actual_font,
                            passed, f"列表项 {sample['index'] + 1}"
                        )
                    
                    # 验证字号
                    expected_size = bullet_config.get('font_size', 14)
                    actual_size = font_info['size']
                    if actual_size:
                        passed = actual_size == expected_size
                        self._add_result(
                            '列表样式', '无序列表字号',
                            f"{expected_size} pt", f"{actual_size} pt",
                            passed, f"列表项 {sample['index'] + 1}"
                        )
        
        # 显示列表样式验证结果
        self._print_category_results('列表样式')
    
    def _print_category_results(self, category):
        """打印某类别的验证结果"""
        category_results = [r for r in self.results if r['category'] == category]
        if not category_results:
            return
        
        print(f"\n【{category} 验证结果】")
        
        # 按项目分组
        by_item = {}
        for r in category_results:
            item = r['item']
            if item not in by_item:
                by_item[item] = []
            by_item[item].append(r)
        
        for item, results in by_item.items():
            # 检查该项目的所有结果
            all_passed = all(r['passed'] for r in results)
            sample = results[0]
            
            status = "✓ 通过" if all_passed else "✗ 失败"
            print(f"  {status}: {item}")
            print(f"    期望值: {sample['expected']}")
            print(f"    实际值: {sample['actual']}")
            
            if not all_passed:
                for r in results:
                    if not r['passed']:
                        print(f"    失败位置: {r['message']}")
    
    def generate_report(self):
        """生成验证报告"""
        print("\n" + "=" * 60)
        print("验证报告汇总")
        print("=" * 60)
        
        total = self.passed + self.failed
        pass_rate = (self.passed / total * 100) if total > 0 else 0
        
        print(f"\n总验证项: {total}")
        print(f"通过: {self.passed}")
        print(f"失败: {self.failed}")
        print(f"通过率: {pass_rate:.1f}%")
        
        # 按类别统计
        print("\n【按类别统计】")
        categories = set(r['category'] for r in self.results)
        for category in sorted(categories):
            cat_results = [r for r in self.results if r['category'] == category]
            cat_passed = sum(1 for r in cat_results if r['passed'])
            cat_total = len(cat_results)
            cat_rate = (cat_passed / cat_total * 100) if cat_total > 0 else 0
            print(f"  {category}: {cat_passed}/{cat_total} ({cat_rate:.1f}%)")
        
        # 显示失败的项目
        if self.failed > 0:
            print("\n【失败项目详情】")
            failed = [r for r in self.results if not r['passed']]
            for r in failed:
                print(f"  - [{r['category']}] {r['item']}")
                print(f"    期望: {r['expected']}, 实际: {r['actual']}")
                if r['message']:
                    print(f"    位置: {r['message']}")
        
        return self.failed == 0
    
    def validate(self, docx_path):
        """执行完整验证"""
        if not os.path.exists(docx_path):
            print(f"错误: 文档不存在: {docx_path}")
            return False
        
        if not self.config:
            print("错误: 配置文件未加载")
            return False
        
        try:
            doc = Document(docx_path)
        except Exception as e:
            print(f"错误: 无法打开文档: {e}")
            return False
        
        print("\n" + "=" * 60)
        print(f"样式验证报告")
        print(f"验证文档: {docx_path}")
        print(f"配置文件: 已加载")
        print("=" * 60)
        
        # 执行各项验证
        self.validate_page_settings(doc)
        self.validate_paragraph_styles(doc)
        self.validate_table_styles(doc)
        self.validate_list_styles(doc)
        
        # 生成报告
        success = self.generate_report()
        
        return success


# 导入 qn 用于XML处理
from docx.oxml.ns import qn


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description='Word文档样式验证工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  python validate_styles.py output.docx -c style_config.yaml
        '''
    )
    
    parser.add_argument('docx', help='要验证的Word文档路径')
    parser.add_argument('-c', '--config', required=True, help='样式配置文件路径 (YAML格式)')
    parser.add_argument('-v', '--verbose', action='store_true', help='显示详细验证信息')
    
    args = parser.parse_args()
    
    # 创建验证器并执行验证
    validator = StyleValidator(args.config)
    success = validator.validate(args.docx)
    
    return 0 if success else 1


if __name__ == '__main__':
    exit(main())
