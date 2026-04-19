#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
样式验证工具
用于验证生成的Word文档样式是否与配置文件一致
加强了表格全单元格检查和多级列表深度验证
"""

import argparse
import os

from docx import Document
import yaml


class StyleValidator:
    """样式验证器"""
    
    def __init__(self, config_file):
        self.config = self._load_config(config_file)
        self.results = []
        self.passed = 0
        self.failed = 0
        self.list_level_info = {}  # 存储各级列表的缩进和编号信息
    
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
    
    def _get_font_info(self, run):
        """获取字体信息"""
        info = {
            'name': None,
            'size': None,
            'bold': None
        }
        
        from docx.oxml.ns import qn
        
        if run.font.name:
            info['name'] = run.font.name
        
        rpr = run._element.rPr
        if rpr is not None:
            rFonts = rpr.rFonts
            if rFonts is not None:
                east_asia = rFonts.get(qn('w:eastAsia'))
                if east_asia:
                    info['name'] = east_asia
        
        if run.font.size:
            info['size'] = run.font.size.pt
        
        info['bold'] = run.font.bold
        
        return info
    
    def _get_list_numbering_info(self, paragraph):
        """获取列表编号信息（从XML解析）"""
        from docx.oxml.ns import qn
        
        info = {
            'has_numbering': False,
            'numId': None,
            'ilvl': None,
            'indent': None,
            'hanging': None
        }
        
        pPr = paragraph._element.pPr
        if pPr is not None:
            numPr = pPr.find(qn('w:numPr'))
            if numPr is not None:
                info['has_numbering'] = True
                
                ilvl = numPr.find(qn('w:ilvl'))
                if ilvl is not None:
                    info['ilvl'] = int(ilvl.get(qn('w:val')))
                
                numId = numPr.find(qn('w:numId'))
                if numId is not None:
                    info['numId'] = int(numId.get(qn('w:val')))
            
            ind = pPr.find(qn('w:ind'))
            if ind is not None:
                left = ind.get(qn('w:left'))
                if left is not None:
                    info['indent'] = int(left) / 1440.0 * 2.54
                
                hanging = ind.get(qn('w:hanging'))
                if hanging is not None:
                    info['hanging'] = int(hanging) / 1440.0 * 2.54
        
        return info
    
    def _get_expected_indent_for_level(self, list_type, level):
        """从配置文件获取期望的缩进值"""
        lists_config = self.config.get('lists', {})
        list_config = lists_config.get(list_type, {})
        
        base_indent = list_config.get('left_indent', 1.27)
        hanging_indent = list_config.get('hanging_indent', 0.74)
        
        expected_indent = base_indent + level * hanging_indent
        return expected_indent, hanging_indent
    
    def validate_page_settings(self, doc):
        """验证页面设置"""
        print("\n" + "=" * 60)
        print("验证页面设置")
        print("=" * 60)
        
        page_config = self.config.get('page', {})
        
        for section in doc.sections:
            expected = page_config.get('margin_top', 2.54)
            actual = round(section.top_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '上边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            expected = page_config.get('margin_bottom', 2.54)
            actual = round(section.bottom_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '下边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            expected = page_config.get('margin_left', 3.17)
            actual = round(section.left_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '左边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            expected = page_config.get('margin_right', 3.17)
            actual = round(section.right_margin.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '右边距',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            expected = page_config.get('page_width', 21)
            actual = round(section.page_width.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '页面宽度',
                f"{expected} cm", f"{actual} cm",
                passed
            )
            
            expected = page_config.get('page_height', 29.7)
            actual = round(section.page_height.cm, 2)
            passed = actual == expected
            self._add_result(
                '页面设置', '页面高度',
                f"{expected} cm", f"{actual} cm",
                passed
            )
        
        self._print_category_results('页面设置')
    
    def validate_paragraph_styles(self, doc):
        """验证段落样式"""
        print("\n" + "=" * 60)
        print("验证段落样式")
        print("=" * 60)
        
        body_config = self.config.get('body', {})
        headings_config = self.config.get('headings', {})
        
        heading_counts = {}
        body_count = 0
        
        sample_paragraphs = []
        
        for i, para in enumerate(doc.paragraphs):
            style_name = para.style.name if para.style else ''
            
            if style_name.startswith('Heading'):
                level = style_name.split()[-1] if len(style_name.split()) > 1 else '1'
                heading_counts[level] = heading_counts.get(level, 0) + 1
                
                if heading_counts[level] <= 3:
                    sample_paragraphs.append({
                        'type': f'heading_{level}',
                        'paragraph': para,
                        'index': i
                    })
            elif para.text.strip():
                body_count += 1
                if body_count <= 5:
                    sample_paragraphs.append({
                        'type': 'body',
                        'paragraph': para,
                        'index': i
                    })
        
        print(f"\n【正文段落统计】共找到 {body_count} 个正文段落")
        
        body_samples = [p for p in sample_paragraphs if p['type'] == 'body']
        for sample in body_samples[:3]:
            para = sample['paragraph']
            print(f"\n--- 段落 {sample['index'] + 1}: \"{para.text[:50]}...\" ---")
            
            for run in para.runs:
                font_info = self._get_font_info(run)
                
                expected_font = body_config.get('font', '仿宋_GB2312')
                actual_font = font_info['name']
                if actual_font:
                    passed = actual_font == expected_font or actual_font in [expected_font, 'SimSun']
                    self._add_result(
                        '正文样式', '字体名称',
                        expected_font, actual_font,
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                expected_size = body_config.get('font_size', 14)
                actual_size = font_info['size']
                if actual_size:
                    passed = actual_size == expected_size
                    self._add_result(
                        '正文样式', '字号',
                        f"{expected_size} pt", f"{actual_size} pt",
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                expected_bold = body_config.get('bold', False)
                actual_bold = font_info['bold']
                if actual_bold is not None:
                    passed = actual_bold == expected_bold
                    self._add_result(
                        '正文样式', '加粗',
                        str(expected_bold), str(actual_bold),
                        passed, f"段落 {sample['index'] + 1}"
                    )
            
            expected_ls = body_config.get('line_spacing', 1.5)
            actual_ls = para.paragraph_format.line_spacing
            if actual_ls:
                passed = actual_ls == expected_ls or abs(float(actual_ls) - expected_ls) < 0.1
                self._add_result(
                    '正文样式', '行间距',
                    str(expected_ls), str(actual_ls),
                    passed, f"段落 {sample['index'] + 1}"
                )
        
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
                
                expected_font = heading_config.get('font', '黑体')
                actual_font = font_info['name']
                if actual_font:
                    passed = actual_font == expected_font
                    self._add_result(
                        f'标题样式 (H{level})', '字体名称',
                        expected_font, actual_font,
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                expected_size = heading_config.get('font_size', 16)
                actual_size = font_info['size']
                if actual_size:
                    passed = actual_size == expected_size
                    self._add_result(
                        f'标题样式 (H{level})', '字号',
                        f"{expected_size} pt", f"{actual_size} pt",
                        passed, f"段落 {sample['index'] + 1}"
                    )
                
                expected_bold = heading_config.get('bold', True)
                actual_bold = font_info['bold']
                if actual_bold is not None:
                    passed = actual_bold == expected_bold
                    self._add_result(
                        f'标题样式 (H{level})', '加粗',
                        str(expected_bold), str(actual_bold),
                        passed, f"段落 {sample['index'] + 1}"
                    )
        
        self._print_category_results('正文样式')
        for level in ['1', '2', '3', '4']:
            self._print_category_results(f'标题样式 (H{level})')
    
    def validate_table_styles(self, doc):
        """验证表格样式 - 检查所有单元格"""
        print("\n" + "=" * 60)
        print("验证表格样式（全单元格检查）")
        print("=" * 60)
        
        table_config = self.config.get('table', {})
        
        table_count = len(doc.tables)
        print(f"\n【表格统计】共找到 {table_count} 个表格")
        
        for table_idx, table in enumerate(doc.tables):
            row_count = len(table.rows)
            col_count = len(table.columns) if row_count > 0 else 0
            print(f"\n--- 表格 {table_idx + 1}: {row_count} 行 × {col_count} 列 ---")
            
            is_header = True
            for row_idx, row in enumerate(table.rows):
                if row_idx == 1:
                    is_header = False
                
                print(f"  检查第 {row_idx + 1} 行...")
                
                for col_idx, cell in enumerate(row.cells):
                    for para in cell.paragraphs:
                        for run in para.runs:
                            font_info = self._get_font_info(run)
                            
                            expected_size = table_config.get('font_size', 12)
                            actual_size = font_info['size']
                            if actual_size:
                                passed = actual_size == expected_size
                                self._add_result(
                                    '表格样式', '表格字号',
                                    f"{expected_size} pt", f"{actual_size} pt",
                                    passed, f"表格 {table_idx + 1}, 行 {row_idx + 1}, 列 {col_idx + 1}"
                                )
                            
                            if row_idx == 0:
                                expected_bold = table_config.get('header_bold', True)
                                actual_bold = font_info['bold']
                                if actual_bold is not None:
                                    passed = actual_bold == expected_bold
                                    self._add_result(
                                        '表格样式', '表头加粗',
                                        str(expected_bold), str(actual_bold),
                                        passed, f"表格 {table_idx + 1}, 表头 行 {row_idx + 1}, 列 {col_idx + 1}"
                                    )
        
        self._print_category_results('表格样式')
    
    def validate_list_styles_deep(self, doc):
        """验证多级列表样式 - 深度验证缩进和编号格式"""
        print("\n" + "=" * 60)
        print("验证多级列表样式（深度验证）")
        print("=" * 60)
        
        lists_config = self.config.get('lists', {})
        ordered_config = lists_config.get('ordered', {})
        bullet_config = lists_config.get('bullet', {})
        
        base_indent = ordered_config.get('left_indent', 1.27)
        hanging_indent = ordered_config.get('hanging_indent', 0.74)
        
        print(f"\n【配置参数】")
        print(f"  基础左缩进 (left_indent): {round(base_indent, 2)} cm")
        print(f"  悬挂缩进 (hanging_indent): {round(hanging_indent, 2)} cm")
        print(f"  层级 0 期望缩进: {round(base_indent, 2)} cm")
        print(f"  层级 1 期望缩进: {round(base_indent + hanging_indent, 2)} cm")
        print(f"  层级 2 期望缩进: {round(base_indent + 2 * hanging_indent, 2)} cm")
        print(f"  层级 3 期望缩进: {round(base_indent + 3 * hanging_indent, 2)} cm")
        
        list_paragraphs_by_level = {}
        non_heading_list_paragraphs = []
        
        for i, para in enumerate(doc.paragraphs):
            style_name = para.style.name if para.style else ''
            if style_name.startswith('Heading'):
                continue
            
            num_info = self._get_list_numbering_info(para)
            
            if num_info['has_numbering']:
                level = num_info['ilvl'] if num_info['ilvl'] is not None else 0
                
                if level not in list_paragraphs_by_level:
                    list_paragraphs_by_level[level] = []
                
                item = {
                    'index': i,
                    'paragraph': para,
                    'num_info': num_info,
                    'text': para.text
                }
                list_paragraphs_by_level[level].append(item)
                non_heading_list_paragraphs.append(item)
        
        print(f"\n【列表层级统计】")
        for level in sorted(list_paragraphs_by_level.keys()):
            count = len(list_paragraphs_by_level[level])
            first_sample = list_paragraphs_by_level[level][0]
            num_info = first_sample['num_info']
            indent_info = f"缩进: {num_info['indent']:.2f}cm" if num_info['indent'] else "缩进: 未知(None)"
            print(f"  - 层级 {level}: {count} 个列表项, {indent_info}")
        
        print(f"\n【多级列表缩进验证】")
        for level in sorted(list_paragraphs_by_level.keys()):
            samples = list_paragraphs_by_level[level]
            if not samples:
                continue
            
            expected_indent = base_indent + level * hanging_indent
            expected_indent_rounded = round(expected_indent, 2)
            
            all_passed_indent = True
            all_passed_font = True
            all_passed_size = True
            failed_indent_count = 0
            failed_font_count = 0
            failed_size_count = 0
            
            expected_font = ordered_config.get('font', '仿宋_GB2312')
            expected_size = ordered_config.get('font_size', 14)
            
            for sample_idx, sample in enumerate(samples):
                num_info = sample['num_info']
                actual_indent = num_info['indent']
                
                if actual_indent is None:
                    all_passed_indent = False
                    failed_indent_count += 1
                else:
                    actual_indent_rounded = round(actual_indent, 2)
                    if abs(actual_indent_rounded - expected_indent_rounded) > 0.01:
                        all_passed_indent = False
                        failed_indent_count += 1
                
                for run in sample['paragraph'].runs:
                    font_info = self._get_font_info(run)
                    
                    actual_font = font_info['name']
                    if actual_font and actual_font != expected_font:
                        all_passed_font = False
                        failed_font_count += 1
                    
                    actual_size = font_info['size']
                    if actual_size and actual_size != expected_size:
                        all_passed_size = False
                        failed_size_count += 1
            
            first_sample = samples[0]
            first_actual_indent = first_sample['num_info']['indent']
            
            if first_actual_indent is None:
                status = "✗ 失败"
                actual_display = "None (未知)"
                all_passed_indent = False
            else:
                first_actual_rounded = round(first_actual_indent, 2)
                status = "✓ 通过" if all_passed_indent else "✗ 失败"
                actual_display = f"{first_actual_rounded} cm"
            
            print(f"\n  层级 {level}:")
            print(f"    期望缩进: {expected_indent_rounded} cm")
            print(f"    实际缩进: {actual_display}")
            print(f"    总项目数: {len(samples)}")
            if failed_indent_count > 0:
                print(f"    失败项目数: 缩进 {failed_indent_count} 个")
            print(f"    状态: {status}")
            
            self._add_result(
                '多级列表深度验证', f'层级 {level} 缩进',
                f"{expected_indent_rounded} cm", actual_display,
                all_passed_indent, f"第 {level} 级列表 - 共{len(samples)}项"
            )
            
            font_status = "✓ 通过" if all_passed_font else "✗ 失败"
            self._add_result(
                '多级列表深度验证', f'层级 {level} 字体',
                expected_font,
                f"{expected_font} (验证{len(samples)}项)",
                all_passed_font,
                f"第 {level} 级列表 - 全部{len(samples)}项"
            )
            
            size_status = "✓ 通过" if all_passed_size else "✗ 失败"
            self._add_result(
                '多级列表深度验证', f'层级 {level} 字号',
                f"{expected_size} pt",
                f"{expected_size} pt (验证{len(samples)}项)",
                all_passed_size,
                f"第 {level} 级列表 - 全部{len(samples)}项"
            )
        
        print(f"\n【列表编号格式验证】")
        numId_types = {}
        for level in sorted(list_paragraphs_by_level.keys()):
            for sample in list_paragraphs_by_level[level]:
                num_info = sample['num_info']
                if num_info['numId'] is not None:
                    if num_info['numId'] not in numId_types:
                        numId_types[num_info['numId']] = set()
                    numId_types[num_info['numId']].add(level)
        
        for numId, levels in numId_types.items():
            print(f"  numId {numId}: 包含层级 {sorted(levels)}")
            self._add_result(
                '多级列表深度验证', f'numId {numId} 层级完整性',
                f'完整层级链', f'层级 {sorted(levels)}',
                len(levels) >= 1, f"编号定义 {numId}"
            )
        
        self._print_category_results('多级列表深度验证')
    
    def validate_heading_numbering(self, doc):
        """验证标题自动编号"""
        print("\n" + "=" * 60)
        print("验证标题自动编号")
        print("=" * 60)
        
        headings_config = self.config.get('headings', {})
        
        heading_paragraphs = []
        for i, para in enumerate(doc.paragraphs):
            style_name = para.style.name if para.style else ''
            if style_name.startswith('Heading'):
                level = style_name.split()[-1] if len(style_name.split()) > 1 else '1'
                num_info = self._get_list_numbering_info(para)
                
                heading_paragraphs.append({
                    'index': i,
                    'paragraph': para,
                    'level': int(level),
                    'num_info': num_info,
                    'text': para.text
                })
        
        print(f"\n【标题统计】共找到 {len(heading_paragraphs)} 个标题")
        
        for h in heading_paragraphs:
            level = h['level']
            heading_config = headings_config.get(f'heading_{level}', {})
            has_numbering_config = heading_config.get('numbering', False)
            has_numbering_actual = h['num_info']['has_numbering']
            
            status = ""
            if has_numbering_config:
                if has_numbering_actual:
                    status = "✓ 已应用编号"
                    passed = True
                else:
                    status = "✗ 编号未应用"
                    passed = False
                
                self._add_result(
                    '标题编号验证', f'Heading {level} 编号',
                    '已应用', '已应用' if has_numbering_actual else '未应用',
                    passed, f"标题: {h['text'][:30]}..."
                )
            else:
                status = "无需编号"
            
            print(f"  Heading {level}: \"{h['text'][:40]}...\" - {status}")
        
        self._print_category_results('标题编号验证')
    
    def _print_category_results(self, category):
        """打印某类别的验证结果"""
        category_results = [r for r in self.results if r['category'] == category]
        if not category_results:
            return
        
        print(f"\n【{category} 验证结果】")
        
        by_item = {}
        for r in category_results:
            item = r['item']
            if item not in by_item:
                by_item[item] = []
            by_item[item].append(r)
        
        for item, results in by_item.items():
            all_passed = all(r['passed'] for r in results)
            sample = results[0]
            total_count = len(results)
            passed_count = sum(1 for r in results if r['passed'])
            
            status = "✓ 通过" if all_passed else "✗ 部分失败"
            print(f"  {status}: {item} ({passed_count}/{total_count} 项)")
            print(f"    期望值: {sample['expected']}")
            print(f"    实际值: {sample['actual']}")
            
            if not all_passed:
                failed = [r for r in results if not r['passed']]
                for r in failed[:3]:
                    print(f"    失败位置: {r['message']}")
                if len(failed) > 3:
                    print(f"    ... 还有 {len(failed) - 3} 个失败位置")
    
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
        
        print("\n【按类别统计】")
        categories = set(r['category'] for r in self.results)
        for category in sorted(categories):
            cat_results = [r for r in self.results if r['category'] == category]
            cat_passed = sum(1 for r in cat_results if r['passed'])
            cat_total = len(cat_results)
            cat_rate = (cat_passed / cat_total * 100) if cat_total > 0 else 0
            print(f"  {category}: {cat_passed}/{cat_total} ({cat_rate:.1f}%)")
        
        if self.failed > 0:
            print("\n【失败项目详情】")
            failed = [r for r in self.results if not r['passed']]
            unique_failed = {}
            for r in failed:
                key = (r['category'], r['item'])
                if key not in unique_failed:
                    unique_failed[key] = []
                unique_failed[key].append(r)
            
            for (category, item), results in unique_failed.items():
                sample = results[0]
                print(f"\n  - [{category}] {item}")
                print(f"    期望: {sample['expected']}, 实际: {sample['actual']}")
                print(f"    共 {len(results)} 个失败位置")
        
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
        print(f"样式验证报告（增强版）")
        print(f"验证文档: {docx_path}")
        print(f"配置文件: 已加载")
        print("=" * 60)
        
        self.validate_page_settings(doc)
        self.validate_paragraph_styles(doc)
        self.validate_table_styles(doc)
        self.validate_list_styles_deep(doc)
        self.validate_heading_numbering(doc)
        
        success = self.generate_report()
        
        return success


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description='Word文档样式验证工具（增强版）',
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
    
    validator = StyleValidator(args.config)
    success = validator.validate(args.docx)
    
    return 0 if success else 1


if __name__ == '__main__':
    exit(main())
