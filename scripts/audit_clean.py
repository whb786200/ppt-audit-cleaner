#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT审核清洗工具
功能：敏感词检测、内容清洗、百度文库规则重命名
作者：WorkBuddy AI Assistant
日期：2026-05-05
"""

import os
import sys
import json
import argparse
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
import pandas as pd

# 敏感词库路径
SENSITIVE_WORDS_FILE = Path(__file__).parent.parent / "data" / "sensitive_words.txt"

# 百度文库规则配置路径
RULES_FILE = Path(__file__).parent.parent / "data" / "baidu_wenku_rules.json"


def load_sensitive_words(file_path):
    """加载敏感词库"""
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            words = [line.strip() for line in f if line.strip() and not line.startswith('#')]
        print(f"[INFO] 加载敏感词库：{len(words)} 个词")
        return words
    except FileNotFoundError:
        print(f"[WARNING] 敏感词库文件不存在：{file_path}")
        return []


def load_rules(file_path):
    """加载百度文库规则配置"""
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            rules = json.load(f)
        print(f"[INFO] 加载规则配置：{file_path}")
        return rules
    except FileNotFoundError:
        print(f"[WARNING] 规则配置文件不存在：{file_path}")
        return {}


def detect_sensitive_words(text, sensitive_words):
    """检测文本中的敏感词"""
    if not text:
        return []
    
    found_words = []
    for word in sensitive_words:
        if word in text:
            found_words.append(word)
    
    return found_words


def clean_sensitive_words(text, sensitive_words, replace_char="***"):
    """清洗敏感词"""
    if not text:
        return text, []
    
    found_words = []
    cleaned_text = text
    
    for word in sensitive_words:
        if word in cleaned_text:
            found_words.append(word)
            cleaned_text = cleaned_text.replace(word, replace_char)
    
    return cleaned_text, found_words


def extract_ppt_text(ppt_path):
    """提取PPT中的所有文本"""
    try:
        prs = Presentation(ppt_path)
        slides_text = []
        
        for i, slide in enumerate(prs.slides, 1):
            slide_text = {
                'slide_num': i,
                'title': '',
                'content': [],
                'notes': ''
            }
            
            # 提取标题
            if slide.shapes.title:
                slide_text['title'] = slide.shapes.title.text
            
            # 提取正文
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text:
                    if shape != slide.shapes.title:
                        slide_text['content'].append(shape.text)
            
            # 提取备注
            if slide.notes_slide:
                slide_text['notes'] = slide.notes_slide.notes_text_frame.text
            
            slides_text.append(slide_text)
        
        return slides_text, prs
    except Exception as e:
        print(f"[ERROR] 读取PPT失败：{e}")
        return None, None


def audit_ppt(ppt_path, sensitive_words, rules):
    """审核PPT"""
    print(f"\n[INFO] 开始审核：{ppt_path}")
    
    slides_text, prs = extract_ppt_text(ppt_path)
    if not slides_text:
        return None
    
    audit_result = {
        'filename': os.path.basename(ppt_path),
        'total_slides': len(slides_text),
        'sensitive_words_found': [],
        'audit_issues': [],
        'passed': True
    }
    
    # 检查标题
    title = slides_text[0]['title'] if slides_text else ''
    if len(title) < rules.get('baidu_wenku', {}).get('title_min_length', 10):
        audit_result['audit_issues'].append(f"标题过短（{len(title)}字，建议≥10字）")
        audit_result['passed'] = False
    
    # 检查每页内容
    for slide_text in slides_text:
        # 检测敏感词
        all_text = slide_text['title'] + ' '.join(slide_text['content']) + slide_text['notes']
        found_words = detect_sensitive_words(all_text, sensitive_words)
        if found_words:
            audit_result['sensitive_words_found'].extend(found_words)
        
        # 检查每页文字行数
        total_lines = len(slide_text['content']) + (1 if slide_text['title'] else 0)
        if total_lines < rules.get('baidu_wenku', {}).get('min_lines_per_slide', 5):
            audit_result['audit_issues'].append(f"第{slide_text['slide_num']}页内容过少（{total_lines}行，建议≥5行）")
    
    # 检查总页数
    total_slides = len(slides_text)
    if total_slides < rules.get('baidu_wenku', {}).get('min_slides', 10):
        audit_result['audit_issues'].append(f"总页数过少（{total_slides}页，建议≥10页）")
        audit_result['passed'] = False
    
    return audit_result


def clean_ppt(ppt_path, output_path, sensitive_words):
    """清洗PPT中的敏感词"""
    print(f"\n[INFO] 开始清洗：{ppt_path}")
    
    try:
        prs = Presentation(ppt_path)
        
        for slide in prs.slides:
            # 清洗标题
            if slide.shapes.title:
                cleaned_text, found_words = clean_sensitive_words(
                    slide.shapes.title.text, sensitive_words
                )
                if found_words:
                    slide.shapes.title.text = cleaned_text
            
            # 清洗正文
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text:
                    if shape != slide.shapes.title:
                        cleaned_text, found_words = clean_sensitive_words(
                            shape.text, sensitive_words
                        )
                        if found_words:
                            shape.text = cleaned_text
        
        # 保存清洗后的PPT
        prs.save(output_path)
        print(f"[SUCCESS] 清洗完成，保存至：{output_path}")
        return True
    except Exception as e:
        print(f"[ERROR] 清洗失败：{e}")
        return False


def extract_topic_from_filename(filename):
    """
    从文件名智能提取主题（当PPT标题为空时使用）
    去除：日期前缀、页数后缀、(xx页)、[_-]分隔符、特殊标记等
    返回：清洗后的主题字符串（最多20字）
    """
    import re
    # 去掉路径，只保留文件名（不含扩展名）
    name = Path(filename).stem if isinstance(filename, (str, Path)) else str(filename)
    if isinstance(name, str) and '\\' in name:
        name = name.split('\\')[-1]
    if isinstance(name, str) and '/' in name:
        name = name.split('/')[-1]
    name = Path(name).stem  # 去掉扩展名

    # 1. 去掉百度云下载临时后缀
    name = re.sub(r'\.baiduyun\.p\.downloading.*$', '', name, flags=re.I)
    # 2. 去掉日期前缀：如 "20260323--"、"2026-03-23_" 等
    name = re.sub(r'^\d{4}[-_年]?\d{2}[-_月]?\d{2}[-_日]?[-_]*', '', name)
    # 3. 去掉常见页数标记：(115页)、(51页)、_60页、60页、32P、_32P
    name = re.sub(r'[（(]?\d+\s*页[）)]?', '', name)
    name = re.sub(r'_\d+\s*页', '', name)
    name = re.sub(r'\d+\s*[pP](?!\w)', '', name)
    # 4. 去掉特殊前缀标记：【送】、【第xxx期】、附件\d+[._]、附件\d+
    name = re.sub(r'【[^】]*】', '', name)
    name = re.sub(r'\[[^\]]*\]', '', name)
    name = re.sub(r'^附件\d+[._]', '', name)
    name = re.sub(r'^附件\d+\s*', '', name)
    # 5. 去掉开头的序号标记：如 "18."、"55."、"64."、"9-"
    name = re.sub(r'^\d+[.\-]\s*', '', name)
    # 6. 去掉末尾的A/B/C标记（如 _60页A、_60页B）
    name = re.sub(r'[A-Z]$', '', name.strip())
    # 7. 将[_-]替换为空格，使主题更可读
    name = re.sub(r'[-_]+', ' ', name)
    # 8. 去掉多余空格
    name = re.sub(r'\s+', ' ', name).strip()

    # 取前20个字符作为主题
    return name[:20] if name else ""


def extract_topic_from_slides(prs):
    """
    从PPT所有幻灯片中提取最有意义的文本作为标题
    策略：找文字最多且不含特殊符号的段落
    """
    import re
    candidates = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text.strip()
            if not text or len(text) < 3:
                continue
            # 跳过纯数字、纯符号、过长的段落（可能是正文）
            if re.match(r'^[\d\s\W]+$', text):
                continue
            if len(text) <= 50:  # 标题通常不会太长
                candidates.append(text)

    if not candidates:
        return ""

    # 优先选择含有"方案/规范/报告/教程/培训/技术/施工/管理/设计"等关键词的
    keywords = ["方案", "规范", "报告", "教程", "培训", "技术", "施工", "管理",
                "设计", "标准", "指南", "流程", "制度", "细则", "规划", "监理"]
    for c in candidates:
        if any(kw in c for kw in keywords):
            return c[:20]
    # 否则返回第一个候选
    return candidates[0][:20]


def rename_by_baidu_rules(ppt_path, rules):
    """按百度文库规则重命名文件"""
    try:
        prs = Presentation(ppt_path)
        total_slides = len(prs.slides)

        # 获取标题：优先从第一张幻灯片获取
        import re as _re
        title = ""
        if prs.slides and prs.slides[0].shapes.title:
            raw_title = prs.slides[0].shapes.title.text or ""
            title = _re.sub(r'[\x00-\x1f]', '', raw_title).strip()

        # 如果标题为空，尝试从幻灯片内容中提取
        if not title:
            title = extract_topic_from_slides(prs)

        # 如果仍然为空，从文件名提取主题
        if not title:
            title = extract_topic_from_filename(Path(ppt_path).name)

        # 生成新文件名
        from datetime import datetime
        year = datetime.now().year

        # 简化标题作为具体内容（最多20字）
        content = title[:20] if title else "未命名文档"

        # 判断文档类型（基于标题+正文关键词）
        doc_type = "PPT"
        type_keywords = {
            "方案": ["方案", "施工组织设计", "专项方案"],
            "规范": ["规范", "标准", "规程", "规定"],
            "教程": ["教程", "培训", "课件", "学习", "入门"],
            "报告": ["报告", "汇报", "述职", "总结", "分析"],
            "细则": ["细则", "监理细则", "实施细则"],
            "规划": ["规划", "监理规划"],
        }
        full_text = title
        # 扫描前3张幻灯片补充判断
        for slide in prs.slides[:3]:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    full_text += shape.text_frame.text
        for tp, kws in type_keywords.items():
            if any(kw in full_text for kw in kws):
                doc_type = tp
                break

        # 组装文件名（扩展名由调用方处理）
        new_filename = f"{content}_{doc_type}_{total_slides}页_{year}"

        # 清理文件名中的非法字符
        # 先替换控制字符
        new_filename = re.sub(r'[\x00-\x1f]', '', new_filename)
        # 替换Windows文件名非法字符
        new_filename = re.sub(r'[\\/*?:"<>|\n\r\t]', '', new_filename)
        # 将空格替换为下划线
        new_filename = re.sub(r'\s+', '_', new_filename.strip())
        # 若文件名为空则用默认名
        if not new_filename:
            new_filename = f"未命名文档_{total_slides}页_{year}"

        return new_filename
    except Exception as e:
        print(f"[ERROR] 重命名失败：{e}")
        return None


def main():
    parser = argparse.ArgumentParser(description='PPT审核清洗工具')
    parser.add_argument('--input', required=True, help='输入PPT文件路径或文件夹路径')
    parser.add_argument('--output', help='输出文件夹路径')
    parser.add_argument('--detect-only', action='store_true', help='仅检测敏感词，不修改文件')
    parser.add_argument('--sensitive-words', help='自定义敏感词库路径')
    
    args = parser.parse_args()
    
    # 加载配置
    sensitive_words = load_sensitive_words(args.sensitive_words or SENSITIVE_WORDS_FILE)
    rules = load_rules(RULES_FILE)
    
    # 处理输入路径
    input_path = Path(args.input)
    
    if input_path.is_file() and input_path.suffix.lower() == '.pptx':
        # 处理单个PPT文件
        print(f"\n{'='*50}")
        print(f"处理单个PPT文件：{input_path}")
        print(f"{'='*50}")
        
        # 审核
        audit_result = audit_ppt(str(input_path), sensitive_words, rules)
        
        if audit_result:
            print(f"\n[审核结果]")
            print(f"文件名：{audit_result['filename']}")
            print(f"总页数：{audit_result['total_slides']}")
            print(f"敏感词：{audit_result['sensitive_words_found']}")
            print(f"审核问题：{audit_result['audit_issues']}")
            print(f"是否通过：{'是' if audit_result['passed'] else '否'}")
            
            # 保存审核报告
            report_file = input_path.parent / f"audit_report_{input_path.stem}.json"
            with open(report_file, 'w', encoding='utf-8') as f:
                json.dump(audit_result, f, ensure_ascii=False, indent=2)
            print(f"审核报告已保存：{report_file}")
        
        # 如果不是仅检测模式，则执行清洗
        if not args.detect_only and audit_result and audit_result['sensitive_words_found']:
            if args.output:
                output_path = Path(args.output) / input_path.name
            else:
                output_path = input_path.parent / f"{input_path.stem}_cleaned{input_path.suffix}"
            
            clean_ppt(str(input_path), str(output_path), sensitive_words)
            
            # 重命名
            new_filename = rename_by_baidu_rules(str(output_path), rules)
            if new_filename:
                new_path = output_path.parent / new_filename
                output_path.rename(new_path)
                print(f"[INFO] 已重命名为：{new_filename}")
    
    elif input_path.is_dir():
        import shutil
        # 处理整个文件夹（兼容 .pptx 和 .ppt）
        print(f"\n{'='*50}")
        print(f"批量处理文件夹：{input_path}")
        print(f"{'='*50}")
        
        ppt_files = list(input_path.glob("*.pptx")) + list(input_path.glob("*.ppt"))
        # 过滤掉非正式文件（如 .downloading 等误识别）
        ppt_files = [f for f in ppt_files if f.suffix.lower() in ('.pptx', '.ppt')]
        print(f"找到 {len(ppt_files)} 个PPT文件")
        
        summary = {"total": len(ppt_files), "cleaned": 0, "copied": 0, "skipped": 0, "errors": 0}
        
        # 用于追踪输出目录中已使用的文件名，避免冲突
        used_names = set()

        def get_unique_path(output_dir, filename):
            """若文件名冲突则追加序号"""
            stem = Path(filename).stem
            suffix = Path(filename).suffix
            candidate = filename
            counter = 1
            while candidate in used_names or (output_dir / candidate).exists():
                candidate = f"{stem}_{counter}{suffix}"
                counter += 1
            used_names.add(candidate)
            return output_dir / candidate

        for i, ppt_file in enumerate(ppt_files, 1):
            print(f"\n[{i}/{len(ppt_files)}] 处理：{ppt_file.name}")
            
            try:
                if args.detect_only:
                    # 仅检测模式
                    audit_result = audit_ppt(str(ppt_file), sensitive_words, rules)
                    if audit_result:
                        words = audit_result.get('sensitive_words_found', [])
                        print(f"  → 敏感词：{words if words else '无'}")
                    continue

                output_dir = Path(args.output) if args.output else ppt_file.parent

                # 先审核
                audit_result = audit_ppt(str(ppt_file), sensitive_words, rules)
                has_sensitive = audit_result and audit_result.get('sensitive_words_found')

                # 确定输出文件名（先用原始文件名占位）
                tmp_path = output_dir / ppt_file.name

                if has_sensitive:
                    # 有敏感词：清洗后写入
                    clean_ppt(str(ppt_file), str(tmp_path), sensitive_words)
                    summary["cleaned"] += 1
                    print(f"  → 已清洗敏感词：{audit_result['sensitive_words_found']}")
                else:
                    # 无敏感词：直接复制
                    shutil.copy2(str(ppt_file), str(tmp_path))
                    summary["copied"] += 1
                    print(f"  → 无敏感词，直接复制")

                # 按百度文库规则重命名
                new_filename = rename_by_baidu_rules(str(tmp_path), rules)
                if new_filename:
                    # 保留原扩展名（兼容 .ppt）
                    orig_suffix = ppt_file.suffix.lower()
                    if not new_filename.lower().endswith(orig_suffix):
                        base = Path(new_filename).stem
                        new_filename = f"{base}{orig_suffix}"
                    
                    final_path = get_unique_path(output_dir, new_filename)
                    tmp_path.rename(final_path)
                    print(f"  → 重命名为：{final_path.name}")
                else:
                    # 重命名失败则用唯一原始名
                    final_path = get_unique_path(output_dir, ppt_file.name)
                    if str(tmp_path) != str(final_path):
                        tmp_path.rename(final_path)
                    print(f"  → 保留原名：{final_path.name}")
            
            except Exception as e:
                print(f"  [ERROR] 处理失败：{e}")
                summary["errors"] += 1

        print(f"\n{'='*50}")
        print(f"批量处理完成！")
        print(f"  总文件数  : {summary['total']}")
        print(f"  已清洗    : {summary['cleaned']}")
        print(f"  直接复制  : {summary['copied']}")
        print(f"  处理失败  : {summary['errors']}")
        print(f"  输出目录  : {args.output}")
        print(f"{'='*50}")
    
    else:
        print(f"[ERROR] 输入路径不存在或不是PPT文件：{input_path}")


if __name__ == "__main__":
    main()