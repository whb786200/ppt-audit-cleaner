#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文件名规范化工具
按百度文库规则重命名PPT文件
作者：WorkBuddy AI Assistant
日期：2026-05-05
"""

import os
import re
import json
from pathlib import Path
from datetime import datetime
from pptx import Presentation


def load_rules(rules_file):
    """加载百度文库规则配置"""
    try:
        with open(rules_file, 'r', encoding='utf-8') as f:
            rules = json.load(f)
        return rules
    except FileNotFoundError:
        print(f"[WARNING] 规则配置文件不存在：{rules_file}")
        return {}


def get_ppt_info(ppt_path):
    """获取PPT信息"""
    try:
        prs = Presentation(ppt_path)
        total_slides = len(prs.slides)
        
        # 获取标题
        title = ""
        if prs.slides and prs.slides[0].shapes.title:
            title = prs.slides[0].shapes.title.text
        
        return {
            'title': title,
            'slides': total_slides,
            'year': datetime.now().year
        }
    except Exception as e:
        print(f"[ERROR] 读取PPT失败：{e}")
        return None


def generate_baidu_wenku_filename(title, slides, year, domain="通用"):
    """按百度文库规则生成文件名"""
    # 清理标题中的非法字符
    clean_title = re.sub(r'[\\/*?:"<>|]', '', title)
    
    # 简化标题（取前20个字符）
    content = clean_title[:20] if clean_title else "未命名文档"
    
    # 判断文档类型
    doc_type = "PPT"
    keywords = {
        '方案': '方案',
        '规范': '规范',
        '标准': '标准',
        '指南': '指南',
        '流程': '流程',
        '技术': '技术',
        '施工': '施工',
        '教程': '教程',
        '培训': '培训',
        '报告': '报告',
        '总结': '总结',
        '管理': '管理'
    }
    
    for keyword, doc_type in keywords.items():
        if keyword in title:
            break
    
    # 生成新文件名
    new_filename = f"{domain}_{content}_{doc_type}_{slides}页_{year}.pptx"
    
    # 再次清理非法字符
    new_filename = re.sub(r'[\\/*?:"<>|]', '', new_filename)
    
    return new_filename


def rename_ppt(ppt_path, output_dir=None, rule='baidu_wenku'):
    """重命名PPT文件"""
    info = get_ppt_info(ppt_path)
    if not info:
        return None
    
    if rule == 'baidu_wenku':
        new_filename = generate_baidu_wenku_filename(
            info['title'],
            info['slides'],
            info['year']
        )
    else:
        new_filename = f"{info['title']}_{info['slides']}页.pptx"
    
    # 确定输出路径
    if output_dir:
        output_path = Path(output_dir) / new_filename
    else:
        output_path = Path(ppt_path).parent / new_filename
    
    # 处理文件名冲突
    counter = 1
    original_output_path = output_path
    while output_path.exists():
        stem = Path(new_filename).stem
        suffix = Path(new_filename).suffix
        output_path = output_path.parent / f"{stem}_{counter}{suffix}"
        counter += 1
    
    # 重命名文件
    try:
        Path(ppt_path).rename(output_path)
        print(f"[SUCCESS] 重命名成功：{Path(ppt_path).name} -> {output_path.name}")
        return str(output_path)
    except Exception as e:
        print(f"[ERROR] 重命名失败：{e}")
        return None


def batch_rename(input_dir, output_dir=None, rule='baidu_wenku'):
    """批量重命名文件夹中的PPT文件"""
    input_path = Path(input_dir)
    
    if not input_path.exists():
        print(f"[ERROR] 输入目录不存在：{input_dir}")
        return
    
    # 创建输出目录
    if output_dir:
        Path(output_dir).mkdir(parents=True, exist_ok=True)
    
    # 获取所有PPT文件
    ppt_files = list(input_path.glob("*.pptx"))
    print(f"\n找到 {len(ppt_files)} 个PPT文件")
    
    success_count = 0
    fail_count = 0
    
    for i, ppt_file in enumerate(ppt_files, 1):
        print(f"\n[{i}/{len(ppt_files)}] 处理：{ppt_file.name}")
        
        # 如果有输出目录，先复制文件
        if output_dir:
            import shutil
            output_file = Path(output_dir) / ppt_file.name
            shutil.copy2(ppt_file, output_file)
            result = rename_ppt(output_file, None, rule)
        else:
            result = rename_ppt(ppt_file, None, rule)
        
        if result:
            success_count += 1
        else:
            fail_count += 1
    
    print(f"\n{'='*50}")
    print(f"批量重命名完成！")
    print(f"成功：{success_count} 个")
    print(f"失败：{fail_count} 个")
    print(f"{'='*50}")


def main():
    import argparse
    
    parser = argparse.ArgumentParser(description='文件名规范化工具')
    parser.add_argument('--input', required=True, help='输入PPT文件或文件夹路径')
    parser.add_argument('--output', help='输出文件夹路径')
    parser.add_argument('--rule', default='baidu_wenku', choices=['baidu_wenku', 'simple'], 
                        help='命名规则：baidu_wenku(百度文库规则) 或 simple(简单规则)')
    
    args = parser.parse_args()
    
    input_path = Path(args.input)
    
    if input_path.is_file() and input_path.suffix.lower() == '.pptx':
        # 处理单个文件
        print(f"\n{'='*50}")
        print(f"重命名单个PPT文件：{input_path}")
        print(f"{'='*50}")
        rename_ppt(str(input_path), args.output, args.rule)
    
    elif input_path.is_dir():
        # 处理文件夹
        print(f"\n{'='*50}")
        print(f"批量重命名文件夹：{input_path}")
        print(f"{'='*50}")
        batch_rename(str(input_path), args.output, args.rule)
    
    else:
        print(f"[ERROR] 输入路径不存在或不是PPT文件：{input_path}")


if __name__ == "__main__":
    main()
