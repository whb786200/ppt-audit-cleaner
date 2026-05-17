# -*- coding: utf-8 -*-
"""百度文库规则重命名工具"""
import os
import sys
import re
import shutil
from pathlib import Path
from datetime import datetime

# 设置UTF-8
sys.stdout.reconfigure(encoding='utf-8')

def smart_extract_title(prs):
    """智能提取PPT标题"""
    title = ''
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, 'text') and shape.text:
                text = shape.text.strip()
                if any(kw in text for kw in ['建筑', '装饰', '装修', '工程', '技术', '标准', '方案', '规范', '培训', '管理']):
                    if len(text) > 10 and len(text) < 100:
                        title = text.replace('\n', '')
                        break
        if title:
            break
    return title or '未命名文档'

def main():
    ppt_path = r'C:\Users\19586\Desktop\PPT美化处理\建筑装饰装修工程施工技术标准培训宣贯.pptx'
    output_dir = r'C:\Users\19586\Desktop\PPT美化处理\已审核'

    Path(output_dir).mkdir(exist_ok=True)

    # 读取PPT
    from pptx import Presentation
    prs = Presentation(ppt_path)
    slide_count = len(prs.slides)

    # 提取标题
    title = smart_extract_title(prs)
    print('提取标题:', title)
    print('页数:', slide_count)

    # 生成百度文库规范文件名
    year = datetime.now().year
    content = title[:20]
    doc_type = '标准' if '标准' in title else '培训'

    new_filename = '建筑工程_%s_%s_%d页_%d.pptx' % (content, doc_type, slide_count, year)
    new_filename = re.sub(r'[\\/:*?"<>|]', '', new_filename)

    print('新文件名:', new_filename)

    # 复制文件到输出目录
    output_path = Path(output_dir) / new_filename
    shutil.copy(ppt_path, output_path)
    print('已保存到:', output_path)

if __name__ == '__main__':
    main()