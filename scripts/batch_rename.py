# -*- coding: utf-8 -*-
"""
批量重命名PPT文件 - 百度文库规则
"""
import os
import re
import shutil
from pathlib import Path
from datetime import datetime

def smart_extract_title(prs):
    """智能提取PPT标题"""
    title = ''
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, 'text') and shape.text:
                text = shape.text.strip()
                keywords = ['建筑', '装饰', '装修', '工程', '技术', '标准', '方案', '规范', '培训', '管理', '施工', '项目', '翻样', '钢筋']
                if any(kw in text for kw in keywords):
                    if 5 < len(text) < 100 and not text.isdigit():
                        title = text.replace('\n', ' ').replace('  ', ' ')
                        break
        if title:
            break
    return title if title else '未命名文档'

def main():
    input_dir = Path(r'C:\Users\19586\Desktop\PPT美化处理\已审核')
    output_dir = input_dir  # 直接在同目录重命名
    
    print('='*60)
    print('批量重命名 - 百度文库规则')
    print('='*60)
    
    for pptx in sorted(input_dir.glob('*.pptx')):
        print()
        print('[处理]', pptx.name)
        
        try:
            from pptx import Presentation
            prs = Presentation(str(pptx))
            slide_count = len(prs.slides)
            
            # 提取标题
            title = smart_extract_title(prs)
            print('  标题:', title[:50])
            print('  页数:', slide_count)
            
            # 判断专业领域和文档类型
            domain = '通用'
            doc_type = 'PPT'
            
            if any(kw in title for kw in ['建筑', '装饰', '装修', '施工', '钢筋', '翻样']):
                domain = '建筑工程'
            elif any(kw in title for kw in ['项目', '管理']):
                domain = '项目管理'
            
            if any(kw in title for kw in ['标准', '规范']):
                doc_type = '标准'
            elif any(kw in title for kw in ['培训', '讲义', '宣贯']):
                doc_type = '培训'
            elif any(kw in title for kw in ['方案']):
                doc_type = '方案'
            elif any(kw in title for kw in ['模板']):
                doc_type = '模板'
            
            # 生成新文件名
            year = datetime.now().year
            content = title[:18].strip()
            content = re.sub(r'[^\w\u4e00-\u9fa5]', '_', content)
            
            new_name = '%s_%s_%s_%d页_%d.pptx' % (domain, content, doc_type, slide_count, year)
            new_name = re.sub(r'_+', '_', new_name)
            new_name = re.sub(r'[\\/:*?\"<>|]', '', new_name)
            
            # 避免覆盖
            new_path = input_dir / new_name
            counter = 1
            while new_path.exists() and new_path != pptx:
                stem = new_path.stem
                new_name = '%s_%d.pptx' % (stem.rsplit('_', 1)[0], counter)
                new_path = input_dir / new_name
                counter += 1
            
            # 重命名
            if new_path != pptx:
                pptx.rename(new_path)
                print('  ->', new_name)
            else:
                print('  [无需重命名]')
                
        except Exception as e:
            print('  [错误]', str(e)[:50])

    print()
    print('='*60)
    print('批量重命名完成！')
    print('='*60)

if __name__ == '__main__':
    main()