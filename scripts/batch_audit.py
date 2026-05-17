#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT批量审核脚本
功能：批量审核PPT文件，计算百度文库通过率
日期：2026-05-05
"""

from pptx import Presentation
from pathlib import Path
import json
import sys

def audit_ppt(ppt_file, rules):
    """审核单个PPT文件"""
    result = {
        'filename': ppt_file.name,
        'size_mb': round(ppt_file.stat().st_size / 1024 / 1024, 2),
        'issues': [],
        'score': 0,
        'will_pass': False
    }

    score = 0
    total_checks = 6

    try:
        # 1. 文件大小检查
        size_mb = ppt_file.stat().st_size / 1024 / 1024
        if 0.1 <= size_mb <= 50:
            score += 1
            result['issues'].append('文件大小正常(%.2fMB)' % size_mb)
        else:
            result['issues'].append('文件大小异常(%.2fMB)' % size_mb)

        # 2. 读取PPT
        prs = Presentation(str(ppt_file))
        slide_count = len(prs.slides)

        # 3. 页数检查
        if 10 <= slide_count <= 100:
            score += 1
            result['issues'].append('页数符合要求(%d页)' % slide_count)
        else:
            result['issues'].append('页数需优化(当前%d页)' % slide_count)

        # 4. 标题检查
        title = ''
        if prs.slides and prs.slides[0].shapes.title:
            try:
                title = prs.slides[0].shapes.title.text or ''
            except:
                title = ''

        if len(title) >= rules['title_min_len']:
            score += 1
            result['issues'].append('标题长度合格(%d字)' % len(title))
        else:
            result['issues'].append('标题过短(当前%d字)' % len(title))

        # 5. 关键词检查
        has_keyword = any(kw in ppt_file.stem for kw in rules['required_keywords'])
        if has_keyword:
            score += 1
            result['issues'].append('含专业关键词')
        else:
            result['issues'].append('缺少专业关键词')

        # 6. 内容质量检查
        fail_pages = 0
        for i, slide in enumerate(prs.slides, 1):
            lines = 0
            for shape in slide.shapes:
                if hasattr(shape, 'text') and shape.text and shape != slide.shapes.title:
                    lines += len([t for t in shape.text.split('\n') if t.strip()])
            if lines < rules['min_lines_per_slide']:
                fail_pages += 1

        fail_rate = fail_pages / slide_count * 100 if slide_count > 0 else 100
        if fail_rate <= 10:  # 允许10%以内的页数不达标
            score += 1
            result['issues'].append('内容质量合格(问题页%d/%d)' % (fail_pages, slide_count))
        else:
            result['issues'].append('内容质量需优化(问题页%d/%d)' % (fail_pages, slide_count))

        # 7. 文件名规范检查
        if len(ppt_file.stem) >= 10 and any(c in ppt_file.stem for c in '_-'):
            score += 1
            result['issues'].append('文件名规范')
        else:
            result['issues'].append('文件名不规范')

        result['score'] = score
        result['total_checks'] = total_checks
        result['pass_rate'] = round(score / total_checks * 100, 1)
        result['will_pass'] = score >= 5  # 6项中通过5项即认为能通过

    except Exception as e:
        result['issues'].append('处理错误: ' + str(e))
        result['score'] = 0
        result['total_checks'] = 6
        result['pass_rate'] = 0
        result['will_pass'] = False
        print('  [ERROR] ' + str(e))

    return result


def main():
    # 配置
    folder = Path(r'C:\Users\19586\Desktop\PPT美化处理')
    output_dir = folder / '审核报告'
    output_dir.mkdir(exist_ok=True)

    rules = {
        'title_min_len': 10,
        'title_max_len': 50,
        'min_slides': 10,
        'max_slides': 100,
        'min_lines_per_slide': 5,
        'required_keywords': ['方案', '标准', '规范', '指南', '流程', '技术', '施工', '培训', '管理']
    }

    all_results = []
    total_score = 0
    total_items = 0

    print('='*60)
    print('PPT批量审核报告')
    print('='*60)

    # 处理所有PPT文件
    for ppt_file in sorted(folder.glob('*.ppt*')):
        print()
        print('[处理] ' + ppt_file.name)

        result = audit_ppt(ppt_file, rules)
        all_results.append(result)

        total_score += result['score']
        total_items += result['total_checks']

        status = 'PASS' if result['will_pass'] else 'REVIEW'
        print('  [%s] 通过率: %.1f%% (%d/%d)' % (status, result['pass_rate'], result['score'], result['total_checks']))
        for issue in result['issues']:
            print('    - ' + issue)

    # 汇总
    print()
    print('='*60)
    print('汇总统计')
    print('='*60)

    pass_count = sum(1 for r in all_results if r['will_pass'])
    review_count = len(all_results) - pass_count

    for r in all_results:
        status = '[PASS]' if r['will_pass'] else '[REVIEW]'
        print('%s %s (%.1f%%)' % (status, r['filename'], r['pass_rate']))

    print()
    print('总计：%d 个文件' % len(all_results))
    print('预计通过：%d 个 (%.1f%%)' % (pass_count, pass_count/len(all_results)*100 if all_results else 0))
    print('需审核：%d 个 (%.1f%%)' % (review_count, review_count/len(all_results)*100 if all_results else 0))
    overall_rate = round(total_score / total_items * 100, 1) if total_items > 0 else 0
    print('综合通过率：%.1f%%' % overall_rate)

    # 保存报告
    report = {
        'summary': {
            'total_files': len(all_results),
            'pass_count': pass_count,
            'review_count': review_count,
            'overall_pass_rate': overall_rate
        },
        'files': all_results
    }

    report_file = output_dir / 'batch_audit_report.json'
    with open(report_file, 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print()
    print('[报告已保存] ' + str(report_file))

    # 生成需要处理的列表
    review_files = [r for r in all_results if not r['will_pass']]
    if review_files:
        review_list = output_dir / 'need_review.txt'
        with open(review_list, 'w', encoding='utf-8') as f:
            f.write('需要审核/优化的文件：\n')
            f.write('='*50 + '\n')
            for r in review_files:
                f.write('\n' + r['filename'] + '\n')
                for issue in r['issues']:
                    f.write('  - ' + issue + '\n')

        print('[需审核文件列表] ' + str(review_list))


if __name__ == '__main__':
    main()