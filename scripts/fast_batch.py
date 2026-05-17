#!/usr/bin/env python3
"""快速PPT批量处理 v3 - 断点续传 + 多进程并行"""
import os, re, shutil, time, json
from pathlib import Path
from datetime import datetime
from concurrent.futures import ProcessPoolExecutor, as_completed

INPUT_DIR = r"F:\PPT待处理"
OUTPUT_DIR = r"F:\PPT已审核"
SENSITIVE_FILE = Path(__file__).parent.parent / "data" / "sensitive_words.txt"
LOG_FILE = Path(OUTPUT_DIR) / "audit_report.json"

def load_sensitive_words():
    words = []
    try:
        with open(SENSITIVE_FILE, 'r', encoding='utf-8') as f:
            words = [l.strip() for l in f if l.strip() and not l.startswith('#')]
    except: pass
    return words

def build_processed_map(out_dir):
    """构建已处理文件映射: (size, suffix) -> set of output filenames"""
    processed = {}
    for f in Path(out_dir).iterdir():
        if f.is_file():
            key = (f.stat().st_size, f.suffix.lower())
            if key not in processed:
                processed[key] = set()
            processed[key].add(f.name)
    return processed

def clean_str(s):
    s = re.sub(r'[\x00-\x1f]', '', s)
    s = re.sub(r'[\\/*?:"<>|\n\r\t]', '', s)
    return re.sub(r'\s+', '_', s.strip())

def extract_topic(filename):
    name = Path(filename).stem
    name = re.sub(r'\.baiduyun\.p\.downloading.*$', '', name, flags=re.I)
    name = re.sub(r'^\d{4}[-_年]?\d{2}[-_月]?\d{2}[-_日]?[-_]*', '', name)
    name = re.sub(r'[（(]?\d+\s*页[）)]?', '', name)
    name = re.sub(r'_\d+\s*页', '', name)
    name = re.sub(r'\d+\s*[pP](?!\w)', '', name)
    name = re.sub(r'【[^】]*】', '', name)
    name = re.sub(r'\[[^\]]*\]', '', name)
    name = re.sub(r'^附件\d+[._]', '', name)
    name = re.sub(r'^附件\d+\s*', '', name)
    name = re.sub(r'^\d+[.\-]\s*', '', name)
    name = re.sub(r'[A-Z]$', '', name.strip())
    name = re.sub(r'[-_]+', ' ', name)
    name = re.sub(r'\s+', ' ', name).strip()
    return name[:25] if name else ""

def detect_doc_type(text):
    for dt, kws in [
        ("方案", ["方案","施工组织设计","专项方案","专项策划"]),
        ("规范", ["规范","标准","规程","规定"]),
        ("教程", ["教程","培训","课件","学习","入门"]),
        ("报告", ["报告","汇报","述职","总结","分析"]),
        ("细则", ["细则","监理细则","实施细则"]),
        ("规划", ["规划","监理规划"]),
        ("指南", ["指南","手册","指引","交底"]),
    ]:
        if any(kw in text for kw in kws): return dt
    return "PPT"

def process_one(args):
    """处理单个文件"""
    src_path, sensitive_words, out_dir = args
    src = Path(src_path)
    suffix = src.suffix.lower()
    year = datetime.now().year

    try:
        if suffix == '.pptx':
            from pptx import Presentation
            prs = Presentation(str(src))
            total = len(prs.slides)

            # 标题
            title = ""
            if prs.slides and prs.slides[0].shapes.title:
                t = prs.slides[0].shapes.title.text or ""
                title = re.sub(r'[\x00-\x1f]', '', t).strip()

            all_text = title
            found_any = []
            has_sensitive = False

            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text:
                        txt = shape.text
                        all_text += txt
                        for w in sensitive_words:
                            if w in txt:
                                if w not in found_any:
                                    found_any.append(w)
                                shape.text = txt.replace(w, "***")
                                has_sensitive = True
                try:
                    if slide.notes_slide:
                        notes = slide.notes_slide.notes_text_frame.text
                        for w in sensitive_words:
                            if w in notes and w not in found_any:
                                found_any.append(w)
                except: pass

            doc_type = detect_doc_type(all_text)
            topic = title[:25] if title else extract_topic(src.name)
            if not topic: topic = "未命名文档"

            new_base = clean_str(f"{topic}_{doc_type}_{total}页_{year}")
            dst = Path(out_dir) / (new_base + suffix)
            c = 1
            while dst.exists():
                dst = Path(out_dir) / (f"{new_base}_{c}" + suffix)
                c += 1

            if has_sensitive:
                prs.save(str(dst))
                return (src.name, "CLEANED", dst.name, found_any, total)
            else:
                shutil.copy2(str(src), str(dst))
                return (src.name, "PASS", dst.name, [], total)

        elif suffix == '.ppt':
            topic = extract_topic(src.name)
            if not topic: topic = "未命名文档"
            new_base = clean_str(f"{topic}_PPT_N页_{year}")
            dst = Path(out_dir) / (new_base + suffix)
            c = 1
            while dst.exists():
                dst = Path(out_dir) / (f"{new_base}_{c}" + suffix)
                c += 1
            shutil.copy2(str(src), str(dst))
            return (src.name, "COPY", dst.name, [], None)
        else:
            return (src.name, "SKIP", "", [], None)
    except Exception as e:
        return (src.name, "ERROR", "", [], str(e))

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    sensitive_words = load_sensitive_words()

    # 构建已处理文件映射（断点续传）
    print("构建已处理文件索引...")
    processed_map = build_processed_map(OUTPUT_DIR)

    # 收集待处理文件
    all_files = []
    skipped = 0
    for f in Path(INPUT_DIR).iterdir():
        if f.suffix.lower() not in ('.pptx', '.ppt') or not f.is_file():
            continue
        if '.downloading' in f.name.lower():
            continue
        # 断点续传：按文件大小匹配
        key = (f.stat().st_size, f.suffix.lower())
        if key in processed_map:
            skipped += 1
            continue
        all_files.append(str(f))

    total_input = len(all_files) + skipped
    print(f"总文件: {total_input} | 已处理(跳过): {skipped} | 待处理: {len(all_files)}")
    print(f"敏感词库: {len(sensitive_words)} 个词")
    print(f"使用 6 进程并行处理...")
    print("=" * 60)

    if not all_files:
        print("所有文件已处理完成！")
        return

    t0 = time.time()
    stats = {"CLEANED": 0, "PASS": 0, "COPY": 0, "ERROR": 0, "SKIP": 0}
    all_results = []

    tasks = [(f, sensitive_words, OUTPUT_DIR) for f in all_files]

    with ProcessPoolExecutor(max_workers=6) as pool:
        futures = {pool.submit(process_one, t): t for t in tasks}
        done_count = 0
        for fut in as_completed(futures):
            done_count += 1
            src, status, dst, words, pages = fut.result()
            stats[status] = stats.get(status, 0) + 1
            all_results.append({
                "src": src, "status": status, "dst": dst,
                "words": words, "pages": pages
            })

            if status == "CLEANED":
                print(f"[{done_count}/{len(all_files)}] CLEANED {dst} (敏感词:{words})")
            elif status == "PASS":
                print(f"[{done_count}/{len(all_files)}] PASS   {dst}")
            elif status == "ERROR":
                print(f"[{done_count}/{len(all_files)}] ERROR  {src}: {dst}")
            else:
                print(f"[{done_count}/{len(all_files)}] {status}    {src}")

    elapsed = time.time() - t0

    # 保存报告
    report = {
        "timestamp": datetime.now().isoformat(),
        "elapsed_seconds": round(elapsed, 1),
        "total_input": total_input,
        "already_done": skipped,
        "this_run": len(all_files),
        "statistics": stats,
        "files": all_results
    }
    with open(LOG_FILE, 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print("=" * 60)
    print(f"本轮处理完成！耗时 {elapsed:.1f}s")
    print(f"  通过: {stats['PASS']} | 已清洗: {stats['CLEANED']} | 旧格式: {stats['COPY']} | 失败: {stats['ERROR']}")
    total_done = skipped + stats.get("PASS",0) + stats.get("CLEANED",0) + stats.get("COPY",0)
    print(f"  累计完成: {total_done}/{total_input}")

if __name__ == "__main__":
    main()
