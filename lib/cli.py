"""
命令行交互与主流程模块
职责：用户交互、文件扫描、流程编排、报告输出
"""
import sys
import time
from pathlib import Path

from .extractors import normalize_match_text, ExtractResult, SUPPORTED_EXTS, SKIP_EXTS, SKIP_PREFIXES, MAX_FILE_SIZE
from .llm_client import process_single_file
from .repository import (
    _save_incremental, load_scanned_cache, save_scanned_cache,
    is_file_scanned, mark_file_scanned, load_folder_history, save_folder_history,
    display_folder_history, import_paths_from_xlsx, XLSX_PATH
)

# 日志（复用主模块的 logger）
import logging
logger = logging.getLogger(__name__)


# ─── 配置加载 ───────────────────────────────────────────
def load_config():
    """加载 qa_config_qwen.json 配置，环境变量优先"""
    from .repository import CONFIG_PATH
    import json, os

    if not CONFIG_PATH.exists():
        print(f"[错误] 配置文件不存在: {CONFIG_PATH}")
        print("请确保 qa_config_qwen.json 存在并包含有效的 API Key")
        sys.exit(1)
    with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
        cfg = json.load(f)
    env_key = os.environ.get('QWEN_API_KEY')
    if env_key:
        cfg['qwen_api_key'] = env_key
    if not cfg.get('qwen_api_key') or cfg['qwen_api_key'] == 'sk-xxx':
        print("[错误] API Key 无效，请在 qa_config_qwen.json 或环境变量 QWEN_API_KEY 中设置")
        sys.exit(1)
    if 'models' not in cfg:
        cfg['models'] = [cfg.get('model', 'qwen-max')]
    elif isinstance(cfg['models'], str):
        cfg['models'] = [cfg['models']]
    return cfg


# ─── 文件扫描 ───────────────────────────────────────────
def scan_folder(folder_path, keywords=None):
    """扫描文件夹，返回 (focus_files, normal_files) 两个列表"""
    folder = Path(folder_path)
    if not folder.exists():
        print(f"[错误] 文件夹不存在: {folder_path}")
        return [], []

    keyword_set = set()
    if keywords:
        keyword_set = {normalize_match_text(k) for k in keywords.split(',') if k.strip()}

    focus_files = []
    normal_files = []
    skipped_count = 0

    for fpath in folder.rglob('*'):
        if fpath.is_dir():
            continue
        if any(str(fpath.name).startswith(p) for p in SKIP_PREFIXES):
            continue
        ext = fpath.suffix.lower()
        if ext in SKIP_EXTS:
            skipped_count += 1
            continue
        if ext not in SUPPORTED_EXTS:
            continue
        if ext not in ('.pdf', '.docx', '.doc') and fpath.stat().st_size > MAX_FILE_SIZE:
            print(f"  [跳过] 文件过大: {fpath.name} ({fpath.stat().st_size / 1024 / 1024:.1f}MB)")
            continue

        normalized_name = normalize_match_text(fpath.name)
        if keyword_set and any(kw in normalized_name for kw in keyword_set):
            focus_files.append(fpath)
        else:
            normal_files.append(fpath)

    focus_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    normal_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)

    total = len(focus_files) + len(normal_files)
    print(f"\n  找到 {total} 个可读文件", end='')
    if skipped_count:
        print(f"（已过滤 {skipped_count} 个图片/压缩包等）", end='')
    print()
    if focus_files:
        print(f"  [重点] 文件 {len(focus_files)} 个: {', '.join(p.name for p in focus_files)}")
    return focus_files, normal_files


# ─── 文件处理（含缓存检查）────────────────────────────
def _process_one_file(fpath, is_focus, config, folder, force_reload, scanned_cache, stats, all_records):
    """处理单个文件，含缓存检查，返回 (records, err)"""
    if not force_reload and is_file_scanned(scanned_cache, fpath):
        print(f"  >> {fpath.name} [SKIP 已扫描]")
        stats['skip'] += 1
        return [], None

    records, err, ext_result = process_single_file(config, fpath, is_focus=is_focus)
    if err:
        if not ext_result.ok:
            print(f"     -> 提取失败: {ext_result.error}")
            mark_file_scanned(scanned_cache, fpath, 0, result='extract_fail')
            save_scanned_cache(scanned_cache)
            return records, err
        return records, err

    if records:
        batch_stat = _save_incremental(records, str(Path(folder).name))
        for k in stats:
            stats[k] += batch_stat.get(k, 0)
        all_records.extend(records)

    result_tag = 'ok_records' if records else 'ok_empty'
    mark_file_scanned(scanned_cache, fpath, len(records), result=result_tag)
    save_scanned_cache(scanned_cache)
    return records, err


# ─── 报告输出 ───────────────────────────────────────────
def print_report(stats, failed_files, elapsed):
    """输出处理报告"""
    print()
    print("=" * 50)
    print("  处理完成！")
    print("=" * 50)
    print(f"  [OK] 新增: {stats['new']} 条记录")
    print(f"  [UP] 更新: {stats['update']} 条记录")
    print(f"  [--] 跳过: {stats['skip']} 条（已存在或无变化）")
    print(f"  [DB] 处理后总行数: 请查看 xlsx")
    print(f"  [TIME] 耗时: {elapsed:.1f} 秒")
    if failed_files:
        print(f"\n  [ERR] 以下文件读取失败:")
        for f in failed_files:
            print(f"     - {f}")
    print(f"\n  数据库文件: {XLSX_PATH}")


# ─── 主流程 ─────────────────────────────────────────────
def main():
    logger.info("main() started")
    print("=" * 50, flush=True)
    print("  硬件选型资料自动搜集工具 v0.1", flush=True)
    print("=" * 50, flush=True)

    # 1. 加载配置
    print("\n[1/5] 加载配置...")
    config = load_config()
    print(f"  模型列表: {', '.join(config.get('models', ['qwen-max']))}")
    print(f"  端点: {config.get('base_url', '')}")

    # 2. 获取用户输入
    print("\n[2/5] 用户输入...")
    if len(sys.argv) >= 3 and sys.argv[1].strip():
        folder = sys.argv[1]
        keywords = sys.argv[2]
    elif len(sys.argv) == 2 and sys.argv[1].strip():
        folder = sys.argv[1]
        keywords = input("  Enter keywords to focus (comma-separated, or Enter to skip): ").strip()
    else:
        import_paths_from_xlsx()
        history = display_folder_history()
        folder = input("\n  Enter folder path: ").strip()
        if folder.isdigit() and history:
            idx = int(folder) - 1
            if 0 <= idx < len(history):
                folder = history[idx]
                print(f"  -> 已选择: {folder}")
            else:
                print(f"  [WARN] 序号 {folder} 超出范围，请重新输入路径")
                folder = input("  Enter folder path: ").strip()
        keywords = input("  Enter keywords to focus (comma-separated, or Enter to skip): ").strip()

    if not folder:
        print("  [ERROR] Folder path is required.")
        return

    # 3. 扫描文件
    print("\n[3/5] 扫描文件...")
    focus_files, normal_files = scan_folder(folder, keywords)
    all_files = focus_files + normal_files
    if not all_files:
        print("  没有找到可处理的文件。")
        return

    # 4. 逐文件提取并调用 LLM
    print("\n[4/5] 逐文件分析...")
    t0 = time.time()
    all_records = []
    failed_files = []
    stats = {'new': 0, 'update': 0, 'skip': 0}
    scanned_cache = load_scanned_cache()

    force_reload = '--force' in sys.argv
    if not force_reload and scanned_cache:
        try:
            ans = input("  [HINT] 检测到扫描缓存，跳过已扫描文件？(Y/n): ").strip().lower()
            if ans == 'n':
                force_reload = True
        except (EOFError, KeyboardInterrupt):
            pass

    # --- 阶段A：处理重点关注文件 ---
    if focus_files:
        print(f"\n  === 阶段A: 分析 {len(focus_files)} 个重点关注文件 ===")
        for fpath in focus_files:
            records, err = _process_one_file(fpath, True, config, folder, force_reload, scanned_cache, stats, all_records)
            if err:
                failed_files.append(str(fpath))

    # --- 阶段B：征求用户意见 ---
    scan_other = False
    refocus_keywords = None
    if focus_files and not all_records:
        print(f"\n  [HINT] No hardware found in focus files.")
        try:
            answer = input("  (1) Enter new keywords to retry  (2) Press Enter to scan all  (3) 'n' to skip: ").strip()
            if answer.lower() == 'n':
                scan_other = False
            elif answer:
                refocus_keywords = answer
                scan_other = True
            else:
                scan_other = True
        except (EOFError, KeyboardInterrupt):
            scan_other = False
    elif not focus_files:
        scan_other = True
    elif all_records:
        print(f"\n  [HINT] Found {len(all_records)} records from focus files.")
        try:
            answer = input("  (1) Enter new keywords to add  (2) Press Enter to scan all remaining  (3) 'n' to stop: ").strip()
            if answer.lower() == 'n':
                scan_other = False
            elif answer:
                refocus_keywords = answer
                scan_other = True
            else:
                scan_other = True
        except (EOFError, KeyboardInterrupt):
            scan_other = False

    # 新关键词重新匹配
    if refocus_keywords and scan_other and normal_files:
        kw_set = {normalize_match_text(k) for k in refocus_keywords.split(',') if k.strip()}
        refocus = []
        remaining = []
        for f in normal_files:
            if any(kw in normalize_match_text(f.name) for kw in kw_set):
                refocus.append(f)
            else:
                remaining.append(f)
        if refocus:
            print(f"\n  >>> Re-scanning {len(refocus)} files matching new keywords...")
            for fpath in refocus:
                records, err = _process_one_file(fpath, True, config, folder, force_reload, scanned_cache, stats, all_records)
                if err:
                    failed_files.append(str(fpath))
            normal_files = remaining

    # --- 阶段C：处理其余文件 ---
    if scan_other and normal_files:
        print(f"\n  === 阶段C: 分析 {len(normal_files)} 个其余文件 ===")
        for fpath in normal_files:
            records, err = _process_one_file(fpath, False, config, folder, force_reload, scanned_cache, stats, all_records)
            if err:
                failed_files.append(str(fpath))

    save_scanned_cache(scanned_cache)

    # 5. 汇总报告
    elapsed = time.time() - t0
    print_report(stats if all_records else {'new': 0, 'update': 0, 'skip': 0},
                 failed_files, elapsed)

    try:
        save_folder_history(folder)
        logger.info(f"文件夹已记录到历史: {folder}")
    except Exception as e:
        logger.info(f"保存历史失败: {e}")

    logger.info("main() completed")
