"""
数据持久化模块
职责：Excel 读写、去重合并、文件夹历史、扫描缓存、配置加载
"""
import json
import os
import re
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Side

# ─── 文件路径常量 ───────────────────────────────────────
BASE_DIR = Path(__file__).parent.parent
XLSX_PATH = BASE_DIR / "硬件选型资料库.xlsx"
CONFIG_PATH = BASE_DIR / "qa_config_qwen.json"
HISTORY_PATH = BASE_DIR / "_folder_history.json"
SCANNED_CACHE_PATH = BASE_DIR / "_scanned_files.json"
DEAD_MODELS_PATH = BASE_DIR / "_dead_models.json"

XLSX_HEADERS = [
    "设备类别", "型号", "厂商", "关键参数摘要", "接口/协议",
    "国产/进口", "参考单价", "报价日期", "货期", "来源链接",
    "本地文件路径", "用过的项目", "备注", "更新日期"
]

# 合并更新时比较的字段索引（0-based），用于判定哪条记录信息更丰富
COMPARE_FIELDS = [3, 4, 6, 7, 8, 12]  # 关键参数摘要, 接口/协议, 参考单价, 报价日期, 货期, 备注


# ─── Excel 初始化 ───────────────────────────────────────
def ensure_xlsx():
    """确保 xlsx 存在且有标题行"""
    try:
        if XLSX_PATH.exists():
            wb = openpyxl.load_workbook(XLSX_PATH)
            if '选型资料库' in wb.sheetnames:
                return wb
            ws = wb.active
            ws.title = '选型资料库'
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = '选型资料库'
    except PermissionError:
        print("[错误] 无法读取 xlsx 文件，请先关闭 Excel 中的硬件选型资料库")
        raise

    ws = wb['选型资料库']
    for c, h in enumerate(XLSX_HEADERS, 1):
        ws.cell(row=1, column=c, value=h)
    wb.save(XLSX_PATH)
    return wb


def normalize_key(model, vendor):
    """归一化唯一键：型号+厂商（去除空格、括号内容、单位符号）"""
    m = re.sub(r'\s+', '', str(model or '')).lower()
    v = re.sub(r'\s+', '', str(vendor or '')).lower()
    for s in ['(', ')', '（', '）', '约', '元', '块', '台', '套', '个', '根', '条']:
        m = m.replace(s, '')
    v = re.sub(r'[（(][^)）]*[)）]', '', v)
    for s in ['(', ')', '（', '）']:
        v = v.replace(s, '')
    v = re.sub(r'[^\w\s\u4e00-\u9fff]', '', v)
    return f"{m}|{v}"


def merge_to_xlsx(wb, records):
    """去重合并记录到 xlsx"""
    import re  # for normalize_key
    ws = wb['选型资料库']
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    existing = {}
    for r in range(2, ws.max_row + 1):
        model = ws.cell(row=r, column=2).value or ''
        vendor = ws.cell(row=r, column=3).value or ''
        key = normalize_key(model, vendor)
        existing[key] = r

    stats = {'new': 0, 'update': 0, 'skip': 0}

    for rec in records:
        if not isinstance(rec, (list, tuple)) or len(rec) < 3:
            stats['skip'] += 1
            continue

        rec = list(rec)
        while len(rec) < 14:
            rec.append('')
        rec[13] = datetime.now().strftime('%Y-%m-%d')

        model = str(rec[1] or '')
        vendor = str(rec[2] or '')
        key = normalize_key(model, vendor)

        if key in existing:
            row = existing[key]
            old_score = 0
            for col in COMPARE_FIELDS:
                cell_val = ws.cell(row=row, column=col + 1).value
                if cell_val and str(cell_val).strip():
                    old_score += 1
            new_score = 0
            for col in COMPARE_FIELDS:
                cell_val = rec[col] if col < len(rec) else ''
                if cell_val and str(cell_val).strip():
                    new_score += 1
            if new_score > old_score:
                for c, val in enumerate(rec, 1):
                    ws.cell(row=row, column=c, value=val).border = thin_border
                stats['update'] += 1
            else:
                stats['skip'] += 1
        else:
            row = ws.max_row + 1
            for c, val in enumerate(rec, 1):
                cell = ws.cell(row=row, column=c, value=val)
                cell.border = thin_border
                if val:
                    cell.alignment = Alignment(wrap_text=True, vertical='center')
            existing[key] = row
            stats['new'] += 1

    if ws.max_row > 1:
        ws.auto_filter.ref = f'A1:N{ws.max_row}'

    wb.save(XLSX_PATH)
    return stats


def _save_incremental(records_batch, project_name):
    """增量保存一批记录到 xlsx，返回本次的统计"""
    if not records_batch:
        return {'new': 0, 'update': 0, 'skip': 0}
    for r in records_batch:
        if len(r) >= 12:
            r[11] = project_name
    wb = ensure_xlsx()
    return merge_to_xlsx(wb, records_batch)


# ─── 文件夹历史记录 ─────────────────────────────────
def load_folder_history():
    """加载已处理过的文件夹历史记录"""
    if not HISTORY_PATH.exists():
        return []
    try:
        with open(HISTORY_PATH, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data.get('paths', [])
    except (json.JSONDecodeError, Exception):
        return []


def save_folder_history(folder_path):
    """将当前文件夹路径保存到历史记录（去重）"""
    history = load_folder_history()
    norm = os.path.normpath(os.path.abspath(folder_path))
    norm_lower = norm.lower()
    history = [p for p in history if os.path.normpath(os.path.abspath(p)).lower() != norm_lower]
    history.insert(0, norm)
    history = history[:20]
    try:
        with open(HISTORY_PATH, 'w', encoding='utf-8') as f:
            json.dump({'paths': history, 'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S')},
                      f, ensure_ascii=False, indent=2)
    except Exception as e:
        import logging
        logging.getLogger(__name__).info(f"保存文件夹历史失败: {e}")


def display_folder_history():
    """显示已处理过的文件夹历史，返回历史列表"""
    history = load_folder_history()
    if not history:
        return history
    print(f"\n  [历史记录] 已搜集过的文件夹（{len(history)} 条）:")
    for i, p in enumerate(history, 1):
        print(f"    {i}. {p}")
    print("  (输入序号可快速填入，或直接输入新路径)")
    return history


# ─── 已扫描文件缓存 ─────────────────────────────────
def load_scanned_cache():
    """加载已扫描文件缓存"""
    if not SCANNED_CACHE_PATH.exists():
        return {}
    try:
        with open(SCANNED_CACHE_PATH, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data.get('files', {})
    except (json.JSONDecodeError, Exception):
        return {}


def save_scanned_cache(cache):
    """保存已扫描文件缓存"""
    try:
        with open(SCANNED_CACHE_PATH, 'w', encoding='utf-8') as f:
            json.dump({'files': cache,
                       'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S')},
                      f, ensure_ascii=False, indent=2)
    except Exception as e:
        import logging
        logging.getLogger(__name__).info(f"保存扫描缓存失败: {e}")


def _file_cache_key(filepath):
    """归一化文件路径作为缓存 key（Windows 忽略大小写）"""
    return os.path.normpath(os.path.abspath(str(filepath))).lower()


def is_file_scanned(cache, filepath):
    """检查文件是否已成功扫描且文件未变更"""
    key = _file_cache_key(filepath)
    entry = cache.get(key)
    if not entry:
        return False
    if entry.get('result') not in ('ok', 'ok_records', 'ok_empty'):
        return False
    try:
        current_mtime = os.path.getmtime(filepath)
        cached_mtime = entry.get('mtime', 0)
        if abs(current_mtime - cached_mtime) > 1:
            return False
    except OSError:
        return False
    return True


def mark_file_scanned(cache, filepath, records_count=0, result='ok'):
    """标记文件为已扫描"""
    key = _file_cache_key(filepath)
    try:
        mtime = os.path.getmtime(filepath)
    except OSError:
        mtime = 0
    cache[key] = {
        'mtime': mtime,
        'scanned_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'records_count': records_count,
        'result': result,
    }


# ─── 模型黑名单持久化 ────────────────────────────────
def load_dead_models():
    """加载持久化的模型黑名单"""
    if not DEAD_MODELS_PATH.exists():
        return set()
    try:
        with open(DEAD_MODELS_PATH, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return set(data.get('dead_models', []))
    except (json.JSONDecodeError, Exception):
        return set()


def save_dead_models(dead_set):
    """持久化保存模型黑名单"""
    try:
        with open(DEAD_MODELS_PATH, 'w', encoding='utf-8') as f:
            json.dump({'dead_models': sorted(dead_set),
                       'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S')},
                      f, ensure_ascii=False, indent=2)
    except Exception as e:
        import logging
        logging.getLogger(__name__).info(f"保存模型黑名单失败: {e}")


# ─── 路径导入 ───────────────────────────────────────────
def import_paths_from_xlsx():
    """从 硬件选型资料库.xlsx 中提取历史文件路径，填充到 _folder_history.json"""
    if not XLSX_PATH.exists():
        return
    try:
        wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
        ws = wb.active
    except Exception as e:
        import logging
        logging.getLogger(__name__).info(f"读取 xlsx 失败: {e}")
        return

    dir_set = set()
    project_set = set()

    for r in range(2, ws.max_row + 1):
        fp = ws.cell(r, 11).value
        pn = ws.cell(r, 12).value
        if fp:
            fp = str(fp).strip()
            parent = os.path.dirname(fp)
            if parent:
                dir_set.add(parent)
        if pn:
            pn = str(pn).strip()
            if pn and pn != '0':
                project_set.add(pn)

    wb.close()

    new_entries = []
    for p in project_set:
        new_entries.append(p)
    for d in dir_set:
        new_entries.append(d)

    if not new_entries:
        return

    history = load_folder_history()
    existing_norm = {os.path.normpath(p).lower() for p in history}
    added = 0
    for entry in new_entries:
        norm = os.path.normpath(entry).lower()
        if norm not in existing_norm:
            history.append(entry)
            existing_norm.add(norm)
            added += 1

    if added > 0:
        try:
            with open(HISTORY_PATH, 'w', encoding='utf-8') as f:
                json.dump({'paths': history,
                           'last_updated': datetime.now().strftime('%Y-%m-%d %H:%M:%S')},
                          f, ensure_ascii=False, indent=2)
            print(f"  [INFO] 从资料库导入 {added} 条历史路径（共 {len(history)} 条）")
        except Exception as e:
            import logging
            logging.getLogger(__name__).info(f"保存导入的历史失败: {e}")
