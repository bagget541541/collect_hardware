"""
文档文本提取模块
职责：从各类文档中提取纯文本，按信息密度打分择优截断
"""
import os
import re
import unicodedata
from pathlib import Path

# ─── 提取相关常量 ───────────────────────────────────────
SUPPORTED_EXTS = {'.doc', '.docx', '.xlsx', '.md', '.txt', '.pdf'}
SKIP_EXTS = {'.svg', '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.ico', '.webp',
             '.zip', '.rar', '.7z', '.exe', '.dll', '.bin', '.iso',
             '.mp3', '.mp4', '.avi', '.wav', '.flv'}
SKIP_PREFIXES = ('~$', '.', '_')
MAX_FILE_SIZE = 30 * 1024 * 1024  # 30MB 单文件上限（PDF 较大）
MAX_CHARS_PER_PROMPT = 12000  # 每次发送给 LLM 的字符数上限
CONTEXT_HEAD_CHARS = 3000  # 保留文档开头作为全局上下文
MIN_BLOCK_SCORE = 2
HARDWARE_HINT_KEYWORDS = [
    '服务器', '交换机', '防火墙', '存储', '路由器', '网关', '机柜', '光模块', '摄像机',
    '型号', '品牌', '厂商', '参数', '接口', '协议', '吞吐量', '路数', 'cpu', '内存',
    '硬盘', 'ssd', 'hdd', '网口', '电口', '光口', 'poe', '单价', '数量', '配置'
]
NOISE_HINT_KEYWORDS = [
    '目录', '公司简介', '项目背景', '服务承诺', '售后服务', '培训方案', '商务部分',
    '投标文件', '资格证明', '法人代表', '组织机构', '总体说明'
]
MODEL_TOKEN_RE = re.compile(
    r'(?:[A-Z]{2,}\d[A-Z0-9]*(?:[-/][A-Z0-9]+)+)|(?:[A-Z]+[-/]?[A-Z0-9]*\d{2,}[A-Z0-9-_/]*)'
)
TABLE_LINE_RE = re.compile(r'[\t|]|\s{2,}')


# ─── 结构化提取结果 ─────────────────────────────────────
class ExtractResult:
    """文本提取的结构化返回结果"""
    __slots__ = ('ok', 'text', 'error', 'extractor')
    def __init__(self, ok=True, text='', error='', extractor=''):
        self.ok = ok
        self.text = text
        self.error = error
        self.extractor = extractor


# ─── 文本标准化 ─────────────────────────────────────────
def normalize_match_text(text):
    """标准化匹配文本，尽量消除全半角、长短横线、空白差异。"""
    text = unicodedata.normalize('NFKC', text).lower()
    text = re.sub(r'[\u2010-\u2015\u2212\uFE58\uFE63\uFF0D]+', '-', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


# ─── Block 打分截取 ─────────────────────────────────────
def _clean_extracted_text(text):
    """清洗提取结果，尽量保留结构同时去掉明显噪声。"""
    text = text.replace('\r\n', '\n').replace('\r', '\n').replace('\xa0', ' ')
    text = re.sub(r'\n{3,}', '\n\n', text)
    lines = []
    for raw_line in text.split('\n'):
        line = raw_line.strip()
        if not line:
            lines.append('')
            continue
        line = re.sub(r'\s{3,}', '  ', line)
        lines.append(line)
    cleaned = '\n'.join(lines)
    return re.sub(r'\n{3,}', '\n\n', cleaned).strip()


def _split_text_blocks(text):
    """按段落和表格行切分 block，超长 block 再二次拆分。"""
    raw_blocks = [block.strip() for block in re.split(r'\n\s*\n+', text) if block.strip()]
    blocks = []
    for block in raw_blocks:
        if len(block) <= 1800:
            blocks.append(block)
            continue
        lines = [line.strip() for line in block.split('\n') if line.strip()]
        chunk = []
        chunk_len = 0
        for line in lines:
            extra = len(line) + (1 if chunk else 0)
            if chunk and chunk_len + extra > 1800:
                blocks.append('\n'.join(chunk).strip())
                chunk = [line]
                chunk_len = len(line)
            else:
                chunk.append(line)
                chunk_len += extra
        if chunk:
            blocks.append('\n'.join(chunk).strip())
    return blocks


def _score_text_block(block, block_index):
    """为 block 计算硬件信息密度分数。"""
    normalized = normalize_match_text(block)
    keyword_hits = sum(normalized.count(kw) for kw in HARDWARE_HINT_KEYWORDS)
    noise_hits = sum(normalized.count(kw) for kw in NOISE_HINT_KEYWORDS)
    model_hits = len(MODEL_TOKEN_RE.findall(block))
    table_bonus = 2 if TABLE_LINE_RE.search(block) else 0
    digit_bonus = min(3, len(re.findall(r'\d+(?:\.\d+)?', block)) // 4)
    length_penalty = max(0, len(block) - 1600) // 500
    early_bonus = max(0, 2 - block_index // 8)
    return keyword_hits * 3 + model_hits * 4 + table_bonus + digit_bonus + early_bonus - noise_hits * 2 - length_penalty


def build_llm_input_text(text):
    """按 block 打分择优截取，替代简单首段截断。"""
    cleaned = _clean_extracted_text(text)
    if len(cleaned) <= MAX_CHARS_PER_PROMPT:
        return cleaned

    blocks = _split_text_blocks(cleaned)
    if not blocks:
        return cleaned[:MAX_CHARS_PER_PROMPT]

    selected = []
    selected_indexes = set()
    selected_chars = 0

    # 先取文档开头作为上下文保底
    for idx, block in enumerate(blocks):
        if selected_chars >= CONTEXT_HEAD_CHARS:
            break
        block_cost = len(block) + 2
        if selected_chars + block_cost > MAX_CHARS_PER_PROMPT:
            break
        selected.append((idx, block))
        selected_indexes.add(idx)
        selected_chars += block_cost

    # 再按分数从高到低选取
    scored_blocks = []
    for idx, block in enumerate(blocks):
        if idx in selected_indexes:
            continue
        scored_blocks.append((_score_text_block(block, idx), idx, block))
    scored_blocks.sort(key=lambda item: (-item[0], item[1]))

    for score, idx, block in scored_blocks:
        if score < MIN_BLOCK_SCORE:
            continue
        block_cost = len(block) + 2
        if selected_chars + block_cost > MAX_CHARS_PER_PROMPT:
            continue
        selected.append((idx, block))
        selected_indexes.add(idx)
        selected_chars += block_cost

    # 预算未用完时补充剩余 block
    if selected_chars < MAX_CHARS_PER_PROMPT:
        for idx, block in enumerate(blocks):
            if idx in selected_indexes:
                continue
            block_cost = len(block) + 2
            if selected_chars + block_cost > MAX_CHARS_PER_PROMPT:
                continue
            selected.append((idx, block))
            selected_indexes.add(idx)
            selected_chars += block_cost
            if selected_chars >= MAX_CHARS_PER_PROMPT:
                break

    selected.sort(key=lambda item: item[0])
    merged = '\n\n'.join(block for _, block in selected).strip()
    return merged[:MAX_CHARS_PER_PROMPT]


# ─── 文本提取（各文件格式） ─────────────────────────────
def extract_text(filepath):
    """从文件中提取纯文本，返回 ExtractResult"""
    ext = filepath.suffix.lower()
    try:
        if ext == '.docx':
            return _extract_docx(filepath)
        elif ext == '.doc':
            return _extract_doc(filepath)
        elif ext == '.xlsx':
            return _extract_xlsx(filepath)
        elif ext in ('.md', '.txt'):
            return _extract_text(filepath)
        elif ext == '.pdf':
            return _extract_pdf(filepath)
        return ExtractResult(ok=True, text='', extractor='none')
    except Exception as e:
        return ExtractResult(ok=False, text='', error=str(e), extractor='none')


def _extract_docx(filepath):
    """提取 .docx 文本，优先用 markitdown 转 Markdown，失败则回退 python-docx"""
    try:
        from markitdown import MarkItDown
        md = MarkItDown()
        result = md.convert(str(filepath))
        text = str(result).strip()
        if text:
            return ExtractResult(ok=True, text=text, extractor='markitdown|docx')
    except Exception:
        pass

    try:
        import docx
    except ImportError:
        return ExtractResult(ok=False, text='', error='缺少 python-docx', extractor='docx')

    doc = docx.Document(str(filepath))
    lines = []
    for para in doc.paragraphs:
        t = para.text.strip()
        if t:
            lines.append(t)
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            lines.append(' | '.join(cells))
    text = '\n'.join(lines)
    return ExtractResult(ok=True, text=text, extractor='python-docx')


def _extract_doc(filepath):
    """提取 .doc 文本（旧 Word 97-2003 格式），通过 win32com 调用 Word"""
    try:
        import win32com.client
    except ImportError:
        return ExtractResult(ok=False, text='', error='缺少 pywin32', extractor='doc')

    word = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        doc = word.Documents.Open(str(filepath), ReadOnly=True)
        text = doc.Content.Text
        doc.Close()
        if text.strip():
            return ExtractResult(ok=True, text=text.strip(), extractor='win32com')
        return ExtractResult(ok=True, text='', error='.doc 为空', extractor='win32com')
    except Exception as e:
        return ExtractResult(ok=False, text='', error=str(e), extractor='doc')
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def _extract_xlsx(filepath):
    """提取 .xlsx 所有 sheet 为文本"""
    try:
        import openpyxl as oxl
    except ImportError:
        return ExtractResult(ok=False, text='', error='缺少 openpyxl', extractor='xlsx')

    wb = oxl.load_workbook(filepath, read_only=True, data_only=True)
    lines = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        lines.append(f"=== Sheet: {sheet_name} ===")
        for row in ws.iter_rows(values_only=True):
            vals = [str(v) if v is not None else '' for v in row]
            line = ' | '.join(vals).strip()
            if line:
                lines.append(line)
    wb.close()
    text = '\n'.join(lines)
    return ExtractResult(ok=True, text=text, extractor='openpyxl')


def _extract_text(filepath):
    """提取纯文本文件"""
    for enc in ('utf-8', 'gbk', 'gb2312'):
        try:
            with open(filepath, 'r', encoding=enc) as f:
                text = f.read()
            return ExtractResult(ok=True, text=text, extractor='text')
        except (UnicodeDecodeError, UnicodeError):
            continue
    return ExtractResult(ok=False, text='', error=f'无法解码 {filepath.name}', extractor='text')


def _extract_pdf(filepath):
    """使用 markitdown 提取 PDF 文本内容"""
    try:
        from markitdown import MarkItDown
    except ImportError:
        return ExtractResult(ok=False, text='', error='缺少 markitdown[pdf]', extractor='pdf')

    try:
        md = MarkItDown()
        result = md.convert(str(filepath))
        text = str(result).strip()
        if text:
            return ExtractResult(ok=True, text=text, extractor='markitdown|pdf')
        return ExtractResult(ok=True, text='', error='PDF 文本为空', extractor='markitdown|pdf')
    except Exception as e:
        return ExtractResult(ok=False, text='', error=str(e), extractor='pdf')
