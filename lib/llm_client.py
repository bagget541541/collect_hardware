"""
LLM 调用与响应处理模块
职责：调用 LLM API、解析响应、后处理规则、多模型自动降级
"""
import json
import re
import time
from datetime import datetime

from openai import OpenAI

from .extractors import build_llm_input_text
from .repository import load_dead_models, save_dead_models

# ─── System Prompt ──────────────────────────────────────
SYSTEM_PROMPT = """你是一个硬件选型信息提取助手。

从提供的文档文本中提取所有硬件设备信息，以 JSON 数组格式输出。
每个元素固定14个字段，按以下顺序：
["设备类别", "型号", "厂商", "关键参数摘要", "接口/协议", "国产/进口", "参考单价", "报价日期", "货期", "来源链接", "本地文件路径", "用过的项目", "备注", "更新日期"]

## 字段规则
- "设备类别""型号""厂商"为必填字段，其他可空
- 型号不明确的硬件填"待确认"
- "国产/进口"根据厂商推测
- "参考单价"保留原文价格和单位
- "更新日期"填 {date}
- "本地文件路径"填文件名
- "用过的项目"从文档内容推断

## 判断规则 — 只提取真实硬件设备
应当提取的条目：
- 服务器、交换机、路由器、防火墙、存储设备、光模块、机柜、UPS、摄像机、NVR、工作站
- 具备明确型号、品牌或配置参数的设备
- 采购清单中的设备条目（即使只有型号没有描述）
- 配件、板卡、模块（如网卡、HBA卡、GPU卡、电源模块）

不应提取的条目：
- 软件、操作系统、数据库、中间件、开发工具
- 服务承诺、保修条款、人员培训方案、售后服务
- 公司资质、营业执照、法人信息、资格证明
- 项目背景说明、施工方案、土建工程、总体说明
- 纯消耗品（螺丝、线缆、标签纸）除非有明确型号

## 示例

示例1（应提取 — 完整设备信息）：
文档内容: "华为 S5735S-L24T4X-A 交换机, 48口千兆, 2个万兆光口, 参考价 3500 元"
输出: [["交换机","S5735S-L24T4X-A","华为","48口千兆, 2个万兆光口","千兆+万兆光口","国产","3500元","","","","","","","{date}"]]

示例2（不应提取 — 非硬件内容，返回空数组）：
文档内容: "投标人应具有ISO9001认证，并提供近三年财务报表，售后服务承诺3年"
输出: []

示例3（型号缺失但明显是设备）：
文档内容: "提供 2 台机架式服务器，要求双路 CPU、128GB 内存，配 4 口千兆网卡"
输出: [["服务器","待确认","","双路 CPU, 128GB 内存","千兆","国产","","","","","","","型号待确认","{date}"]]

只输出 JSON 数组。无硬件信息返回 []。"""


# ─── 厂商名标准化映射表 ──────────────────────────────
VENDOR_NORMALIZE_MAP = {
    '华为技术有限公司': '华为', '华为技术': '华为', '华为科技': '华为', 'HUAWEI': '华为',
    '新华三': 'H3C', '新华三技术': 'H3C', 'H3C': 'H3C',
    '思科': 'Cisco', 'CISCO': 'Cisco', '思科系统': 'Cisco',
    '锐捷': '锐捷网络', '锐捷网络': '锐捷网络',
    '中兴通讯': '中兴', '中兴通讯技术': '中兴', 'ZTE': '中兴',
    '浪潮': '浪潮信息', '浪潮信息': '浪潮信息',
    '惠普': 'HP', 'HPE': 'HP', 'HP': 'HP',
    '戴尔': 'Dell', 'DELL': 'Dell', 'Dell': 'Dell',
    '联想': 'Lenovo', '联想集团': 'Lenovo', 'LENOVO': 'Lenovo',
    'IBM': 'IBM',
    '烽火': '烽火通信', '烽火通信': '烽火通信',
    '深信服': '深信服', '深信服科技': '深信服',
}

# 非硬件类别黑名单
NON_HARDWARE_CATEGORIES = {
    '软件', '操作系统', '数据库', '中间件', '开发工具', '办公软件',
    '服务', '咨询服务', '维保服务', '培训服务', '售后服务',
    '施工', '安装服务', '布线工程', '土建',
    '资质', '认证', '许可', '执照',
    '人员', '人力', '外包', '招聘',
    '资料', '文档', '图纸', '手册',
}


# ─── 可重试错误判断 ──────────────────────────────────
_DEAD_MODELS = load_dead_models()  # 持久化模型黑名单：额度不足/无权限的模型，后续调用直接跳过


def _is_retryable(exc):
    """判断异常是否可重试（网络超时、限流、服务端错误）"""
    msg = str(exc).lower()
    return any(s in msg for s in ('timeout', '429', '500', '503', 'connection', 'rate limit',
                                   'ssl', 'eof', 'reset', 'protocol', 'broken pipe'))


# ─── LLM 调用 ───────────────────────────────────────────
def call_llm(config, system_prompt, user_content, max_retries=3):
    """调用 LLM API，支持多模型自动切换
    - 按 models 列表顺序依次尝试
    - 额度不足时自动切换到下一个模型
    - 网络超时/限流时指数退避重试
    - 已确认不可用的模型（额度不足/无权限）记录到 _DEAD_MODELS，后续调用直接跳过
    """
    client = OpenAI(
        api_key=config['qwen_api_key'],
        base_url=config.get('base_url', 'https://dashscope.aliyuncs.com/compatible-mode/v1')
    )
    models = config.get('models', ['qwen-max'])

    last_error = None
    for model in models:
        # 跳过已知不可用的模型
        if model in _DEAD_MODELS:
            continue
        for attempt in range(max_retries):
            try:
                resp = client.chat.completions.create(
                    model=model,
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_content}
                    ],
                    temperature=0.1
                )
                return resp.choices[0].message.content
            except Exception as e:
                last_error = e
                msg = str(e).lower()
                if any(kw in msg for kw in ('arrearage', 'quota', 'insufficient', 'rate limit exceeded', 'exhausted')):
                    print(f"     -> [{model}] 额度不足，自动切换到下一个模型")
                    _DEAD_MODELS.add(model)
                    save_dead_models(_DEAD_MODELS)
                    break
                if 'does not exist' in msg or 'access' in msg or 'not found' in msg:
                    print(f"     -> [{model}] 无访问权限，自动切换到下一个模型")
                    _DEAD_MODELS.add(model)
                    save_dead_models(_DEAD_MODELS)
                    break
                if attempt < max_retries - 1 and _is_retryable(e):
                    wait = 2 ** attempt
                    print(f"     -> [{model}] 调用失败，{wait}s 后重试 ({attempt+1}/{max_retries})...")
                    time.sleep(wait)
                    continue
                print(f"     -> [{model}] {type(e).__name__}，切换到下一个模型")
                break

    raise last_error or RuntimeError("所有模型均调用失败")


# ─── 响应解析 ───────────────────────────────────────────
def parse_llm_response(content):
    """解析 LLM 返回的 JSON 数组，过滤字段数不足的记录"""
    try:
        data = json.loads(content)
    except json.JSONDecodeError:
        m = re.search(r'```(?:json)?\s*(\[.*?\])\s*```', content, re.DOTALL)
        if m:
            try:
                data = json.loads(m.group(1))
            except json.JSONDecodeError:
                return []
        else:
            return []
    if isinstance(data, dict):
        for v in data.values():
            if isinstance(v, list):
                data = v
                break
        else:
            return []
    if not isinstance(data, list):
        return []
    return [item for item in data if isinstance(item, list) and len(item) >= 3]


# ─── 规则后处理 ─────────────────────────────────────────
def _normalize_vendor(vendor):
    """厂商名标准化"""
    v = str(vendor).strip()
    if not v:
        return v
    if v in VENDOR_NORMALIZE_MAP:
        return VENDOR_NORMALIZE_MAP[v]
    for key, val in VENDOR_NORMALIZE_MAP.items():
        if key in v or v in key:
            return val
    return v


def _clean_price(price):
    """价格格式清洗"""
    if not price or not str(price).strip():
        return ''
    p = str(price).strip().replace(',', '').replace('，', '')
    p = p.replace('约', '').replace('大约', '').strip()
    m = re.search(r'\d+(?:\.\d+)?', p)
    if m:
        num = m.group(0)
        if '万' in p:
            return f'{num}万元'
        elif '千' in p:
            return f'{num}千元'
        elif '$' in p or 'USD' in p.upper() or '美元' in p:
            return f'{num}美元'
        elif '元' in p or '块' in p:
            return f'{num}元'
        return f'{num}元'
    return p


def _clean_date(date_str):
    """日期格式清洗，只保留合理的日期"""
    if not date_str or not str(date_str).strip():
        return ''
    d = str(date_str).strip()
    m = re.search(r'(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})[日]?', d)
    if m:
        return f'{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}'
    m = re.search(r'(\d{4})(\d{2})(\d{2})', d)
    if m:
        y, mo, da = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2000 <= y <= 2030 and 1 <= mo <= 12 and 1 <= da <= 31:
            return f'{y}-{mo:02d}-{da:02d}'
    return ''


def post_process_records(records):
    """LLM 输出后处理：过滤非硬件、清洗格式、标准化厂商名"""
    if not records:
        return records

    cleaned = []
    for rec in records:
        if not isinstance(rec, (list, tuple)):
            continue
        rec = list(rec)
        while len(rec) < 14:
            rec.append('')

        category = str(rec[0] or '').strip()
        model = str(rec[1] or '').strip()
        vendor = str(rec[2] or '').strip()

        # 1. 非硬件类别过滤
        if category in NON_HARDWARE_CATEGORIES:
            continue

        # 2. 空厂商且型号为"待确认"且无类别 → 无意义条目
        if not vendor and model in ('待确认', '') and not category:
            continue

        # 3. 型号长度过滤
        if model and model != '待确认':
            if len(model) > 60:
                continue
            if len(model) == 1:
                continue

        # 4. 厂商名标准化
        rec[2] = _normalize_vendor(vendor)

        # 5. 价格格式清洗
        rec[6] = _clean_price(rec[6])

        # 6. 日期格式清洗
        rec[7] = _clean_date(rec[7])

        cleaned.append(rec)

    return cleaned


# ─── 单文件处理（提取 → LLM → 后处理）────────────────
def process_single_file(config, fpath, is_focus):
    """处理单个文件：提取文本 → LLM 分析 → 返回 (records, err, extract_result)"""
    from .extractors import extract_text

    result = extract_text(fpath)
    if not result.ok:
        return None, result.error, result
    if not result.text.strip():
        return [], None, result

    tag = " [FOCUS]" if is_focus else ""
    print(f"  >> {fpath.name}{tag} ({len(result.text)} chars)")

    today = datetime.now().strftime('%Y-%m-%d')
    sys_prompt = SYSTEM_PROMPT.format(date=today)

    user_content = f"""Document: {fpath.name}

{build_llm_input_text(result.text)}"""

    try:
        raw = call_llm(config, sys_prompt, user_content)
        records = parse_llm_response(raw)
        records = post_process_records(records)
        print(f"     -> 识别 {len(records)} 条")
        return records, None, result
    except Exception as e:
        print(f"     -> LLM 调用失败: {str(e)[:80]}")
        return [], str(e), result
