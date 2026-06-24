# 硬件选型资料自动搜集工具 — 设计文档

> 创建日期：2026-06-14
> 最后更新：2026-06-24 (v0.8.0)
> 状态：✅ 已实现

## 一、需求概述

用户输入一个文件夹目录及关键提示词，脚本自动搜集该目录下所有文档中的硬件设备信息，整理到 `硬件选型资料库.xlsx` 中。

## 二、架构设计

```
用户启动 collect_hardware.bat
    │
    ├─ 0. 检查 Python 依赖
    ├─ 1. set /p 输入文件夹路径 + 关键词
    │
    └─ collect_hardware.py
         ├─ 加载配置（qa_config_qwen.json，支持多模型列表）
         ├─ 扫描文件夹（递归，过滤图片/压缩包）
         ├─ 阶段A：逐文件 LLM 分析重点文件 → 增量保存 xlsx
         ├─ 阶段B：交互式决定是否扫其余文件
         ├─ 阶段C：逐文件 LLM 分析其余文件 → 增量保存 xlsx
         └─ 输出处理报告
```

## 三、技术选型

| 项 | 选择 | 理由 |
|----|------|------|
| LLM 模型 | qwen3.7-plus（多模型自动降级） | models 数组配置，额度不足时自动切换下一个 |
| API 协议 | OpenAI 兼容协议 | 与现有 qa_config_qwen.json 一致 |
| docx 解析 | markitdown (mammoth) → 回退 python-docx | 优先用 markitdown 保留 Markdown 结构 |
| xlsx 读写 | openpyxl | 成熟稳定，已有使用经验 |
| **PDF 解析** | **markitdown** (pdfminer.six + pdfplumber) | 微软开源方案，支持表格/排版保留 |
| **.doc 解析** | **win32com**（Word COM 自动化） | Windows 平台最可靠的旧 .doc 读取方案 |
| 批处理入口 | .bat | Windows 双击运行，降低使用门槛 |

## 四、文件清单

```
建库/
├── 硬件选型资料库.xlsx    ← 目标数据库（已存在）
├── qa_config_qwen.json    ← API 配置（已存在）
├── qa_config_qwen.json.example ← API 配置模板
├── collect_hardware.bat    ← 入口脚本
├── collect_hardware.py     ← 入口文件（~50行，导入 lib/ 模块）
├── requirements.txt        ← 依赖清单
├── README.md               ← 使用说明
├── CHANGELOG.md            ← 更新历史
├── .gitignore              ← Git 忽略规则
├── _folder_history.json    ← 文件夹历史
├── _scanned_files.json     ← 已扫描文件缓存（跳过已处理文件）
├── lib/
│   ├── __init__.py
│   ├── extractors.py       ← 文档文本提取 + block 打分截断
│   ├── llm_client.py       ← LLM 调用 + 响应解析 + 规则后处理
│   ├── repository.py       ← Excel 读写 + 去重合并 + 缓存/历史
│   └── cli.py              ← 用户交互 + 文件扫描 + 流程编排
└── docs/
    ├── PLAN.md             ← 本设计文档
    ├── 优化建议.md          ← 优化建议与实施状态
    ├── 信息提取准确性优化规划.md ← 准确性提升专项规划
    └── CODE_REVIEW.md      ← 代码审查报告
```

## 五、核心逻辑

### 步骤1：文件扫描
- 递归遍历文件夹，支持 .doc/.docx/.xlsx/.md/.txt/.pdf
- 自动跳过：~$ 临时文件、隐藏目录/文件
- 自动过滤：.svg/.png/.jpg/.gif/.zip/.rar/.exe 等无信息类型
- 关键词匹配的文件标记为"重点关注"（focus），优先处理

### 步骤2：文本提取
- .docx：优先 markitdown（Mammoth 引擎）转 Markdown，回退 python-docx
- .doc：win32com（Word COM 自动化），需安装 Word 和 pywin32
- .xlsx：openpyxl 读取为文本矩阵
- .md/.txt：直接 UTF-8 读取
- .pdf：markitdown 转换（自动识别表格/排版为 Markdown）
- 加密/乱码文件跳过并记录

### 步骤3：逐文件 LLM 分析（多模型自动降级 + 已扫缓存跳过）
- 模型：读取 `models` 数组，按优先级依次尝试
- 支持自动降级：额度不足/欠费、无权限、网络错误等场景自动切换下一个模型
- **缓存跳过**：已成功扫描且文件未变更（mtime 一致）的文件不再调 API
- **强制重新扫描**：命令行 `--force` 参数或交互式输入 `n` 可跳过缓存
- 每个文件独立调用 API，不再批量合并
- 单文件截断至 12000 字符，避免 token 超限
- System Prompt：定义输出 JSON 格式（14个字段）
- 输出：JSON 数组，每项 [设备类别, 型号, 厂商, ..., 备注, 更新日期]

### 步骤4：交互式决策
```
阶段A：处理重点文件（逐一 LLM 分析）
  ↓
阶段B（三种情况）：
  ├─ 重点文件有结果 → 问：(1)新关键词 (2)回车扫全部 (3)n跳过
  ├─ 重点文件无结果 → 问：(1)新关键词 (2)回车扫全部 (3)n跳过  
  └─ 没设关键词 → 直接扫全部
  ↓
阶段C：处理其余文件（逐一 LLM 分析）
```

### 步骤5：增量去重合并（每个文件处理完立即写入）
- 每个文件识别到记录后立即写入 xlsx，不再等所有文件处理完毕
- 中途崩溃只丢当前文件，之前已处理的记录安全落盘
- 唯一键：型号 + 厂商（归一化：去空格、去括号内容、去 CJK、去单位符号）
- 新增：追加到末尾
- 更新：信息更全时覆盖原行
- 无变化：跳过

### 步骤6：输出报告
- 新增/更新/跳过条数
- 无法读取的文件列表
- 耗时统计

## 六、Prompt 设计

### System Prompt
```python
sys_prompt = """你是一个硬件选型信息提取助手。

从提供的文档文本中提取所有硬件设备信息，以 JSON 数组格式输出。
每个元素固定14个字段，按以下顺序：
["设备类别", "型号", "厂商", "关键参数摘要", "接口/协议",
 "国产/进口", "参考单价", "报价日期", "货期", "来源链接",
 "本地文件路径", "用过的项目", "备注", "更新日期"]

"设备类别""型号""厂商"为必填，其他可空。
无型号时填"待确认"。
只输出 JSON 数组，不要额外文字。"""
```

### User Message
```
Document: {filename}

{text_content}
```

## 七、依赖清单

```
openpyxl>=3.1.0          # xlsx 读写
python-docx>=1.1.0       # docx 解析（回退方案）
openai>=1.0.0            # LLM API 调用
markitdown[pdf]>=0.1.6   # PDF/docx 转 Markdown（微软开源）
pywin32>=300             # .doc 旧格式（Word COM 自动化）
```

## 八、边界处理

| 场景 | 处理 |
|------|------|
| 文件夹路径不存在 | 提示错误，退出 |
| 无可读文件 | 输出提示，退出 |
| LLM 返回非 JSON | 解析兼容多种格式，失败返回空数组 |
| LLM 返回字段不足 | 自动过滤字段数 < 3 的记录 |
| LLM API 异常 | 自动重试（指数退避），降级到下一个模型 |
| API Key 未配置 | 提示通过配置文件或环境变量 QWEN_API_KEY 设置 |
| Excel 文件被占用 | 捕获 PermissionError，提示"请先关闭 Excel" |
| 单文件超限 | 按 block 打分择优截取至 12000 字符 |
| xlsx 不存在 | 自动新建并写入标题行 |
| 文档加密/乱码 | 跳过并记录 |
| .doc 提取异常 | try/finally 确保 Word 进程退出 |
| 控制台 GBK 编码 | errors='replace' 容错 |

## 九、版本记录

| 版本 | 日期 | 功能 |
|------|------|------|
| v0.1 | 2026-06-14 | 基础功能：批量扫描+LLM+写入 |
| v0.1.1 | 2026-06-14 | 修复 token 超限和 bat 闪退 |
| v0.1.2 | 2026-06-14 | 逐文件分析、过滤图片、交互式流程 |
| **v0.2.0** | **2026-06-20** | **新增 PDF 支持（markitdown）、docx 改用 markitdown、新增 .doc 旧格式支持、容器格式跳过大小检查、单文件上限提升至 30MB** |
| **v0.3.0** | **2026-06-20** | **多模型自动降级切换 + 增量保存到 Excel** |
| **v0.8.0** | **2026-06-24** | **模块拆分：单文件 → lib/extractors + llm_client + repository + cli，入口文件精简至 56 行** |
