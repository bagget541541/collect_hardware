# 硬件选型资料自动搜集工具

## 用途

自动扫描指定文件夹中的技术文档，提取硬件设备信息（型号、厂商、价格等），整理到 `硬件选型资料库.xlsx` 中。

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 配置 API Key

编辑 `qa_config_qwen.json`，填入你的通义千问 API Key：

```json
{
  "provider": "qwen",
  "qwen_api_key": "sk-你的key",
  "models": [
    "qwen3.7-max",
    "qwen3.7-plus",
    "qwen-plus",
    "qwen-turbo"
  ],
  "base_url": "https://dashscope.aliyuncs.com/compatible-mode/v1"
}
```

> 支持配置多个模型（`models` 数组），按优先级依次尝试。当前模型额度用完时自动降级到下一个。

### 3. 运行

**方式 A：双击批处理（推荐）**
双击 `collect_hardware.bat`，按提示操作。

**方式 B：命令行**
```bash
collect_hardware.bat
```
或带参数：
```bash
python collect_hardware.py "D:\项目\某批文" "报价,技术方案"
```

### 4. 交互流程

```
Enter folder path (e.g. D:\Projects\Bid): D:\项目\某批文
Enter keywords to focus (comma-separated): 报价,方案

→ 先扫重点文件（文件名含"报价""方案"的）
→ 识别到记录后询问：
  (1) 输入新关键词继续补充匹配
  (2) 回车扫全部剩余文件
  (3) 'n' 跳过结束
→ 每个文件识别后立即写入 xlsx（中途崩溃不丢数据）
```

### 5. 文件夹历史记录（v0.2.0 新增）

每次运行后，当前文件夹路径自动保存到 `_folder_history.json`。下次运行时：

```
  [历史记录] 已搜集过的文件夹（3 条）:
    1. D:\Projects\Bid\ProjectA
    2. D:\Projects\Bid\ProjectB
    3. D:\Projects\Bid\ProjectC
  (输入序号可快速填入，或直接输入新路径)

  Enter folder path: 2
  -> 已选择: D:\Projects\Bid\ProjectB
```

- 支持 **序号快速填入**，无需重新打字
- 自动**去重**：同一路径再次处理时移到最前，不重复
- **首次自动导入**：从 `硬件选型资料库.xlsx` 的历史记录中提取已有项目名称和目录结构

### 6. 重复运行节约资源（v0.3.0 新增）

重复扫描同一文件夹时，已成功处理的文件会自动跳过：

```
  [HINT] 检测到扫描缓存，跳过已扫描文件？(Y/n):
  → Y 或回车：跳过已扫描文件，只处理新增/变更的
  → n：强制全部重新扫描（或命令行加 --force 参数）

  处理过程:
  >> 交换机文档.docx [SKIP 已扫描]    ← 跳过，不调 API
  >> 新增路由器参数.docx (3500 chars)  ← 只处理新文件
     -> 识别 3 条
```

- 文件被修改后（mtime 变化）自动重新扫描
- 缓存保存在 `_scanned_files.json`，不限制大小

## 支持的文件格式

| 格式 | 提取方式 | 说明 |
|------|---------|------|
| .docx | python-docx | 段落 + 表格 |
| .xlsx | openpyxl | 所有 sheet 转文本 |
| .md   | 直接读取 | UTF-8 |
| .txt  | 直接读取 | UTF-8 |

> 自动过滤：.svg/.png/.jpg/.gif/.pdf/.zip/.rar/.exe 等无信息文件类型。

## 输出说明

处理完成后会输出报告：
- [OK] 新增 N 条记录（不在数据库中的新设备）
- [UP] 更新 M 条记录（型号+厂商匹配，信息更丰富则覆盖）
- [--] 跳过 X 条重复（已存在且无新信息）
- [ERR] 失败文件清单

## 项目结构

```
建库/
├── 硬件选型资料库.xlsx    ← 目标数据库
├── qa_config_qwen.json    ← API 配置
├── collect_hardware.bat    ← 双击入口
├── collect_hardware.py     ← 入口文件（~50行，导入 lib/ 模块）
├── requirements.txt        ← 依赖清单
├── README.md               ← 本文件
├── CHANGELOG.md            ← 更新历史
├── _folder_history.json    ← 已处理文件夹历史（自动维护）
├── _scanned_files.json     ← 已扫描文件缓存（自动维护，避免重复API调用）
├── lib/
│   ├── __init__.py         ← 包标记
│   ├── extractors.py       ← 文档文本提取 + block 打分截断（300行）
│   ├── llm_client.py       ← LLM 调用 + 响应解析 + 规则后处理（294行）
│   ├── repository.py       ← Excel 读写 + 去重合并 + 缓存/历史（310行）
│   └── cli.py              ← 用户交互 + 文件扫描 + 流程编排（288行）
└── docs/
    ├── PLAN.md             ← 设计文档
    ├── 优化建议.md          ← 优化建议与实施状态
    ├── 信息提取准确性优化规划.md  ← 准确性提升专项规划
    └── CODE_REVIEW.md      ← 代码审查报告
```

## 技术要点

| 特性 | 说明 |
|------|------|
| LLM 模型 | qwen3.7-plus 为主，多模型自动降级（配置 models 数组） |
| 去重策略 | 型号+厂商归一化后匹配，去除括号/单位/CJK 差异 |
| 文件夹历史 | 自动记录已处理路径，序号快速选择，支持排除复用 |
| 超限处理 | 单文件截断至 12000 字符 |
| 加密文档 | 自动跳过并记录 |
| 编码适配 | 自动容错 GBK 编码
