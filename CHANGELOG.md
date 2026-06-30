# 硬件选型资料自动搜集工具 — CHANGELOG

## v0.8.2 (2026-06-30)

### 优化
- **_DEAD_MODELS 持久化**：将模型黑名单从内存 `set()` 持久化到 `_dead_models.json`，跨进程保持黑名单状态，避免每次重跑脚本都浪费一次请求去碰运气

## v0.8.1 (2026-06-24)

### 修复
- **模型额度不足时重复尝试**：引入 `_DEAD_MODELS` 会话级黑名单，首次检测到某模型额度不足/无权限后立即拉黑，后续文件处理直接跳过该模型，避免每次文件都白费一次 HTTP 请求

### 优化
- `call_llm()` 跳过逻辑：在遍历模型列表前先过滤 `_DEAD_MODELS`，减少无效 API 调用

## v0.8.0 (2026-06-24)

### 重构
- **模块拆分**：将 1200+ 行单文件拆分为 4 个职责清晰的模块
  - `lib/extractors.py` — 文档文本提取 + block 打分截断（300 行）
  - `lib/llm_client.py` — LLM 调用 + 响应解析 + 规则后处理（294 行）
  - `lib/repository.py` — Excel 读写 + 去重合并 + 缓存/历史管理（310 行）
  - `lib/cli.py` — 用户交互 + 文件扫描 + 流程编排 + 报告输出（288 行）
- **入口文件瘦身**：`collect_hardware.py` 从 1227 行精简为 56 行，仅做日志初始化和模块导入
- **跨模块依赖梳理**：依赖方向为 `extractors → llm_client → repository → cli`，无循环依赖

### 注释增强
- 每个模块文件增加文件头 docstring，明确职责
- 每个函数增加/完善 docstring，说明参数和返回值
- 常量分组并注释用途
- 后处理规则的判断逻辑加中文注释说明

### 目录整理
- 新增 `lib/` 包目录，集中存放业务逻辑模块
- `collect_hardware.py` 作为入口保留在根目录
- 配置文件、数据文件、文档保留在根目录

## v0.7.0 (2026-06-24)

### 重构
- **标准日志系统替代 debug_log**
  - 引入 `logging` 模块，`_run_debug.log` 改为**追加模式**（不再覆盖历史）
  - 日志格式：`[时间] 级别 消息`，控制台只输出 WARNING 以上，文件记录全部 INFO
  - 所有 `debug_log()` 调用迁移为 `logger.info()`
- **消除闭包嵌套**
  - `_save_incremental()` 从 `main()` 内部提升为模块级函数
  - `_process_one_file()` 从 `main()` 内部提升为模块级函数，显式接收 8 个参数
  - 消除 `nonlocal` 关键字依赖，函数签名完全自解释
  - 三个调用点同步更新，传递完整参数

### 修复
- 日志覆盖问题：之前 `_run_debug.log` 每次运行覆盖，历史排障信息丢失。现改为追加模式保留全部日志

## v0.6.0 (2026-06-24)

### 新增
- **Prompt 增强（few-shot 示例）**
  - SYSTEM_PROMPT 新增"字段规则""判断规则"两个章节，明确应当/不应提取的条目类型
  - 增加 3 组 few-shot 示例：标准设备提取、非硬件内容返回空数组、型号缺失推定
  - 提升模型对硬件实体边界的理解，减少误报（非硬件条目）和漏报（型号缺失的设备）
- **规则后处理层（post_process_records）**
  - 非硬件类别黑名单过滤（软件/服务/资质/施工等 20+ 类）
  - 无意义条目过滤（空类别+"待确认"+空厂商 → 丢弃）
  - 型号长度校验（单字符或 >60 字符 → 丢弃）
  - 厂商名标准化映射（HUAWEI→华为、华为技术有限公司→华为、CISCO→Cisco 等 20+ 映射）
  - 价格格式清洗（去掉逗号、"约"字，标准化单位）
  - 日期格式清洗（统一为 YYYY-MM-DD，非法日期清空）

### 修复
- **_clean_price 美元单位误判**：因 `'元' in '2000美元'` 为 True，美元价格被错误标准化为"元"。修复：将美元判断提前到元之前。

## v0.5.0 (2026-06-24)

### 新增
- **提取结果结构化（ExtractResult）**
  - 新增 `ExtractResult` 类统一封装提取结果：`(ok, text, error, extractor)`
  - 所有提取函数（`_extract_docx/doc/xlsx/text/pdf`）统一返回 ExtractResult
  - 消除字符串前缀判断的脆弱依赖（`startswith("[提取失败")` 等）
- **缓存结果细粒度区分**
  - 缓存 tag 从单一 `'ok'` 拆分为 `'ok_records'` / `'ok_empty'` / `'extract_fail'`
  - 提取失败的文件标记为 `extract_fail`，下次运行自动跳过，不再重复尝试
- **merge_to_xlsx 字段完整度评分**
  - 新增 `COMPARE_FIELDS` 常量定义参与比较的信息字段
  - 合并更新判定从 `len(new_note) > len(old_note)` 改为按 6 个信息字段的非空数评分
  - 新记录评分更高才覆盖旧记录，更新日期不参与比较

### 修复
- **LLM 输出格式矛盾**（`response_format=json_object` vs prompt "只输出 JSON 数组"）
  - 删除 `call_llm()` 中的 `response_format={"type": "json_object"}` 参数
  - 简化 `parse_llm_response()`，去掉 dict 遍历 key 的兼容分支
- **process_single_file 返回三元组**：`(records, err, extract_result)`，方便调用方区分提取失败和 LLM 调用失败
- **_process_one_file 区分失败类型**：提取失败 → 缓存 `extract_fail` 不再重试；LLM 调用失败 → 不缓存，下次可重试

## v0.4.0 (2026-06-24)

### 新增
- **信息密度择优截取（替代简单截断）**
  - 文本按段落/表格行切分为 block，对每个 block 打分
  - 硬件关键词加分（服务器/交换机/型号/接口等 30+ 词）
  - 噪声内容降分（目录/公司简介/服务承诺等）
  - 型号模式（大写字母+数字组合）自动加分
  - 表格痕迹（制表符/连续空格）加分
  - 先取前 3000 字符作为上下文保底，再按分值择优填充到上限
  - 命名规范：`MAX_TOKENS_PER_CHUNK` → `MAX_CHARS_PER_PROMPT`，消除字符/token 混淆
- **API Key 支持环境变量覆盖**
  - `os.environ.get('QWEN_API_KEY')` 优先于配置文件
  - 提供 `qa_config_qwen.json.example` 模板文件
  - 不配置 Key 时给出明确的错误提示
- **LLM 调用重试机制**
  - 网络超时/限流/429/500/503 等可恢复错误：指数退避重试（最多 3 次）
  - 额度不足/欠费/无权限：直接切换到下一个模型
  - 支持模型间自动降级（所有模型试完才报错）
- **`parse_llm_response()` 字段数过滤**
  - 自动丢弃字段数不足 3 个的非法记录，防止 `merge_to_xlsx` 索引越界崩溃
- **`ensure_xlsx()` 捕获 PermissionError**
  - Excel 文件被打开时给出明确提示"请先关闭 Excel"
- **`.gitignore` 项目文件保护**
  - 忽略 `qa_config_qwen.json`（含 API Key）、`_folder_history.json`、`_run_debug.log`、`__pycache__/`、`硬件选型资料库.xlsx`

### 修复
- **`normalize_key()` 中文厂商名被清空**（P0）
  - 原因：`re.sub(r'[^\x20-\x7e]', '', v)` 删除了所有非 ASCII 字符
  - 影响："华为|交换机"和"Cisco|交换机"的 key 都变成 `|交换机`，错误合并
  - 修复：改为 `re.sub(r'[^\w\s\u4e00-\u9fff]', '', v)` 保留中文
- **`_extract_doc()` Word COM 进程泄漏**
  - 原因：`doc.Content.Text` 或 `doc.Close()` 抛异常时 `word.Quit()` 不会执行
  - 恢复：使用 `try/finally` 确保 `word.Quit()` 必定执行
- **`stats` 未定义就引用**
  - 原因：当 `all_records` 为空且 `merge_to_xlsx` 抛异常时 `stats` 未初始化
  - 修复：`main()` 开头提前初始化 `stats = {'new': 0, 'update': 0, 'skip': 0}`
- **`process_single_file()` 提升为顶层函数**
  - 原定义在 `main()` 内部，闭包依赖难以测试
  - 改为模块级函数，显式传入 `config`、`fpath`、`is_focus`
- **删除死代码 `build_prompt()`**
  - 该函数定义了批量发送 prompt 逻辑但从未被调用，与实际使用不同步

### 优化
- **扫缓存跳过检查更稳健**：`is_file_scanned()` 增加 1 秒的 mtime 误差容忍
- **扫描缓存记录更详细**：`mark_file_scanned()` 记录 `mtime`、`records_count`、`result`、`scanned_at`
- **`_run_debug.log` 改为覆盖写入**：避免单次会话日志无限增长
- **提示文案清理**：区分"文件名关键词"和"内容关键词"的说明

## v0.3.0 (2026-06-20)

### 新增
- **多模型自动降级切换**
  - 配置从单 `model` 改为 `models` 数组，按优先级降序排列
  - 支持额度不足/欠费、模型无权限、网络错误等场景自动切换到下一个模型
  - 兼容旧格式（单 `model` 字符串自动转为列表）
- **增量保存到 Excel**（数据不丢失保障）
  - 每个文件处理完立即写入 `硬件选型资料库.xlsx`
  - 中途崩溃只丢当前文件，之前已处理的数据安全落盘
- **已扫描文件缓存 `_scanned_files.json`**
  - 已成功扫描的文件不会再次调用 API，节省额度和时间
  - 文件修改后（mtime 变更）自动重新扫描
  - 首次运行缓存不为空时交互询问是否跳过
  - 支持 `--force` 参数强制重新扫描

## v0.1.2 (2026-06-14)

### 新增
- 逐文件 LLM 分析（不再批量发送），避免 token 超限，跟踪更精确
- 过滤图片/压缩包等无信息文件类型（.svg/.png/.jpg/.zip/.pdf 等 20+ 种）
- 交互式流程：优先扫重点文件，无结果时提供三选项（新关键词重试/扫全部/跳过）
- 支持在 yes/no 提示符下直接输入新关键词重新匹配文件
- 控制台编码容错处理（errors='replace'），避免 GBK 编码崩溃

### 修复
- 缺少 `if __name__ == '__main__': main()` 入口导致脚本运行无输出
- `input()` 在管道模式下 EOFError 崩溃

## v0.1.1 (2026-06-14)

### 修复
- LLM 调用失败 `Error code: 400 - Range of input length should be [1, 30720]`
  - 原因：多文件合并后总文本超 qwen-max 的 token 上限
  - 修复：新增 `MAX_TOTAL_CHARS` 限制，按优先级（重点关注→文件大小）截断
- `collect_hardware.bat` 双击闪退
  - 原因1：`chcp 65001` 在部分 Windows 版本导致控制台异常
  - 原因2：中文 prompt 在 GBK 编码下乱码
  - 修复：去掉 `chcp 65001`，bat 改为纯英文提示，中文由 Python 内部处理

## v0.1 (2026-06-14)

### 新增
- 初始版本：扫描文件夹文档 → LLM 提取硬件信息 → 写入 xlsx
- 支持 .docx / .xlsx / .md / .txt 四种格式
- 用户指定关键词，标记重点关注文件
- 去重机制：型号+厂商归一化后对比
- 处理报告输出：新增/更新/跳过/失败
- 文档体系：PLAN.md / README.md / CHANGELOG.md
- 一键 `collect_hardware.bat` 双击运行

### 已测试
- 文件夹扫描 + 文本提取（含加密文件跳过）
- LLM 调用（qwen-max）识别硬件记录
- 去重合并到 xlsx（型号+厂商归一化，已通过 TSN 项目数据验证）
- 命令行参数和交互式两种输入模式
