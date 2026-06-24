# 硬件选型资料搜集工具 — 代码审查报告

> 审查日期：2026-06-20
> 审查范围：`collect_hardware.py` (755行) + `collect_hardware.bat` + 配置文件
> 版本：v0.2.0

---

## 一、严重问题（必须修复）

### 1.1 `stats` 变量未定义就引用 — 运行时崩溃

**位置**：[collect_hardware.py:741](collect_hardware.py#L741)

当 `all_records` 为空时，`stats` 从未被赋值，但 `print_report` 引用了它：

```python
print_report(stats if all_records else {'new': 0, 'update': 0, 'skip': 0}, ...)
```

看似有 `if all_records` 保护，但若 `all_records` 为空，三元表达式右侧正常。**真正的问题在第 735-736 行**：

```python
if not all_records:
    print("  未识别到任何硬件设备信息。")
else:
    wb = ensure_xlsx()
    stats = merge_to_xlsx(wb, all_records)
```

如果 `all_records` 非空但 `merge_to_xlsx` 抛异常（如 xlsx 被占用），`stats` 仍为未定义。应提前初始化 `stats`。

**修复建议**：在循环开始前初始化 `stats = {'new': 0, 'update': 0, 'skip': 0}`。

---

### 1.2 API Key 硬编码在配置文件中，无安全保护

**位置**：[qa_config_qwen.json](qa_config_qwen.json)

```json
"qwen_api_key": "REDACTED"
```

API Key 明文存储在项目目录内。若项目上传到 Git 或共享给他人，Key 即泄露。

**修复建议**：
- 支持环境变量覆盖：`os.environ.get('QWEN_API_KEY')` 优先
- 将 `qa_config_qwen.json` 加入 `.gitignore`
- 提供 `qa_config_qwen.json.example` 模板（Key 填占位符）

---

### 1.3 重复变量声明 — `all_records` / `failed_files`

**位置**：[collect_hardware.py:616-617](collect_hardware.py#L616) 和 [collect_hardware.py:659-660](collect_hardware.py#L659)

```python
all_records = []      # 第 616 行
failed_files = []     # 第 617 行
# ... 中间定义了 process_single_file 函数 ...
all_records = []      # 第 659 行（重复）
failed_files = []     # 第 660 行（重复）
```

第二组赋值直接覆盖了第一组，而中间的 `process_single_file` 函数通过闭包引用了外层变量。虽然当前行为恰好正确（函数在赋值后才调用），但这是代码坏味道，容易在重构时引入 bug。

**修复建议**：删除第 659-660 行的重复声明。

---

## 二、设计问题（建议优化）

### 2.1 `build_prompt()` 函数是死代码

**位置**：[collect_hardware.py:347-393](collect_hardware.py#L347)

`build_prompt()` 定义了批量发送逻辑和 token 截断策略，但**从未被调用**。实际使用的是 `process_single_file()` 内联的 prompt。

死代码增加维护负担，且与实际 prompt 不同步。

**修复建议**：删除 `build_prompt()` 函数，或将其复用到 `process_single_file()` 中。

---

### 2.2 System Prompt 定义了两次且内容不同

**位置**：[collect_hardware.py:349-364](collect_hardware.py#L349) 和 [collect_hardware.py:629-644](collect_hardware.py#L629)

两处 prompt 内容存在差异：

| 字段 | `build_prompt` (死代码) | `process_single_file` (实际使用) |
|------|------------------------|----------------------------------|
| 更新日期 | 硬编码 `2026-06-14` | 动态 `datetime.now()` |
| 本地文件路径 | "填来源文件的相对路径" | "填文件名" |

**风险**：若日后复用 `build_prompt`，硬编码日期会导致提取结果日期错误。

**修复建议**：统一为一处，使用动态日期。

---

### 2.3 `.doc` 提取未正确关闭 Word COM 进程 — 进程泄漏

**位置**：[collect_hardware.py:281-295](collect_hardware.py#L281)

```python
word = win32com.client.Dispatch("Word.Application")
doc = word.Documents.Open(...)
text = doc.Content.Text
doc.Close()
word.Quit()
```

如果 `doc.Content.Text` 或 `doc.Close()` 抛异常，`word.Quit()` 不会执行，留下一个 **WORD.EXE 进程**。多次失败后系统会累积多个 Word 进程。

**修复建议**：使用 `try/finally` 或上下文管理器确保 `word.Quit()` 必定执行。

```python
word = win32com.client.Dispatch("Word.Application")
try:
    doc = word.Documents.Open(...)
    text = doc.Content.Text
    doc.Close()
finally:
    try:
        word.Quit()
    except Exception:
        pass
```

---

### 2.4 `normalize_key()` 对中文厂商名过度清洗

**位置**：[collect_hardware.py:476](collect_hardware.py#L476)

```python
v = re.sub(r'[^\x20-\x7e]', '', v)  # 去掉所有非 ASCII 字符
```

这会把中文厂商名（如"华为""中兴"）全部删掉，导致不同厂商生成相同的 key，**造成错误合并**。

例如："华为|交换机" 和 "Cisco|交换机" 的 key 都会变成 `|交换机`，被误判为同一设备。

**修复建议**：保留 CJK 字符，仅去除特殊符号：

```python
v = re.sub(r'[^\w\s\u4e00-\u9fff]', '', v)  # 保留字母、数字、中文
```

---

### 2.5 缺少 LLM 调用重试机制

**位置**：[collect_hardware.py:396-413](collect_hardware.py#L396)

`call_llm()` 无任何重试逻辑。网络波动或 API 限流（429 错误）时直接失败，该文件被跳过。

**修复建议**：加入指数退避重试（3次），仅对可恢复错误（网络超时、429/500/503）重试。

```python
import time

def call_llm(config, system_prompt, user_content, max_retries=3):
    for attempt in range(max_retries):
        try:
            # ... API 调用 ...
            return resp.choices[0].message.content
        except Exception as e:
            if attempt < max_retries - 1 and _is_retryable(e):
                time.sleep(2 ** attempt)
                continue
            raise
```

---

### 2.6 无并发处理 — 大文件夹耗时过长

当前逐文件串行调用 LLM。假设 100 个文件，每个文件 LLM 响应需 3 秒，总耗时约 5 分钟。

**修复建议**：使用 `concurrent.futures.ThreadPoolExecutor` 并发处理，控制并发数（如 3-5）以避免 API 限流。

---

## 三、代码质量问题

### 3.1 函数嵌套定义 `process_single_file`

**位置**：[collect_hardware.py:618-657](collect_hardware.py#L618)

`process_single_file` 定义在 `main()` 内部，依赖 `config`、`folder` 等闭包变量。这导致：
- 无法独立测试
- 闭包变量修改风险（如 `config` 被意外覆盖）
- 可读性下降

**修复建议**：提取为模块级函数，显式传参。

---

### 3.2 `extract_text` 异常处理过于宽泛

**位置**：[collect_hardware.py:230-246](collect_hardware.py#L230)

```python
except Exception as e:
    return f"[提取失败: {e}]"
```

所有异常被吞掉并返回字符串。这导致调用方只能通过字符串前缀判断失败，而非异常类型。

**修复建议**：定义自定义异常类，或至少记录 debug_log。

---

### 3.3 批处理参数传递未处理空格

**位置**：[collect_hardware.bat:40](collect_hardware.bat#L40)

```batch
python collect_hardware.py "%FOLDER%" "%KEYWORDS%"
```

`set /p` 读取的路径若包含空格，`"%FOLDER%"` 在 bat 中虽然加了引号，但 Python `sys.argv` 接收时可能因 bat 的展开方式出问题（特别是路径含 `&`、`%` 等特殊字符时）。

**修复建议**：在 bat 中使用更健壮的参数传递方式，或改用 Python 交互式输入作为默认。

---

### 3.4 `debug_log` 每次追加写入，无日志轮转

**位置**：[collect_hardware.py:27-29](collect_hardware.py#L27)

长期使用后 `_run_debug.log` 会无限增长。

**修复建议**：每次运行前清空日志，或限制文件大小（如仅保留最近 1000 行）。

---

### 3.5 缺少 `.gitignore`

项目目录无 `.gitignore`，以下文件容易被误提交：
- `qa_config_qwen.json`（含 API Key）
- `_folder_history.json`（含用户文件夹路径）
- `_run_debug.log`（调试日志）
- `__pycache__/`（字节码缓存）
- `硬件选型资料库.xlsx`（用户数据）

---

### 3.6 `import_paths_from_xlsx()` 仅在交互模式下执行

**位置**：[collect_hardware.py:586](collect_hardware.py#L586)

通过命令行参数（`sys.argv`）运行时不会执行路径导入，导致历史记录功能在自动化场景下失效。

---

## 四、健壮性问题

### 4.1 xlsx 文件被占用时无提示

如果 Excel 正在打开 `硬件选型资料库.xlsx`，`openpyxl.load_workbook()` 会抛异常，但 `ensure_xlsx()` 的错误处理不够明确。

**修复建议**：捕获 `PermissionError`，给出明确提示"请先关闭 Excel 中的资料库文件"。

---

### 4.2 LLM 返回的 JSON 字段数量不一致时无校验

**位置**：[collect_hardware.py:416-441](collect_hardware.py#L416)

`parse_llm_response` 只检查是否为列表，不校验每个元素是否有 14 个字段。字段数量不一致时 `merge_to_xlsx` 会因索引越界崩溃。

**修复建议**：在 `parse_llm_response` 中过滤掉字段数不足的记录。

---

### 4.3 单文件 30MB 上限对 `.docx` 未生效

**位置**：[collect_hardware.py:206](collect_hardware.py#L206)

```python
if ext not in ('.pdf', '.docx', '.doc') and fpath.stat().st_size > MAX_FILE_SIZE:
```

`.docx` 和 `.doc` 被排除在大小检查之外。但 markitdown 处理超大 docx 时可能消耗大量内存。

**修复建议**：对 `.docx` 也设置合理上限（如 50MB），或在提取时分段处理。

---

### 4.4 `_extract_pdf` 重复导入 markitdown

**位置**：[collect_hardware.py:332](collect_hardware.py#L332)

`_extract_docx` 和 `_extract_pdf` 都 `from markitdown import MarkItDown`，每次调用都执行 import。虽然 Python 有缓存，但重复导入语义不清晰。

**修复建议**：在模块顶部统一导入，或在首次使用时延迟导入并缓存到模块变量。

---

## 五、优化建议汇总

| 优先级 | 问题 | 影响 | 工作量 |
|--------|------|------|--------|
| P0 | `stats` 未初始化 | 空结果时潜在崩溃 | 5 min |
| P0 | API Key 明文泄露 | 安全风险 | 30 min |
| P0 | `normalize_key` 删除中文 | 错误合并设备 | 10 min |
| P1 | `.doc` Word 进程泄漏 | 系统资源耗尽 | 15 min |
| P1 | System Prompt 重复且不同步 | 维护困难 | 15 min |
| P1 | 删除死代码 `build_prompt` | 代码清晰度 | 5 min |
| P1 | 删除重复变量声明 | 代码清晰度 | 5 min |
| P1 | 添加 LLM 重试机制 | 网络容错 | 30 min |
| P2 | 添加 `.gitignore` | 防误提交 | 5 min |
| P2 | `process_single_file` 提取为模块级 | 可测试性 | 20 min |
| P2 | LLM 返回字段数校验 | 防崩溃 | 10 min |
| P2 | 并发处理提升速度 | 性能 | 1 hr |
| P3 | debug_log 日志轮转 | 磁盘占用 | 10 min |
| P3 | xlsx 被占用提示 | 用户体验 | 10 min |
| P3 | bat 参数空格处理 | 健壮性 | 15 min |

---

## 六、快速修复清单（可立即执行）

1. 在 `main()` 开头添加 `stats = {'new': 0, 'update': 0, 'skip': 0}`
2. 删除第 659-660 行重复声明
3. 删除 `build_prompt()` 函数（第 347-393 行）
4. `normalize_key()` 中保留中文字符
5. `_extract_doc()` 中加 `try/finally` 确保 `word.Quit()`
6. 创建 `.gitignore`
