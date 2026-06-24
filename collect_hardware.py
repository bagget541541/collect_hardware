"""
硬件选型资料自动搜集工具 — 入口文件
扫描指定文件夹中的技术文档，提取硬件设备信息，整理到硬件选型资料库.xlsx

用法：
  python collect_hardware.py "D:\文件夹" "关键词"
  python collect_hardware.py --force   # 强制重新扫描所有文件
"""
import sys
from pathlib import Path

# 控制台编码适配
try:
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(errors='replace')
        sys.stderr.reconfigure(errors='replace')
except Exception:
    pass

# 将项目根目录加入 sys.path，确保 lib/ 包可导入
_root = Path(__file__).parent
if str(_root) not in sys.path:
    sys.path.insert(0, str(_root))

# ─── 日志配置（在导入其他模块前初始化）────────────────
import logging
logger = logging.getLogger('collect_hardware')
logging.basicConfig(
    level=logging.INFO,
    format='[%(asctime)s] %(levelname)s %(message)s',
    datefmt='%H:%M:%S',
    handlers=[
        logging.FileHandler(_root / "_run_debug.log", mode='a', encoding='utf-8'),
        logging.StreamHandler(sys.stdout)
    ]
)
for h in logger.handlers:
    if isinstance(h, logging.StreamHandler):
        h.setLevel(logging.WARNING)
logger.setLevel(logging.INFO)
logger.info("=== 启动 ===")

# ─── 导入业务逻辑模块 ─────────────────────────────────
from lib.cli import main

# ─── 入口 ──────────────────────────────────────────────
if __name__ == '__main__':
    while True:
        main()
        try:
            ans = input("\n  [MENU] Press Enter to continue with another directory, or 'q' to quit: ").strip()
        except (EOFError, KeyboardInterrupt):
            ans = 'q'
        if ans.lower() == 'q':
            print("  再见！")
            break
