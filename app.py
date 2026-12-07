# -*- coding: utf-8 -*-
"""
云端入口（供在线演示环境启动用）：监听 $PORT，绑定 0.0.0.0。
本地使用请用 03_应用/run.py（会绑定 127.0.0.1 并自动打开浏览器）。
作者标识：学号 ________ / 姓名 ________
"""
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "03_应用"))

from dq.server import serve   # noqa: E402

if __name__ == "__main__":
    serve(host="0.0.0.0", port=int(os.environ.get("PORT", "8765")), open_browser=False)
