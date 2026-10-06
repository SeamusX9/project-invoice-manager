# -*- coding: utf-8 -*-
"""启动入口（开发 / 打包共用）。"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
APP = ROOT / "app"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from main import main  # noqa: E402

if __name__ == "__main__":
    main()
