# -*- coding: utf-8 -*-
"""项目进销项发票管理 — 独立启动入口。"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
APP = ROOT / "app"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from project.ui import main  # noqa: E402

if __name__ == "__main__":
    main()
