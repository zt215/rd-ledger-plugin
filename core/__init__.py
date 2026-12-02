# -*- coding: utf-8 -*-
"""分摊表 → 辅助账 的业务逻辑。

约定（与平台模板一致）：
  1. 纯 Python，不 import PySide6/PyQt/tkinter，不依赖桌面环境；
  2. 不碰 Flask（不 import request/session），方便命令行与自测复用。
"""
