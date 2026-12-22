# -*- coding: utf-8 -*-
"""Vercel / repo-root entrypoint for the plastic bottles monitor."""
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

MONITOR = Path(__file__).resolve().parent / "monitor"
if str(MONITOR) not in sys.path:
    sys.path.insert(0, str(MONITOR))

_spec = importlib.util.spec_from_file_location("plastic_monitor_app", MONITOR / "app.py")
_module = importlib.util.module_from_spec(_spec)
assert _spec.loader is not None
_spec.loader.exec_module(_module)
app = _module.app
