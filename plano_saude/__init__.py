from __future__ import annotations

import sys
from pathlib import Path

LOCAL_VENDOR = Path(__file__).resolve().parent.parent / ".vendor"
if LOCAL_VENDOR.exists():
    vendor_path = str(LOCAL_VENDOR)
    if vendor_path not in sys.path:
        sys.path.insert(0, vendor_path)
