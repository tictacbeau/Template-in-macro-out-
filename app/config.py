"""
Application-wide paths and persistent configuration (payers.json).
"""

import os
import json
import sys
from typing import List

from app.models import PayerConfig

# Base directory: exe folder (portable) or script folder (dev)
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

CONFIG_DIR = os.path.join(BASE_DIR, "config")
CONFIG_FILE = os.path.join(CONFIG_DIR, "payers.json")
APP_TITLE = "Template-in-Macro-Out"
APP_VERSION = "1.0.0"


def ensure_config_dir():
    os.makedirs(CONFIG_DIR, exist_ok=True)


def load_payers() -> List[PayerConfig]:
    ensure_config_dir()
    if not os.path.exists(CONFIG_FILE):
        return []
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return [PayerConfig.from_dict(d) for d in data.get("payers", [])]
    except Exception:
        return []


def save_payers(payers: List[PayerConfig]):
    ensure_config_dir()
    data = {"payers": [p.to_dict() for p in payers]}
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
