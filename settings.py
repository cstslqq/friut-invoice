# settings.py
"""本地设置持久化：%AppData%/FruitInvoice/settings.json"""
import json
import os
import threading
from pathlib import Path

_settings_lock = threading.Lock()
_settings_cache = None

DEFAULT_SETTINGS = {
    "auto_check_update": True,
}


def get_settings_path() -> Path:
    """优先 %AppData%/FruitInvoice，失败回退 ~/.FruitInvoice"""
    appdata = os.getenv("APPDATA")
    if appdata:
        base = Path(appdata) / "FruitInvoice"
    else:
        base = Path.home() / ".FruitInvoice"
    try:
        base.mkdir(parents=True, exist_ok=True)
    except Exception:
        base = Path.home() / ".FruitInvoice"
        base.mkdir(parents=True, exist_ok=True)
    return base / "settings.json"


def load_settings() -> dict:
    global _settings_cache
    with _settings_lock:
        if _settings_cache is not None:
            return _settings_cache
        path = get_settings_path()
        result = dict(DEFAULT_SETTINGS)
        if path.exists():
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    result.update(data)
            except Exception:
                pass
        _settings_cache = result
        return result


def save_settings(data: dict) -> bool:
    global _settings_cache
    with _settings_lock:
        merged = dict(DEFAULT_SETTINGS)
        merged.update(data)
        path = get_settings_path()
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(merged, f, ensure_ascii=False, indent=2)
            _settings_cache = merged
            return True
        except Exception:
            _settings_cache = merged
            return False


def get(key: str, default=None):
    return load_settings().get(key, default)


def set_value(key: str, value) -> bool:
    data = dict(load_settings())
    data[key] = value
    return save_settings(data)