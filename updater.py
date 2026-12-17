# updater.py
"""版本检查（纯 Python，无 Qt 依赖，便于单测）"""
import json
import urllib.request
from dataclasses import dataclass
from typing import Optional

GITCODE_REPO_URL = "https://gitcode.com/cstslqq/friut-invoice"
DEFAULT_DOWNLOAD_URL = GITCODE_REPO_URL + "/releases"
UPDATE_CHECK_URL = "https://raw.gitcode.com/cstslqq/friut-invoice/raw/rapid-ocr/version.json"


@dataclass
class UpdateInfo:
    version: str
    download_url: str = DEFAULT_DOWNLOAD_URL
    release_notes: str = ""


def parse_version(v: str) -> tuple:
    """'1.1' / 'v1.1.0' → (1, 1, 0)，不足三位补零"""
    parts = str(v).strip().lstrip("vV").split(".")
    nums = []
    for p in parts:
        try:
            nums.append(int(p))
        except Exception:
            nums.append(0)
    while len(nums) < 3:
        nums.append(0)
    return tuple(nums[:3])


def check_for_update(current_version: str) -> Optional[UpdateInfo]:
    """
    远端版本 > 当前版本时返回 UpdateInfo，否则返回 None。
    所有异常静默返回 None，绝不抛出、不写 UI。
    """
    try:
        req = urllib.request.Request(
            UPDATE_CHECK_URL,
            headers={"User-Agent": f"FruitInvoice/{current_version}"},
        )
        with urllib.request.urlopen(req, timeout=3) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None

    remote = str(data.get("version", "")).strip()
    if not remote:
        return None
    if parse_version(remote) <= parse_version(current_version):
        return None

    return UpdateInfo(
        version=remote,
        download_url=str(data.get("download_url") or DEFAULT_DOWNLOAD_URL),
        release_notes=str(data.get("release_notes") or ""),
    )