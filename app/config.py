"""Cấu hình đọc từ .env. Biến môi trường thật được ưu tiên hơn file."""
import os
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"

_env = ROOT / ".env"
if _env.exists():
    for line in _env.read_text(encoding="utf-8").splitlines():
        if "=" in line and not line.lstrip().startswith("#"):
            k, v = line.split("=", 1)
            os.environ.setdefault(k.strip(), v.strip())


def get(name: str, default: str = "") -> str:
    return os.environ.get(name, default)


DATABASE_URL = get("DATABASE_URL")
LLM_BASE_URL = get("LLM_BASE_URL")
LLM_MODEL = get("LLM_MODEL")
LLM_FALLBACK_MODEL = get("LLM_FALLBACK_MODEL")
LLM_API_KEY = get("LLM_API_KEY")
DEMO_PASSWORD = get("DEMO_PASSWORD")
RUN_TIMEOUT = int(get("RUN_TIMEOUT", "300"))


def mock_mode() -> bool:
    return get("MOCK_MODE", "0") == "1"


def is_external(url: str | None = None) -> bool:
    """LLM ngoài là mọi host không nằm trong danh sách nội bộ."""
    host = urlparse(url if url is not None else get("LLM_BASE_URL")).hostname or ""
    internal = {h.strip() for h in get("LLM_INTERNAL_HOSTS", "localhost,127.0.0.1").split(",")}
    return host not in internal


def assert_data_allowed() -> None:
    """Chặn gửi dữ liệu không phải giả lập ra API ngoài."""
    if is_external() and get("DATA_MODE") != "synthetic":
        raise RuntimeError("Từ chối gọi API ngoài: DATA_MODE phải là 'synthetic'.")


def mode() -> str:
    if mock_mode():
        return "mock"
    return "external" if is_external() else "internal"
