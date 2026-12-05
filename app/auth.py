"""Đăng nhập tối thiểu cho demo."""
import hashlib
import hmac
import secrets
import time

from fastapi import Cookie, HTTPException

from . import config, db

SESSION_IDLE = 30 * 60
ALL_ROLES = ("lanh_dao", "van_phong")
# ponytail: session trong RAM, khởi động lại là mất; bản thực nghiệm lưu DB.
_sessions: dict[str, dict] = {}

DEMO_USERS = [
    ("nhan", "Trần Thị Nhân", "Chánh Văn phòng HĐND & UBND", "van_phong", "chị"),
    ("vi", "Trịnh Đình Vi", "Công chức Tư pháp – Hộ tịch", "chuyen_mon", "anh"),
    ("lanhdao", "Lãnh đạo UBND xã", "Lãnh đạo UBND xã", "lanh_dao", "đồng chí"),
]


def hash_password(password: str, salt: bytes | None = None) -> str:
    salt = salt or secrets.token_bytes(16)
    return salt.hex() + "$" + hashlib.scrypt(password.encode(), salt=salt, n=2**14, r=8, p=1).hex()


def verify_password(password: str, stored: str) -> bool:
    salt, _ = stored.split("$", 1)
    return hmac.compare_digest(hash_password(password, bytes.fromhex(salt)), stored)


def seed_users() -> None:
    if not config.DEMO_PASSWORD:
        raise RuntimeError("Thiếu DEMO_PASSWORD trong .env")
    for username, name, dept, role, call in DEMO_USERS:
        db.upsert_user(username, hash_password(config.DEMO_PASSWORD), name, dept, role, call)


def login(username: str, password: str) -> str | None:
    user = db.user_by_name(username)
    if not user or not verify_password(password, user["pass_hash"]):
        return None
    token = secrets.token_urlsafe(32)
    _sessions[token] = {"uid": user["id"], "at": time.time()}
    return token


def logout(token: str | None) -> None:
    _sessions.pop(token or "", None)


def current_user(govexa_session: str | None = Cookie(default=None)):
    s = _sessions.get(govexa_session or "")
    if not s or time.time() - s["at"] > SESSION_IDLE:
        raise HTTPException(401, "Chưa đăng nhập")
    s["at"] = time.time()
    return db.user_by_id(s["uid"])


def can_run(user, meta) -> bool:
    return user["role"] in meta["roles"]


def can_access(user, run) -> bool:
    return run is not None and (user["role"] in ALL_ROLES or run["user_id"] == user["id"])
