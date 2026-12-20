#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Kiki 的工具箱 · 登录鉴权（本地文件存储，仅本机 127.0.0.1 使用）

- 支持多账号：账号表存在 workbench/auth.json（{"version":2,"accounts":{用户名:{salt,hash,...}}}）
  每个账号独立随机盐 + PBKDF2-HMAC-SHA256 哈希，不存明文密码
- 会话 token 存在 workbench/sessions.json（默认 12 小时过期，服务重启不掉登录）
- 首次启动自动创建默认账号：kiki / kiki2026（可用 tools/set_login.py 修改）
- 兼容旧版单账号 auth.json（{username, salt, hash} 结构），首次读取时自动升级为多账号结构
- 新账号可在登录页「注册新账号」自助注册（auth_mod.register）
"""
import copy
import hashlib
import hmac
import json
import os
import secrets
import threading
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
# 运行数据目录：默认 workbench/；自托管/容器设置 KIKI_HOME=/data 时改用持久化目录
_HOME_ENV = (os.environ.get("KIKI_HOME") or "").strip()
_DATA_DIR = Path(_HOME_ENV).expanduser().resolve() if _HOME_ENV else (ROOT / "workbench")
AUTH_FILE = _DATA_DIR / "auth.json"
SESSIONS_FILE = _DATA_DIR / "sessions.json"

COOKIE_NAME = "kiki_session"
SESSION_TTL = 12 * 3600          # 会话有效期：12 小时
ITERATIONS = 200_000             # PBKDF2 迭代次数
DEFAULT_USERNAME = "kiki"
DEFAULT_PASSWORD = "kiki2026"
AUTH_VERSION = 2                 # 2 = 多账号结构
MIN_USER_LEN = 2
MIN_PWD_LEN = 4
MAX_USER_LEN = 32
MAX_PWD_LEN = 128

_LOCK = threading.RLock()


def _hash(password: str, salt_hex: str, iterations: int = ITERATIONS) -> str:
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), bytes.fromhex(salt_hex), int(iterations)
    ).hex()


def _atomic_write(path: Path, data: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    try:
        os.chmod(tmp, 0o600)
    except OSError:
        pass
    os.replace(tmp, path)


def _now() -> str:
    return time.strftime("%Y-%m-%d %H:%M:%S")


# ------------------------------------------------------------------ 账号表读写
def _new_record(password: str, created_at: str = "") -> dict:
    salt = secrets.token_hex(16)
    now = _now()
    return {
        "salt": salt,
        "hash": _hash(password, salt),
        "iterations": ITERATIONS,
        "created_at": created_at or now,
        "updated_at": now,
    }


def _read_raw() -> dict:
    try:
        raw = json.loads(AUTH_FILE.read_text(encoding="utf-8"))
        return raw if isinstance(raw, dict) else {}
    except Exception:
        return {}


def _accounts_from_raw(raw: dict) -> dict:
    """把 auth.json 内容解析成 {用户名: 记录}；兼容旧版单账号结构。"""
    accs = raw.get("accounts")
    if isinstance(accs, dict):
        out = {}
        for name, rec in accs.items():
            if isinstance(rec, dict) and rec.get("salt") and rec.get("hash"):
                out[str(name)] = {
                    "salt": rec["salt"],
                    "hash": rec["hash"],
                    "iterations": rec.get("iterations") or ITERATIONS,
                    "created_at": rec.get("created_at") or rec.get("updated_at") or "",
                    "updated_at": rec.get("updated_at") or "",
                }
        return out
    # 旧版单账号格式 {username, salt, hash, iterations, updated_at}
    if raw.get("username") and raw.get("salt") and raw.get("hash"):
        return {str(raw["username"]): {
            "salt": raw["salt"],
            "hash": raw["hash"],
            "iterations": raw.get("iterations") or ITERATIONS,
            "created_at": raw.get("updated_at") or "",
            "updated_at": raw.get("updated_at") or "",
        }}
    return {}


def _save_accounts(accs: dict):
    _atomic_write(AUTH_FILE, {"version": AUTH_VERSION, "accounts": accs})


def ensure_ready():
    """auth.json 不存在时按默认账号创建；旧版单账号结构或损坏文件自动修复/升级。"""
    with _LOCK:
        if not AUTH_FILE.is_file():
            _save_accounts({DEFAULT_USERNAME: _new_record(DEFAULT_PASSWORD)})
            return
        raw = _read_raw()
        accs = _accounts_from_raw(raw)
        if not accs:
            # 文件损坏：重建默认账号
            _save_accounts({DEFAULT_USERNAME: _new_record(DEFAULT_PASSWORD)})
        elif raw.get("version") != AUTH_VERSION or not isinstance(raw.get("accounts"), dict):
            # 旧版单账号：原地升级为多账号结构（保留原用户名与密码哈希）
            _save_accounts(accs)


def load_accounts() -> dict:
    ensure_ready()
    with _LOCK:
        return copy.deepcopy(_accounts_from_raw(_read_raw()))


def account_names() -> list:
    return sorted(load_accounts().keys())


def load_auth() -> dict:
    """兼容旧调用：返回主账号（默认账号 kiki 优先）的记录，并附带 username / accounts。"""
    accs = load_accounts()
    name = DEFAULT_USERNAME if DEFAULT_USERNAME in accs else (sorted(accs.keys())[0] if accs else "")
    rec = dict(accs.get(name, {}))
    rec["username"] = name
    rec["accounts"] = sorted(accs.keys())
    return rec


def _find_existing(accs: dict, username: str):
    """按不区分大小写查重，返回已存在的用户名或 None。"""
    low = username.lower()
    for name in accs:
        if name.lower() == low:
            return name
    return None


# ------------------------------------------------------------------ 校验 / 登录 / 注册
def validate_new(username: str, password: str):
    """校验待设置的用户名/密码，返回错误文案或 None。"""
    if len(username) < MIN_USER_LEN or len(username) > MAX_USER_LEN:
        return f"用户名长度需在 {MIN_USER_LEN}–{MAX_USER_LEN} 个字符之间"
    if any(ch.isspace() for ch in username):
        return "用户名不能包含空格"
    if len(password) < MIN_PWD_LEN or len(password) > MAX_PWD_LEN:
        return f"密码长度需在 {MIN_PWD_LEN}–{MAX_PWD_LEN} 个字符之间"
    return None


def _validate_username(username: str):
    if len(username) < MIN_USER_LEN or len(username) > MAX_USER_LEN:
        return f"用户名长度需在 {MIN_USER_LEN}–{MAX_USER_LEN} 个字符之间"
    if any(ch.isspace() for ch in username):
        return "用户名不能包含空格"
    return None


def verify(username: str, password: str) -> bool:
    username = str(username or "")
    password = str(password or "")
    accs = load_accounts()
    rec = accs.get(username)
    if not rec:
        # 用户名不存在也做一次等价哈希，避免通过响应时间探测账号是否存在
        _hash(password, "00" * 16, ITERATIONS)
        return False
    calc = _hash(password, rec["salt"], rec.get("iterations") or ITERATIONS)
    return bool(hmac.compare_digest(calc.encode("ascii"), str(rec["hash"]).encode("ascii")))


def register(username: str, password: str):
    """自助注册新账号。成功返回 (True, None)，失败返回 (False, 错误文案)。"""
    username = (username or "").strip()
    password = password or ""
    err = validate_new(username, password)
    if err:
        return False, err
    with _LOCK:
        accs = load_accounts()
        if _find_existing(accs, username):
            return False, "该用户名已被注册，请换一个或直接登录"
        accs[username] = _new_record(password)
        _save_accounts(accs)
    return True, None


def set_credentials(username: str, password: str):
    """命令行重设/新增账号密码（tools/set_login.py 用）；成功后清空全部旧会话。返回 (ok, error)。"""
    username = (username or "").strip()
    password = password or ""
    err = validate_new(username, password)
    if err:
        return False, err
    with _LOCK:
        accs = load_accounts()
        old = accs.get(username) or {}
        accs[username] = _new_record(password, created_at=old.get("created_at") or "")
        _save_accounts(accs)
        _save_sessions({})
    return True, None


def change_credentials(current_password: str, new_username: str, new_password: str,
                       keep_token: str = "", username: str = ""):
    """已登录状态下修改当前账号：当前密码必填；新用户名/新密码留空表示不改。

    返回 (ok, error, username)。
    """
    with _LOCK:
        accs = load_accounts()
        cur_name = username if username in accs else (
            DEFAULT_USERNAME if DEFAULT_USERNAME in accs else (sorted(accs.keys())[0] if accs else "")
        )
        rec = accs.get(cur_name)
        if not rec:
            return False, "当前账号不存在", cur_name
        calc = _hash(current_password or "", rec["salt"], rec.get("iterations") or ITERATIONS)
        if not hmac.compare_digest(calc.encode("ascii"), str(rec["hash"]).encode("ascii")):
            return False, "当前密码不正确", cur_name

        new_username = (new_username or "").strip()
        target = new_username or cur_name
        clash = _find_existing(accs, target)
        if clash and clash != cur_name:
            return False, "该用户名已被其他账号使用", cur_name

        if not new_password:
            if target == cur_name:
                return False, "新用户名和新密码不能同时留空", cur_name
            # 仅改用户名：沿用旧密码哈希（无需明文）
            moved = dict(rec)
            moved["updated_at"] = _now()
            accs[target] = moved
            del accs[cur_name]
            _save_accounts(accs)
            _reassign_sessions(cur_name, target, keep_token)
            return True, None, target

        err = validate_new(target, new_password)
        if err:
            return False, err, cur_name
        accs[target] = _new_record(new_password, created_at=rec.get("created_at") or "")
        if target != cur_name:
            del accs[cur_name]
        _save_accounts(accs)
        _reassign_sessions(cur_name, target, keep_token, drop_others=True)
        return True, None, target


# ------------------------------------------------------------------ 会话
def _load_sessions() -> dict:
    try:
        data = json.loads(SESSIONS_FILE.read_text(encoding="utf-8"))
        toks = data.get("tokens") if isinstance(data, dict) else {}
    except Exception:
        toks = {}
    if not isinstance(toks, dict):
        toks = {}
    now = time.time()
    return {t: v for t, v in toks.items() if isinstance(v, dict) and float(v.get("expires") or 0) > now}


def _save_sessions(toks: dict):
    _atomic_write(SESSIONS_FILE, {"tokens": toks})


def create_session(username: str) -> str:
    token = secrets.token_urlsafe(32)
    with _LOCK:
        toks = _load_sessions()
        toks[token] = {"username": username, "expires": time.time() + SESSION_TTL,
                       "created": _now()}
        _save_sessions(toks)
    return token


def session_user(token: str):
    if not token:
        return None
    with _LOCK:
        toks = _load_sessions()
        rec = toks.get(token)
    return rec.get("username") if rec else None


def revoke(token: str):
    if not token:
        return
    with _LOCK:
        toks = _load_sessions()
        if token in toks:
            toks.pop(token, None)
            _save_sessions(toks)


def revoke_all(keep_token: str = ""):
    with _LOCK:
        if keep_token:
            toks = _load_sessions()
            rec = toks.get(keep_token)
            _save_sessions({keep_token: rec} if rec else {})
        else:
            _save_sessions({})


def _reassign_sessions(old_user: str, new_user: str, keep_token: str = "", drop_others: bool = False):
    with _LOCK:
        toks = _load_sessions()
        out = {}
        for t, rec in toks.items():
            if drop_others and t != keep_token:
                continue
            if rec.get("username") == old_user:
                rec = dict(rec)
                rec["username"] = new_user
            out[t] = rec
        _save_sessions(out)
