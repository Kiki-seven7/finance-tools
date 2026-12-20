#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""重设「Kiki 的工具箱」登录用户名与密码。

用法：
  python tools/set_login.py                     交互式输入（密码不回显）
  python tools/set_login.py <用户名> <密码>      直接设置
  python tools/set_login.py --show              查看当前用户名（不显示密码）

生效后所有已登录的会话都会失效，需要用新账号重新登录。
"""
import argparse
import getpass
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "workbench"))
import auth as auth_mod  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description="设置 Kiki 的工具箱 登录用户名与密码")
    ap.add_argument("username", nargs="?")
    ap.add_argument("password", nargs="?")
    ap.add_argument("--show", action="store_true", help="只显示当前用户名")
    args = ap.parse_args()

    auth_mod.ensure_ready()
    rec = auth_mod.load_auth()
    if args.show:
        names = auth_mod.account_names()
        others = [n for n in names if n != rec["username"]]
        extra = f"；其他账号：{', '.join(others)}" if others else ""
        print(f"已注册账号 {len(names)} 个，主账号: {rec['username']}（最后更新 {rec.get('updated_at', '—')}{extra}；密码不可见）")
        return 0

    username = args.username if args.username is not None else input(f"新用户名 [{rec['username']}]: ").strip() or rec["username"]
    if args.password is not None:
        password = args.password
    else:
        p1 = getpass.getpass("新密码（至少 4 位）: ")
        p2 = getpass.getpass("再输一次确认: ")
        if p1 != p2:
            print("两次输入的密码不一致，未修改。")
            return 1
        password = p1

    ok, err = auth_mod.set_credentials(username, password)
    if not ok:
        print(f"设置失败: {err}")
        return 1
    print(f"已更新登录账号：用户名 {username}（旧会话已全部失效，请重新登录）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
