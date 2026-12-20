#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""xlsx 构建器选择。

- 桌面端（本机装有 WorkBuddy 且 editor_sdk 在运行）：沿用 buildxlsx.mjs（原链路，不改变行为）
- 服务器 / Docker / NAS（无 editor_sdk）：spec.mjs → spec2json.mjs → openpyxl 便携构建器
  （build_xlsx.py），输出同一份 spec 对应的工作簿。

可用环境变量 KIKI_XLSX_BUILDER 强制指定：auto（默认）| editor_sdk | openpyxl
"""
import glob
import os
import shutil
import socket
import subprocess
import sys
import tempfile
from urllib.parse import urlparse

HERE = os.path.dirname(os.path.abspath(__file__))
SPEC2JSON = os.path.join(HERE, "spec2json.mjs")
BUILD_XLSX = os.path.join(HERE, "build_xlsx.py")
BUILDXLSX_MJS = os.path.join(HERE, "buildxlsx.mjs")


def find_node():
    exe = os.environ.get("KIKI_NODE") or shutil.which("node")
    if exe:
        return exe
    cands = sorted(glob.glob(os.path.expanduser(
        "~/.workbuddy/binaries/node/platforms/*/versions/*/bin/node")))
    return cands[-1] if cands else "node"


def _engine_url():
    url = (os.environ.get("TENCENT_DOCS_LOCAL_MCP") or os.environ.get("SHEET_LOCAL_UPSTREAM_URL") or "").strip()
    if url:
        return url
    try:
        port = open(os.path.expanduser("~/.workbuddy/tencent-docs-engine.port"), encoding="utf-8").read().strip()
        if port.isdigit():
            return f"http://127.0.0.1:{port}/mcp"
    except OSError:
        pass
    return "http://127.0.0.1:39099/mcp"


def editor_sdk_reachable():
    """editor_sdk 端口可连上才认为桌面引擎可用（与 buildxlsx.mjs 的地址解析顺序一致）。"""
    try:
        u = urlparse(_engine_url())
        with socket.create_connection((u.hostname or "127.0.0.1", u.port or 80), timeout=1.0):
            return True
    except OSError:
        return False


def pick_builder():
    mode = (os.environ.get("KIKI_XLSX_BUILDER") or "auto").strip().lower()
    if mode in ("openpyxl", "python"):
        return "openpyxl"
    if mode in ("editor_sdk", "engine"):
        return "editor_sdk"
    return "editor_sdk" if editor_sdk_reachable() else "openpyxl"


def build(spec_path, out_xlsx, run, env=None):
    """把 spec 构建为 xlsx。run(cmd, env=None) 负责执行子进程并在失败时抛错。"""
    node = find_node()
    builder = pick_builder()
    if builder == "editor_sdk":
        run([node, BUILDXLSX_MJS, spec_path, out_xlsx], env=env)
        return builder
    tmp = tempfile.NamedTemporaryFile(prefix="kiki_spec_", suffix=".json", delete=False)
    json_path = tmp.name
    tmp.close()
    try:
        run([node, SPEC2JSON, spec_path, json_path], env=env)
        run([sys.executable, BUILD_XLSX, json_path, out_xlsx], env=env)
    finally:
        try:
            os.remove(json_path)
        except OSError:
            pass
    return builder
