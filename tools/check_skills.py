#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""工作台技能清单预检（生成/启动工作台前必须先跑）

校验每个功能入口绑定的 skill 是否已在本机 ~/.workbuddy/skills 中存在：
  - skill 目录存在
  - SKILL.md 存在
  - 入口脚本存在
  - 运行依赖 openpyxl 可用
结果写入 workbench/skill_manifest.json；任一缺失则退出码 1。
"""
import datetime
import glob
import json
import os
import shutil
import socket
import sys
import urllib.error
import urllib.request
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent.parent
# 技能目录优先级：KIKI_SKILLS_DIR > 仓库内置 workbench/vendor/skills > 本机 ~/.workbuddy/skills
_VENDOR_SKILLS = ROOT / "workbench" / "vendor" / "skills"
_ENV_SKILLS = (os.environ.get("KIKI_SKILLS_DIR") or "").strip()
if _ENV_SKILLS:
    SKILLS_DIR = Path(_ENV_SKILLS).expanduser().resolve()
elif _VENDOR_SKILLS.is_dir():
    SKILLS_DIR = _VENDOR_SKILLS
else:
    SKILLS_DIR = Path.home() / ".workbuddy" / "skills"
# 运行数据目录（与 server.py / auth.py 一致）：默认 workbench/；容器设置 KIKI_HOME=/data
_HOME_ENV = (os.environ.get("KIKI_HOME") or "").strip()
_DATA_DIR = Path(_HOME_ENV).expanduser().resolve() if _HOME_ENV else (ROOT / "workbench")
MANIFEST = _DATA_DIR / "skill_manifest.json"

REGISTRY = [
    {
        "id": "accrual",
        "entry": "收入成本计提",
        "skill": "accrual-income-cost",
        "script": "scripts/generate.py",
        "formats": [".xlsx", ".xlsm"],
        "csv_supported": False,
    },
    {
        "id": "kiki",
        "entry": "流水凭证导入",
        "skill": "liushui-voucher-import-kiki",
        "script": "scripts/build_voucher_template.py",
        "formats": [".xlsx", ".xlsm", ".csv"],
        "csv_supported": True,
    },
    {
        "id": "journal",
        "entry": "金蝶日记账导入",
        "skill": "kingdee-journal-import",
        "script": "scripts/build_journal_import.py",
        "formats": [".xlsx", ".xlsm", ".csv"],
        "csv_supported": True,
    },
    {
        "id": "hk",
        "entry": "HK往来生成",
        "skill": "hk-dealings",
        "script": "scripts/run.py",
        "formats": [".xlsx", ".xlsm"],
        "csv_supported": False,
        "needs_node": True,
        "needs_editor_sdk": True,
    },
    {
        "id": "vn",
        "entry": "越南发票提取",
        "skill": "vn-invoice-extract",
        "script": "scripts/run.py",
        "formats": [".pdf", ".zip"],
        "csv_supported": False,
        "input_mode": "folder",          # 输入是付款根目录（内含多个付款流水文件夹 / PDF）
        "needs_node": True,
        "needs_editor_sdk": True,
        "needs_pdf_engine": True,
    },
]


def check_deps():
    try:
        import openpyxl  # noqa: F401
        return True, openpyxl.__version__
    except Exception as exc:  # pragma: no cover
        return False, str(exc)


def check_pymupdf():
    """返回 (是否可用, 版本)。PyMuPDF 是 Linux/容器里 PDF 文本提取 + OCR 渲染的后端。"""
    try:
        import pymupdf  # type: ignore
        return True, getattr(pymupdf, "VersionBind", "ok")
    except Exception:
        try:
            import fitz  # type: ignore
            return True, getattr(fitz, "VersionBind", "ok")
        except Exception as exc:  # pragma: no cover
            return False, str(exc)


def check_tesseract():
    """返回 tesseract 可执行文件路径或空串（扫描件 OCR 可选依赖）。"""
    exe = os.environ.get("KIKI_TESSERACT") or shutil.which("tesseract")
    return exe or ""


def find_node():
    """定位 node：先 PATH，再 WorkBuddy 内置 node 目录。"""
    exe = shutil.which("node")
    if exe:
        return exe
    cands = sorted(glob.glob(str(Path.home() / ".workbuddy" / "binaries" / "node" / "platforms" / "*" / "versions" / "*" / "bin" / "node")))
    return cands[-1] if cands else None


def editor_sdk_url():
    url = (os.environ.get("TENCENT_DOCS_LOCAL_MCP") or "").strip()
    if url:
        return url
    try:
        port = (Path.home() / ".workbuddy" / "tencent-docs-engine.port").read_text(encoding="utf-8").strip()
        if port.isdigit():
            return f"http://127.0.0.1:{port}/mcp"
    except Exception:
        pass
    return "http://127.0.0.1:39099/mcp"


def find_pdf_engine():
    """定位 workbuddy-pdf 引擎 run.sh（越南发票提取需要它做 PDF 文本提取）。"""
    cands = [
        os.environ.get("WORKBUDDY_PDF_RUN", ""),
        "/Applications/WorkBuddy.app/Contents/Resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-pdf/scripts/run.sh",
    ]
    for p in cands:
        if p and os.path.exists(p):
            return p
    return None


def check_editor_sdk():
    """检查本机 editor_sdk 是否在运行（hk-dealings 的 buildxlsx 引擎依赖它）。"""
    url = editor_sdk_url()
    u = urlparse(url)
    host, port = u.hostname or "127.0.0.1", u.port or 80
    try:
        with socket.create_connection((host, port), timeout=1.5):
            pass
    except OSError as exc:
        return False, f"本机 editor_sdk 未运行（{host}:{port}）：{exc}"
    token = (os.environ.get("editor_sdk_token") or "").strip()
    code = 0
    try:
        req = urllib.request.Request(url, method="GET")
        try:
            with urllib.request.urlopen(req, timeout=2) as r:
                code = r.status
        except urllib.error.HTTPError as e:
            code = e.code
    except Exception:
        code = 0
    if code == 401 and not token:
        return False, "本机 editor_sdk 已开启鉴权，但当前环境缺少 editor_sdk_token"
    return True, url


def check():
    deps_ok, deps_ver = check_deps()
    node_path = find_node()
    pdf_engine = find_pdf_engine()
    pymupdf_ok, pymupdf_ver = check_pymupdf()
    tesseract = check_tesseract()
    sdk_ok, sdk_msg = check_editor_sdk()
    items = []
    for r in REGISTRY:
        d = SKILLS_DIR / r["skill"]
        sk = d / "SKILL.md"
        sc = d / r["script"]
        errs = []
        if not d.is_dir():
            errs.append(f"技能目录不存在: {d}")
        if not sk.is_file():
            errs.append("缺少 SKILL.md")
        if not sc.is_file():
            errs.append(f"缺少入口脚本: {r['script']}")
        if not deps_ok:
            errs.append(f"openpyxl 不可用: {deps_ver}")
        if r.get("needs_node") and not node_path:
            errs.append("未找到 Node.js（hk-dealings / vn-invoice-extract 需要 node 运行 spec/build 脚本）")
        xlsx_builder = ""
        if r.get("needs_editor_sdk"):
            # 优先桌面端 editor_sdk；没有时必须有便携构建器（openpyxl）才能出 xlsx
            portable = (d / "scripts" / "build_xlsx.py").is_file() and (d / "scripts" / "xlsx_build.py").is_file()
            if sdk_ok:
                xlsx_builder = "editor_sdk"
            elif portable:
                xlsx_builder = "openpyxl"
            else:
                errs.append(sdk_msg + "；且技能内没有便携构建器 build_xlsx.py")
        if r.get("needs_pdf_engine") and not pdf_engine:
            # 便携提取链：PyMuPDF（文本 + OCR 渲染）；macOS 还可用原生 PDFKit/Vision
            if not (pymupdf_ok or sys.platform == "darwin"):
                errs.append("未找到 PDF 提取后端：请安装 PyMuPDF（pip install pymupdf），"
                            "或设置 WORKBUDDY_PDF_RUN 指向 workbuddy-pdf 引擎")
        items.append({
            **r,
            "dir": str(d),
            "script_path": str(sc),
            "xlsx_builder": xlsx_builder,
            "available": not errs,
            "errors": errs,
        })
    manifest = {
        "checked_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "python": sys.executable,
        "python_version": sys.version.split()[0],
        "openpyxl": deps_ver,
        "pymupdf": pymupdf_ver if pymupdf_ok else "",
        "tesseract": tesseract,
        "node_path": node_path,
        "editor_sdk": editor_sdk_url() if sdk_ok else "",
        "pdf_engine": pdf_engine,
        "skills_dir": str(SKILLS_DIR),
        "all_available": all(i["available"] for i in items),
        "skills": items,
    }
    return manifest


def main():
    m = check()
    MANIFEST.parent.mkdir(parents=True, exist_ok=True)
    MANIFEST.write_text(json.dumps(m, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"技能目录: {m['skills_dir']}")
    print(f"解释器  : {m['python']} (py {m['python_version']}, openpyxl {m['openpyxl']})")
    print("-" * 78)
    for it in m["skills"]:
        flag = "OK  " if it["available"] else "FAIL"
        print(f"[{flag}] {it['entry']}  <-  {it['skill']}/{it['script']}")
        for e in it["errors"]:
            print(f"        - {e}")
    print("-" * 78)
    print("清单校验: 全部通过" if m["all_available"] else "清单校验: 未通过，工作台不可生成")
    print(f"清单已写入: {MANIFEST}")
    return 0 if m["all_available"] else 1


if __name__ == "__main__":
    sys.exit(main())
