#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Kiki 的工具箱 · 本地后端（仅本机 127.0.0.1）

职责边界（前台/后端分层）：
  - 前端 web/index.html = 纯展示层：接收后端 JSON 渲染仪表盘/明细表、触发下载；不含任何业务公式。
  - 后端 server.py     = 调度层：校验技能清单 -> 收文件 -> 调本机 skill 脚本 -> 收摘要与产物 -> 返回 JSON。
  - 运算全部发生在 ~/.workbuddy/skills 下的各 skill 脚本内，本文件不实现任何计提/分录/日记账/发票规则。

接口：
  GET  /                    -> 前端页面（未登录时显示登录遮罩）
  GET  /api/auth/status     -> 当前登录状态 {authed, username}
  POST /api/auth/login      -> {username, password} 登录（成功后下发 HttpOnly 会话 Cookie）
  POST /api/auth/register   -> {username, password} 注册新账号并自动登录（成功后下发 HttpOnly 会话 Cookie）
  POST /api/auth/logout     -> 退出登录（清除会话）
  POST /api/auth/change     -> {current_password, new_username?, new_password?} 修改当前账号的用户名/密码
  GET  /api/skills          -> 技能清单校验结果（每次实时校验目录/脚本/依赖）+ 最近运行 + 当前头像地址（需登录）
  POST /api/run             -> {skill_id, filename, content_b64, period?} 上传单文件并执行 skill；
                               目录型技能（越南发票提取）用 {skill_id, dir_name, files:[{path, content_b64}]}（需登录）
  GET  /api/run-detail?run=  -> 回看某次历史运行的指标/备注/明细预览/导出信息（需登录；优先读 run/result.json，旧记录由 dashboard + out 重建）
  GET  /api/download?run=&f= -> 下载生成的 xlsx（需登录；多个 f 打包 zip）
  GET  /api/avatar          -> 当前头像地址（需登录）
  POST /api/avatar          -> {filename, content_b64} 更换头像（需登录，保存为 web/assets/avatar.<ext>）
  GET  /api/skill-files?skill_id=   -> 技能包文件清单（需登录）
  GET  /api/skill-package?skill_id= -> 技能包 zip 下载（需登录）
  GET  /assets/<name>       -> 静态资源（logo.jpg / avatar.*）
"""
import base64
import io
import json
import mimetypes
import os
import re
import subprocess
import sys
import threading
import time
import uuid
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

ROOT = Path(__file__).resolve().parent.parent
WEB_DIR = ROOT / "workbench" / "web"
TOOLS_DIR = ROOT / "tools"
# 运行数据目录（可写）：默认 workbench/；自托管/容器可用 KIKI_HOME=/data 指到持久化卷
_HOME_ENV = (os.environ.get("KIKI_HOME") or "").strip()
DATA_DIR = Path(_HOME_ENV).expanduser().resolve() if _HOME_ENV else (ROOT / "workbench")
RUNS_DIR = DATA_DIR / "runs"
# 跨源访问（如 GitHub Pages 前端连自托管后端）：KIKI_ALLOW_ORIGINS 逗号分隔，或 * 允许任意来源
ALLOW_ORIGINS = [o.strip().rstrip("/") for o in (os.environ.get("KIKI_ALLOW_ORIGINS") or "").split(",") if o.strip()]
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(TOOLS_DIR))
sys.path.insert(0, str(HERE))
import check_skills  # noqa: E402
import auth as auth_mod  # noqa: E402

# 头像目录：本地默认仍写 workbench/web/assets；KIKI_HOME 自托管时写 <DATA_DIR>/assets 便于持久化
AVATAR_DIR = (DATA_DIR / "assets") if _HOME_ENV else (WEB_DIR / "assets")

LOGIN_FAILS = {}          # {ip: [失败时间戳...]} 登录限流（5 分钟内最多 6 次失败）
LOGIN_WINDOW = 300
LOGIN_MAX_FAILS = 6
REGISTER_TIMES = {}       # {ip: [注册时间戳...]} 注册限流（10 分钟内最多 5 个新账号）
REGISTER_WINDOW = 600
REGISTER_MAX = 5

RUN_TIMEOUT = 300
PREVIEW_MAX_ROWS = 200
PREVIEW_MAX_FILES = 8
MAX_UPLOAD_BYTES = 300 * 1024 * 1024   # 目录型技能（越南发票）一次可上传整批付款 PDF
AVATAR_MAX_BYTES = 5 * 1024 * 1024
AVATAR_EXTS = (".jpg", ".png", ".gif", ".webp")


def sniff_image_ext(raw: bytes):
    """按文件头识别常见图片格式，返回扩展名；非图片返回 None。"""
    if raw[:3] == b"\xff\xd8\xff":
        return ".jpg"
    if raw[:8] == b"\x89PNG\r\n\x1a\n":
        return ".png"
    if raw[:6] in (b"GIF87a", b"GIF89a"):
        return ".gif"
    if raw[:4] == b"RIFF" and raw[8:12] == b"WEBP":
        return ".webp"
    return None


def find_avatar():
    for assets in (AVATAR_DIR, WEB_DIR / "assets"):
        for ext in AVATAR_EXTS:
            f = assets / f"avatar{ext}"
            if f.is_file():
                return f
    return None


def avatar_url():
    f = find_avatar()
    if f:
        return f"/assets/{f.name}?v={int(f.stat().st_mtime)}"
    return "/assets/logo.jpg"


# ------------------------------------------------------------------ 基础工具
def jsonable(v):
    import datetime as _dt
    if v is None or isinstance(v, (str, int, bool)):
        return v
    if isinstance(v, float):
        return round(v, 6)
    if isinstance(v, _dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, _dt.date):
        return v.strftime("%Y-%m-%d")
    return str(v)


def safe_name(name: str) -> str:
    name = os.path.basename(name.replace("\\", "/")).strip()
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name)
    return name[:120] or "upload.bin"


# ------------------------------------------------------------------ 目录型输入（越南发票提取）
PAY_FOLDER_RE = re.compile(r"支付VND(\d+)-")


def safe_rel_path(p: str):
    """规范化上传相对路径；遇到绝对路径 / 盘符 / .. 穿越返回 None。"""
    p = (p or "").replace("\\", "/").strip()
    parts = [x for x in p.split("/") if x not in ("", ".")]
    if not parts or any(x == ".." for x in parts) or ":" in parts[0]:
        return None
    return "/".join(parts)


def write_under(base_dir: Path, rel: str, raw: bytes):
    target = (base_dir / rel).resolve()
    root = base_dir.resolve()
    if not str(target).startswith(str(root) + os.sep):
        raise ValueError(f"非法相对路径: {rel}")
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(raw)


def find_payment_root(pay_dir: Path):
    """查找所有「付款流水文件夹」（名称形如 YYYYMMDD支付VND<金额>-<流水号>），返回 (base_dir, [文件夹...])。

    兼容多种真实打包结构：
      - 付款根目录/<付款文件夹>（标准）
      - 下载文件/20261124/<付款文件夹>（按日期/月份分组，常见于系统导出的 zip）
      - 外层多包一层目录（下载文件_越南申请单/...）
    若付款文件夹分散在多个日期目录下，会归拢到一个统一目录后再交给 skill。
    """
    matched = []
    for root, dirs, _files in os.walk(pay_dir):
        dirs[:] = sorted(d for d in dirs if d != "__MACOSX" and not d.startswith("."))
        keep = []
        for d in dirs:
            p = Path(root) / d
            if PAY_FOLDER_RE.search(d):
                matched.append(p)          # 付款文件夹内部不再向下钻
            else:
                keep.append(d)
        dirs[:] = keep
    if not matched:
        return None, []
    parents = {p.parent for p in matched}
    if len(parents) == 1:
        return parents.pop(), matched
    # 分散在多个日期目录：移动到统一根目录（同一磁盘内 rename，不重复拷贝）
    merged = pay_dir / "_付款根目录"
    merged.mkdir(parents=True, exist_ok=True)
    out = []
    for p in matched:
        target = merged / p.name
        if target.exists():
            target = merged / (p.parent.name + "_" + p.name)
        try:
            os.replace(p, target)
        except OSError:
            import shutil
            shutil.copytree(p, target)
        out.append(target)
    return merged, out


def zip_member_name(info) -> str:
    """取 zip 成员真实文件名：未带 UTF-8 标志位（macOS 压缩常见）时，按 UTF-8 / GB18030 还原中文名。"""
    name = info.filename
    if not (info.flag_bits & 0x800):
        try:
            raw = name.encode("cp437")
        except UnicodeEncodeError:
            raw = None
        if raw is not None:
            for enc in ("utf-8", "gb18030"):
                try:
                    name = raw.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
    return name.replace("\\", "/")


def extract_zip_to(zip_path: Path, dest: Path) -> int:
    """安全解压 zip 到目录（拒绝绝对路径与 .. 穿越，跳过 macOS 影子文件）。返回解压文件数。

    兼容 Windows 打包的 zip：目录项常以反斜杠 \\ 结尾，Python 的 info.is_dir() 只认 /，
    若不额外判断会被当成 0 字节文件写出，后续同路径子文件解压时触发 NotADirectoryError。
    """
    count = 0
    root = dest.resolve()
    root.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path) as zf:
        for info in zf.infolist():
            name = zip_member_name(info)
            if name.startswith("/") or "__MACOSX/" in name or Path(name).name == ".DS_Store":
                continue
            # 目录项（含 Windows 反斜杠结尾的目录项）直接跳过，按需自动建目录
            if info.is_dir() or name.endswith("/"):
                continue
            rel = safe_rel_path(name)
            if not rel:
                continue
            target = (dest / rel).resolve()
            if not str(target).startswith(str(root) + os.sep):
                continue
            try:
                target.parent.mkdir(parents=True, exist_ok=True)
                with zf.open(info) as src, open(target, "wb") as dst:
                    dst.write(src.read())
                count += 1
            except (OSError, zipfile.BadZipFile):
                # 个别成员异常（路径冲突/损坏）只跳过该文件，不影响整包
                continue
    return count


def read_preview(path: Path):
    """读工作簿 -> {sheets:[{name, header, rows, total_rows}]}，只读不计算。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheets = []
    try:
        for ws in wb.worksheets:
            rows, header, total = [], None, 0
            for row in ws.iter_rows(max_col=30, values_only=True):
                vals = [jsonable(c) for c in row]
                if all(v in (None, "") for v in vals):
                    continue
                if header is None:
                    header = ["" if v is None else str(v) for v in vals]
                    continue
                total += 1
                if len(rows) < PREVIEW_MAX_ROWS:
                    rows.append(["" if v is None else v for v in vals])
            # 裁掉末尾全空的列（有的 spec 会预留 30 列列宽，避免预览表出现大量空列）
            header = header or []
            width = max(
                (i + 1 for i, h in enumerate(header) if h not in ("", None)), default=0)
            if rows:
                width = max(width, max(
                    (i + 1 for r in rows for i, v in enumerate(r) if v not in ("", None)), default=0))
            sheets.append({
                "name": ws.title,
                "header": header[:width],
                "rows": [r[:width] for r in rows],
                "total_rows": total,
            })
    finally:
        wb.close()
    return {"sheets": sheets}


# ------------------------------------------------------------------ skill 技能包
TEXT_EXTS = (".md", ".py", ".txt", ".json", ".yaml", ".yml", ".sh", ".csv", ".cfg", ".ini", ".mjs", ".js", ".cjs")
PKG_TEXT_PREVIEW_MAX = 200 * 1024  # 单个文本文件预览上限（超出只显示文件不内联内容）
PKG_SKIP_DIRS = {"__pycache__", ".git", ".DS_Store", ".idea", ".vscode"}


def skill_package_entries(item):
    """返回 (skill 根目录, [(相对路径, 绝对路径)])，排除缓存/隐藏文件。"""
    base = Path(item["dir"]).resolve()
    files = []
    if not base.is_dir():
        return base, files
    for f in sorted(base.rglob("*")):
        if not f.is_file():
            continue
        rel = f.relative_to(base)
        if any(part in PKG_SKIP_DIRS or part.startswith(".") for part in rel.parts):
            continue
        if f.suffix.lower() in (".pyc", ".pyo"):
            continue
        files.append((rel.as_posix(), f))
    return base, files


def build_skill_zip(item):
    base, files = skill_package_entries(item)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for rel, f in files:
            z.write(f, f"{base.name}/{rel}")
    return buf.getvalue(), base, files


# ------------------------------------------------------------------ skill 执行
def pick_manifest_item(skill_id: str):
    m = check_skills.check()
    item = next((s for s in m["skills"] if s["id"] == skill_id), None)
    if item is None:
        return None, m, f"未知的功能入口: {skill_id}"
    if not item["available"]:
        return None, m, "技能清单校验未通过：" + "；".join(item["errors"])
    return item, m, None


def parse_metrics(skill_id: str, stdout: str, summary: dict):
    """把 skill 的终端摘要/JSON 摘要转成仪表盘指标（只做文本解析，不做业务计算）。"""
    metrics, notes = [], []
    if skill_id == "accrual":
        for line in stdout.splitlines():
            m = re.match(r"期间:\s*(.+)", line)
            if m:
                metrics.append({"label": "计提期间", "value": m.group(1).strip(), "tone": "neutral"})
            m = re.match(r"未开票收入:\s*(\d+)\s*组\s*\|\s*原币\s*([-\d,\.]+)\s*\|\s*折合RMB\s*([-\d,\.]+)", line)
            if m:
                metrics += [
                    {"label": "未开票收入(折合RMB)", "value": m.group(3), "hint": f"{m.group(1)} 组 · 原币 {m.group(2)}", "tone": "primary"},
                ]
            m = re.match(r"未开票成本:\s*(\d+)\s*组\s*\|\s*原币\s*([-\d,\.]+)\s*\|\s*折合RMB\s*([-\d,\.]+)", line)
            if m:
                metrics += [
                    {"label": "未开票成本(折合RMB)", "value": m.group(3), "hint": f"{m.group(1)} 组 · 原币 {m.group(2)}", "tone": "primary"},
                ]
            m = re.match(r"凭证明细行:\s*(\d+)\s*\|\s*汇率异常整行标黄:\s*(\d+)", line)
            if m:
                metrics.append({"label": "凭证明细行", "value": m.group(1), "hint": f"汇率异常标黄 {m.group(2)} 行", "tone": "neutral"})
                if int(m.group(2)):
                    notes.append(f"有 {m.group(2)} 行汇率异常已整行标黄，请人工复核。")
            if re.search(r"(不?平衡|不平衡!)", line) and "借贷" not in line and "/" in line:
                balanced = "不平衡" not in line
                metrics.append({"label": f"借贷校验 {line.split(':')[0].strip()}",
                                "value": "平衡" if balanced else "不平衡",
                                "tone": "ok" if balanced else "danger"})
        if any(m["label"].startswith("借贷校验") and m["value"] == "不平衡" for m in metrics):
            notes.append("存在币种借贷不平衡，请检查源数据。")
    elif skill_id == "kiki":
        for line in stdout.splitlines():
            m = re.search(r"流水\s*(\d+)\s*笔\s*->\s*分录\s*(\d+)\s*行，凭证\s*(\d+)\s*张，待确认\s*(\d+)\s*笔", line)
            if m:
                metrics += [
                    {"label": "流水笔数", "value": m.group(1), "tone": "neutral"},
                    {"label": "凭证张数", "value": m.group(3), "tone": "primary"},
                    {"label": "分录行数", "value": m.group(2), "tone": "primary"},
                    {"label": "待确认笔数", "value": m.group(4), "tone": "warn" if int(m.group(4)) else "ok"},
                ]
                if int(m.group(4)):
                    notes.append(f"有 {m.group(4)} 笔非「供应商/手续费」业务已暂记 1001 库存现金并标黄，需人工确认借方科目后再导入。")
            m = re.search(r"凭证号为空已跳过\s*(\d+)\s*笔", line)
            if m and int(m.group(1)):
                notes.append(f"凭证号为空的 {m.group(1)} 笔已跳过，未生成分录。")
            m = re.search(r"借方合计\s*([-\d,\.]+)\s*/\s*贷方合计\s*([-\d,\.]+)", line)
            if m:
                balanced = m.group(1) == m.group(2)
                metrics += [
                    {"label": "借方合计", "value": m.group(1), "tone": "neutral"},
                    {"label": "贷方合计", "value": m.group(2), "tone": "neutral"},
                    {"label": "借贷校验", "value": "平衡" if balanced else "不平衡", "tone": "ok" if balanced else "danger"},
                ]
    elif skill_id == "hk":
        # HK往来生成：从 stdout 解析数据准备与全量校验摘要（只读文本，不做业务计算）
        period_m = re.search(r"期间\(period\):\s*(\S+)", stdout)
        period_val = period_m.group(1) if period_m else ""
        rows = []
        for line in stdout.splitlines():
            m = re.match(r"\[(PASS|FAIL)\]\s*([^:：]+)[:：]\s*科目=\{([^}]*)\}\s*客户=(\d+)\s+供应商=(\d+)\s+标记行=(\d+)\s+汇总留空=(\d+)", line)
            if m:
                cust, supp, marked, blank = int(m.group(4)), int(m.group(5)), int(m.group(6)), int(m.group(7))
                rows.append({"company": m.group(2).strip(), "pass": m.group(1) == "PASS",
                             "cust": cust, "supp": supp, "marked": marked, "blank": blank,
                             "detail": cust + supp + blank})
        if rows:
            total_detail = sum(r["detail"] for r in rows)
            total_cust = sum(r["cust"] for r in rows)
            total_supp = sum(r["supp"] for r in rows)
            total_marked = sum(r["marked"] for r in rows)
            all_pass = all(r["pass"] for r in rows) and "=== 存在失败项 ===" not in stdout
            metrics += [
                {"label": "凭证期间", "value": period_val or "—", "tone": "neutral"},
                {"label": "主体数", "value": str(len(rows)), "hint": f"产出 {len(rows)} 份凭证工作簿", "tone": "primary"},
                {"label": "明细行数", "value": str(total_detail), "tone": "primary"},
                {"label": "客户行", "value": str(total_cust), "tone": "neutral"},
                {"label": "供应商行", "value": str(total_supp), "tone": "neutral"},
                {"label": "混合主体标记行", "value": str(total_marked), "hint": "整行标橙红，需人工核对" if total_marked else "无混合主体拆分",
                 "tone": "warn" if total_marked else "ok"},
                {"label": "全量校验", "value": "全部通过" if all_pass else "存在失败", "tone": "ok" if all_pass else "danger"},
            ]
            parts = [f"{r['company']} {r['detail']} 行" for r in rows]
            notes.append("各主体明细：" + " / ".join(parts) + "。")
            for r in rows:
                if r["detail"] == 0:
                    notes.append(f"{r['company']} 本月无流水，仍生成空凭证模板工作簿（仅汇率面板）。")
            if total_marked:
                notes.append(f"共 {total_marked} 行为混合主体按金额拆分，已整行标橙红底纹，导入前请人工核对。")
            notes.append("待手工填写：汇率填写面板本月汇率、主表日期列（黄色格）。")
            if not all_pass:
                notes.append("全量校验存在失败项，请查看明细或重新运行。")
    elif skill_id == "journal" and summary:
        metrics += [
            {"label": "流水总行数", "value": summary.get("total_rows"), "tone": "neutral"},
            {"label": "账户工作簿数", "value": summary.get("workbooks"), "tone": "primary"},
            {"label": "收入合计", "value": f"{summary.get('income'):,.2f}", "tone": "primary"},
            {"label": "支出合计", "value": f"{summary.get('expense'):,.2f}", "tone": "primary"},
            {"label": "清空辅助核算行", "value": summary.get("cleared_rows"), "tone": "neutral"},
        ]
        if summary.get("cleared_rows"):
            notes.append(f"{summary.get('cleared_rows')} 行客户/供应商辅助核算不含对应关键词，已按规则清空。")
    elif skill_id == "vn":
        # 越南发票提取：只解析 run.py 的 stdout 摘要，不做任何发票业务计算
        pm = re.search(r"付款文件夹:\s*(\d+)\s*个", stdout)
        cm = re.search(r"汇总\s*(\d+)\s*行\s*\|\s*明细\s*(\d+)\s*张正式发票\s*\|\s*金额不一致\s*(\d+)\s*个\s*\|\s*多张发票\s*(\d+)\s*个\s*\|\s*无发票\s*(\d+)\s*个", stdout)
        if cm:
            srows, drows, mismatch, multi, noinv = (int(cm.group(i)) for i in range(1, 6))
            all_pass = "[PASS]" in stdout and "[FAIL]" not in stdout
            if pm:
                metrics.append({"label": "付款流水", "value": pm.group(1), "hint": "付款文件夹数", "tone": "neutral"})
            metrics += [
                {"label": "正式发票", "value": str(drows), "hint": "明细表行数（每张发票一行）", "tone": "primary"},
                {"label": "汇总行数", "value": str(srows), "hint": "每个付款流水一行", "tone": "neutral"},
                {"label": "金额不一致", "value": str(mismatch), "hint": "发票含税合计 ≠ 支付 VND",
                 "tone": "danger" if mismatch else "ok"},
                {"label": "多张发票", "value": str(multi), "hint": "同流水多张正式发票", "tone": "neutral"},
                {"label": "无发票", "value": str(noinv), "hint": "未见正式发票的付款流水",
                 "tone": "warn" if noinv else "ok"},
                {"label": "全量校验", "value": "全部通过" if all_pass else "存在失败",
                 "tone": "ok" if all_pass else "danger"},
            ]
            if mismatch:
                notes.append(f"共 {mismatch} 个付款流水金额不一致（或无法确认支付金额），表格已按规则标色，请人工核对。")
                m2 = re.search(r"金额不一致文件夹\(\d+\):\s*(\[[^\n]*\])", stdout)
                if m2 and m2.group(1).strip() != "[]":
                    notes.append("金额不一致文件夹：" + m2.group(1).strip())
            if noinv:
                notes.append(f"共 {noinv} 个付款流水无正式发票，备注为「无发票」。")
            if multi:
                notes.append(f"共 {multi} 个付款流水含多张正式发票（发票号同格换行，备注「共N张正式发票」）。")
            em = re.search(r"解析错误:\s*(\d+)", stdout)
            if em and int(em.group(1)):
                notes.append(f"有 {em.group(1)} 份 PDF 文本可读但发票字段解析失败，详见运行输出。")
            if not all_pass:
                notes.append("全量校验存在失败项，请查看运行输出或重新运行。")
    return metrics, notes


def update_dashboard(run_meta: dict):
    """追加一行到 runs/dashboard.json（供仪表盘/复盘用的运行记录）。"""
    path = RUNS_DIR / "dashboard.json"
    rows = []
    if path.exists():
        try:
            rows = json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            rows = []
    rows.append(run_meta)
    path.write_text(json.dumps(rows[-200:], ensure_ascii=False, indent=2), encoding="utf-8")


RUN_ID_RE = re.compile(r"^\d{8}_\d{6}_[0-9a-f]{6}$")


def xlsx_outputs(out_dir: Path):
    """列出结果目录下可交付的 xlsx（跳过临时锁文件与隐藏目录）。"""
    return sorted(p for p in out_dir.rglob("*.xlsx")
                  if not p.name.startswith("~$")
                  and not any(part.startswith(".") for part in p.relative_to(out_dir).parts))


def save_run_snapshot(run_dir: Path, data: dict):
    """把本次运行的返回结果摘要落到 run_dir/result.json，供「最近运行」回看历史结果（预览按需从产物重读）。"""
    snap = dict(data)
    if isinstance(snap.get("outputs"), list):
        snap["outputs"] = [{"file": o.get("file"), "name": o.get("name"), "rel": o.get("rel"), "size": o.get("size")}
                           for o in snap["outputs"]]
    try:
        (run_dir / "result.json").write_text(json.dumps(snap, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def _preview_output_list(run_dir: Path, outputs):
    """按输出清单从磁盘重读工作簿预览；文件缺失的跳过。返回 (outputs, missing)。"""
    run_root = run_dir.resolve()
    out_root = run_root / "out"
    res, missing = [], 0
    for o in outputs or []:
        rel = str(o.get("file") or "")
        fp = (run_root / rel).resolve()
        if (not rel or not str(fp).startswith(str(run_root) + os.sep)) or not fp.is_file():
            missing += 1
            continue
        try:
            prev = read_preview(fp)
            sheets, perr = prev["sheets"], prev.get("error")
        except Exception as exc:
            sheets, perr = [], f"预览读取失败: {exc}"
        rel_out = o.get("rel")
        if not rel_out:
            try:
                rel_out = str(fp.relative_to(out_root))
            except ValueError:
                rel_out = fp.name
        res.append({"file": rel, "name": o.get("name") or fp.name, "rel": rel_out,
                    "size": fp.stat().st_size, "sheets": sheets, "preview_error": perr})
    return res, missing


def _legacy_metric_tone(label: str, value: str) -> str:
    v = str(value)
    if label in ("全量校验", "借贷校验"):
        if any(k in v for k in ("失败", "不平衡")):
            return "danger"
        if any(k in v for k in ("通过", "平衡")):
            return "ok"
    if label in ("金额不一致", "待确认笔数") and v not in ("", "0", "—"):
        return "warn"
    return "neutral"


def load_run_detail(run_id: str):
    """回看某次历史运行：返回 (data, http_code)。优先读 run_dir/result.json；旧运行用 dashboard.json + out 目录重建。"""
    run_id = (run_id or "").strip()
    if not RUN_ID_RE.match(run_id):
        return {"ok": False, "error_title": "运行编号无效", "error": "运行编号格式不正确。"}, 400
    runs_root = RUNS_DIR.resolve()
    run_dir = (runs_root / run_id).resolve()
    if not str(run_dir).startswith(str(runs_root) + os.sep) or not run_dir.is_dir():
        return {"ok": False, "error_title": "记录不存在", "error": "未找到该运行记录，可能已被清理。"}, 404

    snap_path = run_dir / "result.json"
    if snap_path.is_file():
        try:
            data = json.loads(snap_path.read_text(encoding="utf-8"))
        except Exception:
            data = None
        if isinstance(data, dict):
            if data.get("ok"):
                outs, missing = _preview_output_list(run_dir, data.get("outputs"))
                data["outputs"] = outs
                if missing:
                    notes = list(data.get("notes") or [])
                    notes.append(f"有 {missing} 个结果文件已被清理，仅能查看其余文件与指标。")
                    data["notes"] = notes
            data["from_history"] = True
            return data, 200

    # 旧运行（加 result.json 之前）：dashboard 记录 + 结果目录重建
    row = None
    dash = RUNS_DIR / "dashboard.json"
    if dash.is_file():
        try:
            rows = json.loads(dash.read_text(encoding="utf-8"))
            row = next((r for r in rows if isinstance(r, dict) and r.get("run_id") == run_id), None)
        except Exception:
            row = None
    if not row:
        return {"ok": False, "error_title": "记录不存在", "error": "看板记录中没有这次运行的信息。"}, 404
    entry = row.get("entry") or ""
    skill = {"id": row.get("skill_id") or "", "entry": entry}
    inp = {"filename": row.get("filename") or ""}
    if not row.get("ok"):
        detail = ""
        ep = run_dir / "error.txt"
        if ep.is_file():
            try:
                detail = ep.read_text(encoding="utf-8", errors="replace").strip()[-1500:]
            except Exception:
                detail = ""
        return {"ok": False, "from_history": True, "run_id": run_id, "skill": skill, "input": inp,
                "at": row.get("at"), "elapsed": row.get("elapsed"),
                "error_title": f"{entry or 'Skill'} 执行失败",
                "error": row.get("error") or "执行失败", "detail": detail}, 200

    out_dir = run_dir / "out"
    files = xlsx_outputs(out_dir) if out_dir.is_dir() else []
    raw_outputs = [{"file": str(p.relative_to(run_dir)), "name": p.name,
                    "rel": str(p.relative_to(out_dir)), "size": p.stat().st_size}
                   for p in files[:PREVIEW_MAX_FILES]]
    outputs, _missing = _preview_output_list(run_dir, raw_outputs)
    metrics = [{"label": str(k), "value": "" if v is None else str(v),
                "tone": _legacy_metric_tone(str(k), "" if v is None else str(v))}
               for k, v in (row.get("metrics") or {}).items()]
    notes = []
    if not outputs:
        notes.append("结果文件已被清理或不存在，仅能查看当次指标。")
    elif len(files) > PREVIEW_MAX_FILES:
        notes.append(f"产出文件较多，仅预览前 {PREVIEW_MAX_FILES} 个。")
    return {"ok": True, "from_history": True, "legacy": True, "run_id": run_id, "skill": skill,
            "input": inp, "at": row.get("at"), "elapsed": row.get("elapsed"),
            "metrics": metrics, "notes": notes, "outputs": outputs,
            "output_truncated": len(files) > PREVIEW_MAX_FILES, "stdout": ""}, 200


def run_skill(skill_id: str, filename: str = "", raw: bytes = b"", period: str = "",
              dir_files=None, dir_name: str = ""):
    item, manifest, err = pick_manifest_item(skill_id)
    if err:
        return {"ok": False, "error": err, "error_title": "技能清单校验未通过"}
    is_folder = item.get("input_mode") == "folder"
    fname, suffix = "", ""
    if not is_folder:
        if dir_files is not None:
            return {"ok": False, "error_title": "上传方式不匹配",
                    "error": f"「{item['entry']}」请上传单个文件后再运算。"}
        fname = safe_name(filename)
        suffix = Path(fname).suffix.lower()
        if suffix not in item["formats"]:
            return {"ok": False, "error": f"「{item['entry']}」不支持 {suffix or '无扩展名'} 文件；支持：{' / '.join(item['formats'])}"
                    + ("（.xls 请先另存为 .xlsx）" if suffix == ".xls" else ""),
                    "error_title": "文件格式不支持"}
        if suffix == ".csv" and not item["csv_supported"]:
            return {"ok": False, "error": f"「{item['entry']}」需要含 4 张源表的工作簿（.xlsx），CSV 为单表无法直接运算。",
                    "error_title": "CSV 不适用该功能"}

    run_id = time.strftime("%Y%m%d_%H%M%S_") + uuid.uuid4().hex[:6]
    run_dir = RUNS_DIR / run_id
    in_dir, out_dir = run_dir / "input", run_dir / "out"
    in_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    converted = None
    xlsx_path = None
    base_dir = None
    if is_folder:
        # 目录型输入（越南发票提取）：付款根目录 -> in_dir/payments（保留文件夹结构）
        pay_dir = in_dir / "payments"
        pay_dir.mkdir(parents=True, exist_ok=True)
        if dir_files is not None:
            n_files = n_pdf = 0
            total_bytes = 0
            for ent in dir_files:
                rel = safe_rel_path(str((ent or {}).get("path") or ""))
                if not rel:
                    return {"ok": False, "error_title": "上传路径不合法",
                            "error": f"文件路径包含非法片段：{(ent or {}).get('path')!r}"}
                try:
                    body = base64.b64decode(str((ent or {}).get("content_b64") or ""))
                except Exception:
                    return {"ok": False, "error_title": "文件内容损坏", "error": f"无法解码上传文件：{rel}"}
                write_under(pay_dir, rel, body)
                n_files += 1
                total_bytes += len(body)
                if rel.lower().endswith(".pdf"):
                    n_pdf += 1
            if n_pdf == 0:
                return {"ok": False, "error_title": "没有找到 PDF",
                        "error": "所选文件夹里没有 .pdf 文件。请选择包含各付款流水文件夹的付款根目录。"}
            fname = safe_name(dir_name) if dir_name else "付款根目录"
            converted = f"{n_pdf} 个 PDF / {n_files} 个文件 · {total_bytes / 1024 / 1024:.1f} MB"
        else:
            if not filename or not safe_name(filename).lower().endswith(".zip"):
                return {"ok": False, "error_title": "文件格式不支持",
                        "error": "「%s」请选择付款根目录文件夹上传，或上传 .zip 压缩包。" % item["entry"]}
            fname = safe_name(filename)
            zpath = in_dir / fname
            zpath.write_bytes(raw)
            try:
                n_unzip = extract_zip_to(zpath, pay_dir)
            except zipfile.BadZipFile:
                return {"ok": False, "error_title": "zip 文件无法解压",
                        "error": "上传的 .zip 压缩包损坏或不是有效的 zip。"}
            n_pdf = sum(1 for p in pay_dir.rglob("*") if p.is_file() and p.suffix.lower() == ".pdf")
            if n_pdf == 0:
                return {"ok": False, "error_title": "没有找到 PDF",
                        "error": "压缩包里没有 .pdf 文件。请把付款根目录（内含各付款流水文件夹）压缩成 .zip 再上传。"}
            converted = f"解压 {n_unzip} 个文件 · {n_pdf} 个 PDF"
        base_dir, pay_dirs = find_payment_root(pay_dir)
        if not pay_dirs:
            return {"ok": False, "error_title": "未找到付款流水文件夹",
                    "error": "上传内容里没有形如「20261113支付VND8351576-FKBPI26110522」的付款流水文件夹。"
                             "请选择包含这些子文件夹的付款根目录，或把该根目录压缩成 .zip 上传。"}
    else:
        uploaded = in_dir / fname
        uploaded.write_bytes(raw)
        xlsx_path = uploaded
        # CSV -> xlsx 预处理（只转换格式，不做业务运算）
        if suffix == ".csv":
            xlsx_path = in_dir / (Path(fname).stem + ".xlsx")
            conv = subprocess.run(
                [sys.executable, str(TOOLS_DIR / "csv_to_xlsx.py"), str(uploaded), "--out", str(xlsx_path),
                 "--sheet-name", "源数据"],
                capture_output=True, text=True, timeout=120)
            if conv.returncode != 0 or not xlsx_path.exists():
                return {"ok": False, "error_title": "CSV 转换失败",
                        "error": (conv.stderr or conv.stdout or "csv_to_xlsx.py 执行失败").strip()[-800:]}
            converted = f"{fname} -> {xlsx_path.name}"

    py = sys.executable
    script = item["script_path"]
    if skill_id == "accrual":
        out_main = out_dir / "计提未开票收入成本结果.xlsx"
        cmd = [py, script, str(xlsx_path), str(out_main)]
        if period:
            cmd += ["--period", period]
    elif skill_id == "kiki":
        out_main = out_dir / f"金蝶凭证导入模板_{Path(fname).stem}.xlsx"
        cmd = [py, script, "--source", str(xlsx_path), "--out", str(out_main)]
    elif skill_id == "hk":
        # HK往来生成：run.py <源流水> <输出目录> [--period]，产物为三家主体各一份工作簿
        cmd = [py, script, str(xlsx_path), str(out_dir)]
        if period:
            cmd += ["--period", period]
    elif skill_id == "vn":
        # 越南发票提取：run.py <付款根目录> <输出目录>（输出 越南发票抓取结果.xlsx）
        cmd = [py, script, str(base_dir), str(out_dir)]
    else:  # journal：产物为目录（按公司/账户拆分多个工作簿）
        cmd = [py, script, "--source", str(xlsx_path), "--out-root", str(out_dir),
               "--summary-json", str(run_dir / "summary.json")]

    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    node_path = manifest.get("node_path")
    if node_path:
        env["PATH"] = str(Path(node_path).parent) + os.pathsep + env.get("PATH", "")
    run_timeout = 600 if is_folder else RUN_TIMEOUT
    t0 = time.time()
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=run_timeout, env=env, cwd=str(run_dir))
    except subprocess.TimeoutExpired:
        return {"ok": False, "error_title": "Skill 执行超时", "error": f"超过 {run_timeout} 秒未返回，已终止。"}
    elapsed = round(time.time() - t0, 2)
    stdout, stderr = (proc.stdout or "").strip(), (proc.stderr or "").strip()

    if proc.returncode != 0:
        # 去掉 traceback 噪音，保留可读错误
        lines = [ln for ln in stderr.splitlines() if ln.strip() and not ln.startswith("  File ")]
        err_title = f"{item['entry']} 执行失败"
        detail_lines = lines or [ln for ln in stdout.splitlines() if ln.strip()]
        if is_folder and "存在提取失败且未人工补录" in stdout:
            # 越南发票：部分 PDF 引擎提取失败，需要人工补录 manual.json（skill 规则，不在工作台实现）
            err_title = f"{item['entry']} · 部分 PDF 需人工补录"
            tail_txt = stdout.split("存在提取失败且未人工补录", 1)[-1]
            pend = [ln.strip() for ln in tail_txt.splitlines() if ln.strip().startswith("#")]
            msg = ("以下 PDF 未能自动提取文本：" + "；".join(pend[:8]) + (" 等" if len(pend) > 8 else "；")) \
                if pend else "有 PDF 未能自动提取文本。"
            msg = msg.rstrip("；") + "。需人工读取这些发票并写入 manual.json 后重跑。"
            detail_lines = [ln for ln in stdout.splitlines() if ln.strip()][-14:]
        else:
            msg = lines[-1] if lines else (stderr or stdout or "未知错误")[-800:]
            msg = re.sub(r"^(生成失败：|错误：|Error:\s*)", "", msg)
        (run_dir / "error.txt").write_text(stderr or stdout, encoding="utf-8")
        rec = {"run_id": run_id, "skill_id": skill_id, "entry": item["entry"], "filename": fname,
               "ok": False, "error": msg, "elapsed": elapsed, "at": time.strftime("%Y-%m-%d %H:%M:%S")}
        update_dashboard(rec)
        result = {"ok": False, "run_id": run_id, "skill": {"id": skill_id, "entry": item["entry"]},
                  "input": {"filename": fname, "converted": converted},
                  "error_title": err_title, "error": msg, "elapsed": elapsed,
                  "detail": "\n".join(detail_lines[-12:])}
        save_run_snapshot(run_dir, result)
        return result

    summary = {}
    sp = run_dir / "summary.json"
    if sp.exists():
        try:
            summary = json.loads(sp.read_text(encoding="utf-8"))
        except Exception:
            summary = {}

    files = xlsx_outputs(out_dir)
    if not files:
        return {"ok": False, "run_id": run_id, "error_title": "Skill 未产出结果文件",
                "error": "脚本执行成功但没有找到生成的 xlsx。", "stdout": stdout[-800:]}

    metrics, notes = parse_metrics(skill_id, stdout, summary)
    outputs = []
    for p in files[:PREVIEW_MAX_FILES]:
        rel = str(p.relative_to(run_dir))
        try:
            prev = read_preview(p)
        except Exception as exc:
            prev = {"sheets": [], "error": f"预览读取失败: {exc}"}
        outputs.append({
            "file": rel,
            "name": p.name,
            "rel": str(p.relative_to(out_dir)),
            "size": p.stat().st_size,
            "sheets": prev["sheets"],
            "preview_error": prev.get("error"),
        })

    rec = {"run_id": run_id, "skill_id": skill_id, "entry": item["entry"], "filename": fname,
           "ok": True, "elapsed": elapsed, "files": len(files),
           "metrics": {m["label"]: m["value"] for m in metrics}, "at": time.strftime("%Y-%m-%d %H:%M:%S")}
    update_dashboard(rec)

    result = {
        "ok": True,
        "run_id": run_id,
        "skill": {"id": skill_id, "entry": item["entry"], "skill": item["skill"]},
        "input": {"filename": fname, "converted": converted},
        "elapsed": elapsed,
        "at": rec["at"],
        "metrics": metrics,
        "notes": notes,
        "outputs": outputs,
        "output_truncated": len(files) > PREVIEW_MAX_FILES,
        "stdout": stdout[-1500:],
    }
    save_run_snapshot(run_dir, result)
    return result


# ------------------------------------------------------------------ HTTP
class Handler(BaseHTTPRequestHandler):
    server_version = "WorkbenchLocal/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("[%s] %s\n" % (time.strftime("%H:%M:%S"), fmt % args))

    def _cors_origin(self):
        """返回允许跨源访问时回显的 Origin（未配置 KIKI_ALLOW_ORIGINS 则返回 None）。"""
        origin = (self.headers.get("Origin") or "").strip().rstrip("/")
        if not origin or not ALLOW_ORIGINS:
            return None
        if "*" in ALLOW_ORIGINS:
            return origin  # 回显具体 Origin，便于浏览器接受 credentials
        return origin if origin in ALLOW_ORIGINS else None

    def _cors_headers(self):
        origin = self._cors_origin()
        if not origin:
            return {}
        return {
            "Access-Control-Allow-Origin": origin,
            "Access-Control-Allow-Credentials": "true",
            "Access-Control-Expose-Headers": "Content-Disposition",  # 跨源导出时前端读取真实文件名
            "Vary": "Origin",
        }

    def do_OPTIONS(self):
        """CORS 预检（含 Chrome Private Network Access 预检）。"""
        origin = self._cors_origin()
        if not origin:
            return self._send(204, b"", "text/plain; charset=utf-8")
        extra = {
            "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
            "Access-Control-Allow-Headers": "Content-Type, Authorization",
            "Access-Control-Max-Age": "600",
        }
        if (self.headers.get("Access-Control-Request-Private-Network") or "").lower() == "true":
            extra["Access-Control-Allow-Private-Network"] = "true"
        return self._send(204, b"", "text/plain; charset=utf-8", extra)

    def _send(self, code, body: bytes, ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in self._cors_headers().items():
            self.send_header(k, v)
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200, headers=None):
        extra = dict(headers or {})
        extra.setdefault("Content-Type", "application/json; charset=utf-8")
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        for k, v in self._cors_headers().items():
            if k.lower() not in {kk.lower() for kk in extra}:
                self.send_header(k, v)
        for k, v in extra.items():
            if k.lower() == "content-length":
                continue
            self.send_header(k, v)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    # ---------------- 登录鉴权 ----------------
    def _cookies(self):
        raw = self.headers.get("Cookie") or ""
        out = {}
        for part in raw.split(";"):
            if "=" in part:
                k, v = part.split("=", 1)
                out[k.strip()] = v.strip()
        return out

    def _session_token(self):
        auth = (self.headers.get("Authorization") or "").strip()
        if auth.lower().startswith("bearer "):
            return auth[7:].strip()
        return self._cookies().get(auth_mod.COOKIE_NAME) or ""

    def _current_user(self):
        return auth_mod.session_user(self._session_token())

    def _need_login(self):
        if self._current_user():
            return True
        self._json({"ok": False, "auth_required": True, "error": "登录已失效，请重新登录"}, 401)
        return False

    def _read_json_body(self, max_bytes=64 * 1024):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except Exception:
            return None
        if length <= 0 or length > max_bytes:
            return None
        try:
            return json.loads(self.rfile.read(length).decode("utf-8"))
        except Exception:
            return None

    def _cookie_header(self, token, max_age):
        return f"{auth_mod.COOKIE_NAME}={token}; Path=/; HttpOnly; SameSite=Lax; Max-Age={int(max_age)}"

    def _handle_login(self):
        ip = self.client_address[0] if self.client_address else "?"
        now = time.time()
        fails = [t for t in LOGIN_FAILS.get(ip, []) if now - t < LOGIN_WINDOW]
        if len(fails) >= LOGIN_MAX_FAILS:
            return self._json({"ok": False, "error": "尝试次数过多，请 5 分钟后再试"}, 429)
        payload = self._read_json_body() or {}
        username = str(payload.get("username") or "").strip()
        password = str(payload.get("password") or "")
        if not username or not password:
            fails.append(now); LOGIN_FAILS[ip] = fails
            return self._json({"ok": False, "error": "请输入用户名和密码"}, 400)
        auth_mod.ensure_ready()
        if not auth_mod.verify(username, password):
            fails.append(now); LOGIN_FAILS[ip] = fails
            if len(fails) >= LOGIN_MAX_FAILS:
                return self._json({"ok": False, "error": "尝试次数过多，请 5 分钟后再试"}, 429)
            return self._json({"ok": False, "error": "用户名或密码不正确"}, 401)
        LOGIN_FAILS.pop(ip, None)
        token = auth_mod.create_session(username)
        # token 同时放进响应体，供跨源前端（GitHub Pages 等）用 Authorization: Bearer 调用
        return self._json({"ok": True, "username": username, "token": token,
                           "remember_hours": auth_mod.SESSION_TTL // 3600},
                          headers={"Set-Cookie": self._cookie_header(token, auth_mod.SESSION_TTL)})

    def _handle_register(self):
        ip = self.client_address[0] if self.client_address else "?"
        now = time.time()
        recent = [t for t in REGISTER_TIMES.get(ip, []) if now - t < REGISTER_WINDOW]
        if len(recent) >= REGISTER_MAX:
            return self._json({"ok": False, "error": "注册过于频繁，请 10 分钟后再试"}, 429)
        payload = self._read_json_body() or {}
        username = str(payload.get("username") or "").strip()
        password = str(payload.get("password") or "")
        if not username or not password:
            return self._json({"ok": False, "error": "请输入用户名和密码"}, 400)
        ok, err = auth_mod.register(username, password)
        if not ok:
            status = 409 if "已被注册" in (err or "") else 400
            return self._json({"ok": False, "error": err or "注册失败"}, status)
        recent.append(now); REGISTER_TIMES[ip] = recent
        token = auth_mod.create_session(username)
        return self._json({"ok": True, "username": username, "token": token,
                           "remember_hours": auth_mod.SESSION_TTL // 3600},
                          headers={"Set-Cookie": self._cookie_header(token, auth_mod.SESSION_TTL)})

    def _handle_logout(self):
        token = self._session_token()
        if token:
            auth_mod.revoke(token)
        return self._json({"ok": True},
                          headers={"Set-Cookie": self._cookie_header("", 0)})

    def _handle_change(self):
        user = self._current_user()
        if not user:
            return self._json({"ok": False, "auth_required": True, "error": "请先登录"}, 401)
        payload = self._read_json_body() or {}
        ok, err, new_user = auth_mod.change_credentials(
            str(payload.get("current_password") or ""),
            str(payload.get("new_username") or ""),
            str(payload.get("new_password") or ""),
            keep_token=self._session_token(),
            username=user,
        )
        if not ok:
            return self._json({"ok": False, "error": err}, 400)
        return self._json({"ok": True, "username": new_user})

    def do_GET(self):
        u = urlparse(self.path)
        p = u.path
        if p == "/api/auth/status":
            user = self._current_user()
            return self._json({"ok": True, "authed": bool(user), "username": user or "",
                               "avatar_url": avatar_url(),
                               "remember_hours": auth_mod.SESSION_TTL // 3600})
        if p.startswith("/api/") and not self._current_user():
            return self._json({"ok": False, "auth_required": True, "error": "请先登录后再使用"}, 401)
        if p in ("/", "/index.html"):
            f = WEB_DIR / "index.html"
            if not f.is_file():
                return self._json({"ok": False, "error": "缺少前端页面 workbench/web/index.html"}, 500)
            return self._send(200, f.read_bytes(), "text/html; charset=utf-8")
        if p == "/favicon.ico":
            return self._send(204, b"", "image/x-icon")
        if p.startswith("/assets/"):
            name = os.path.basename(unquote(p))
            f = None
            for assets_dir in (AVATAR_DIR, WEB_DIR / "assets"):
                assets_root = assets_dir.resolve()
                cand = (assets_root / name).resolve()
                if name and str(cand).startswith(str(assets_root) + os.sep) and cand.is_file():
                    f = cand
                    break
            if f is None:
                return self._json({"ok": False, "error": "资源不存在"}, 404)
            ctype = mimetypes.guess_type(f.name)[0] or "application/octet-stream"
            return self._send(200, f.read_bytes(), ctype)
        if p == "/api/skills":
            m = check_skills.check()
            m["runs"] = self._recent_runs()
            m["avatar_url"] = avatar_url()
            return self._json(m)
        if p == "/api/run-detail":
            q = parse_qs(u.query)
            run_id = (q.get("run") or [""])[0]
            data, code = load_run_detail(run_id)
            return self._json(data, code)
        if p == "/api/avatar":
            return self._json({"ok": True, "avatar_url": avatar_url()})
        if p == "/api/skill-files":
            q = parse_qs(u.query)
            skill_id = (q.get("skill_id") or [""])[0]
            return self._handle_skill_files(skill_id)
        if p == "/api/skill-package":
            q = parse_qs(u.query)
            skill_id = (q.get("skill_id") or [""])[0]
            return self._handle_skill_package(skill_id)
        if p == "/api/download":
            q = parse_qs(u.query)
            run_id = (q.get("run") or [""])[0]
            rels = [x for x in (q.get("f") or []) if x]
            run_root = RUNS_DIR.resolve()
            run_dir = (RUNS_DIR / os.path.basename(run_id)).resolve()
            if not rels:
                return self._json({"ok": False, "error": "缺少文件参数 f"}, 400)
            targets = []
            for rel in rels:
                target = (run_dir / rel).resolve()
                if not str(run_dir).startswith(str(run_root)) or not str(target).startswith(str(run_dir)):
                    return self._json({"ok": False, "error": "非法路径"}, 400)
                if not target.is_file():
                    return self._json({"ok": False, "error": f"文件不存在或已清理: {rel}"}, 404)
                targets.append((rel, target))
            from urllib.parse import quote
            if len(targets) == 1:
                rel, target = targets[0]
                ctype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if target.suffix == ".xlsx" else (
                    mimetypes.guess_type(target.name)[0] or "application/octet-stream")
                body = target.read_bytes()
                # 中文文件名走 RFC 5987
                disp = f"attachment; filename*=UTF-8''{quote(target.name)}"
                return self._send(200, body, ctype, {"Content-Disposition": disp})
            # 多选：打包 zip 下载（保留相对路径，如 公司/账户.xlsx）
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for rel, target in targets:
                    arc = rel.replace("\\", "/").lstrip("/")
                    if arc.startswith("out/"):
                        arc = arc[4:]
                    zf.write(target, arcname=arc)
            body = buf.getvalue()
            disp = f"attachment; filename*=UTF-8''{quote(f'金蝶导入模板_{len(targets)}个工作簿.zip')}"
            return self._send(200, body, "application/zip", {"Content-Disposition": disp})
        return self._json({"ok": False, "error": "not found"}, 404)

    def _recent_runs(self):
        path = RUNS_DIR / "dashboard.json"
        if not path.exists():
            return []
        try:
            rows = json.loads(path.read_text(encoding="utf-8"))
            return list(reversed(rows[-20:]))
        except Exception:
            return []

    def _skill_item(self, skill_id: str):
        m = check_skills.check()
        item = next((s for s in m["skills"] if s["id"] == skill_id), None)
        return item

    def _handle_skill_files(self, skill_id: str):
        """返回技能包文件清单（文本文件附带内容，供弹窗预览）。"""
        item = self._skill_item(skill_id)
        if item is None:
            return self._json({"ok": False, "error": f"未知的功能入口: {skill_id}"}, 404)
        base, files = skill_package_entries(item)
        if not base.is_dir():
            return self._json({"ok": False, "error": f"技能目录不存在: {base}"}, 404)
        entries = []
        for rel, f in files:
            size = f.stat().st_size
            is_text = f.suffix.lower() in TEXT_EXTS
            row = {"path": rel, "size": size, "text": is_text, "ext": f.suffix.lower() or "file"}
            if is_text and size <= PKG_TEXT_PREVIEW_MAX:
                try:
                    row["content"] = f.read_text(encoding="utf-8", errors="replace")
                except Exception as exc:  # pragma: no cover
                    row["read_error"] = str(exc)
            entries.append(row)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for rel, f in files:
                z.write(f, f"{base.name}/{rel}")
        zip_bytes = buf.getvalue()
        return self._json({
            "ok": True,
            "skill_id": skill_id,
            "entry": item["entry"],
            "skill": item["skill"],
            "script": item["script"],
            "available": item["available"],
            "errors": item["errors"],
            "package_name": f"{base.name}.zip",
            "package_size": len(zip_bytes),
            "file_count": len(entries),
            "files": entries,
        })

    def _handle_skill_package(self, skill_id: str):
        """打包技能目录并作为 zip 附件下载（含 SKILL.md / scripts / references / assets）。"""
        item = self._skill_item(skill_id)
        if item is None:
            return self._json({"ok": False, "error": f"未知的功能入口: {skill_id}"}, 404)
        base, files = skill_package_entries(item)
        if not base.is_dir() or not files:
            return self._json({"ok": False, "error": f"技能目录为空或不存在: {base}"}, 404)
        body, _, _ = build_skill_zip(item)
        from urllib.parse import quote
        disp = f"attachment; filename={base.name}.zip; filename*=UTF-8''{quote(base.name)}.zip"
        return self._send(200, body, "application/zip", {"Content-Disposition": disp})

    def _handle_avatar(self):
        """接收头像上传：校验为图片后保存为 assets/avatar.<ext>，替换旧头像。"""
        try:
            length = int(self.headers.get("Content-Length") or 0)
            if length <= 0 or length > 8 * 1024 * 1024:
                return self._json({"ok": False, "error": "头像文件为空或过大（上限 5MB）"}, 413)
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            b64 = str(payload.get("content_b64") or "")
            if not b64:
                return self._json({"ok": False, "error": "未收到头像内容"}, 400)
            raw = base64.b64decode(b64)
            if len(raw) > AVATAR_MAX_BYTES:
                return self._json({"ok": False, "error": "头像超过 5MB，请换小一点的图片"}, 413)
            ext = sniff_image_ext(raw)
            if not ext:
                return self._json({"ok": False, "error": "仅支持 JPG / PNG / GIF / WebP 图片"}, 400)
            assets = AVATAR_DIR
            assets.mkdir(parents=True, exist_ok=True)
            old = find_avatar()
            tmp = assets / f".avatar_tmp{ext}"
            tmp.write_bytes(raw)
            target = assets / f"avatar{ext}"
            os.replace(tmp, target)
            if old and old.name != target.name:
                try:
                    old.unlink()
                except OSError:
                    pass
            return self._json({"ok": True, "avatar_url": avatar_url()})
        except Exception as exc:
            return self._json({"ok": False, "error": f"{type(exc).__name__}: {exc}"}, 500)

    def do_POST(self):
        u = urlparse(self.path)
        if u.path == "/api/auth/login":
            return self._handle_login()
        if u.path == "/api/auth/register":
            return self._handle_register()
        if u.path == "/api/auth/logout":
            return self._handle_logout()
        if u.path == "/api/auth/change":
            return self._handle_change()
        if u.path.startswith("/api/") and not self._current_user():
            return self._json({"ok": False, "auth_required": True, "error": "请先登录后再使用"}, 401)
        if u.path == "/api/avatar":
            return self._handle_avatar()
        if u.path != "/api/run":
            return self._json({"ok": False, "error": "not found"}, 404)
        try:
            length = int(self.headers.get("Content-Length") or 0)
            if length <= 0 or length > MAX_UPLOAD_BYTES:
                return self._json({"ok": False, "error_title": "文件过大或为空",
                                   "error": f"上传体积上限 {MAX_UPLOAD_BYTES // (1024 * 1024)}MB。"}, 413)
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            skill_id = str(payload.get("skill_id") or "")
            period = str(payload.get("period") or "").strip()
            files = payload.get("files")
            if isinstance(files, list):
                # 目录型技能（越南发票提取）：{skill_id, dir_name, files:[{path, content_b64}]}
                dir_name = str(payload.get("dir_name") or "").strip()[:120]
                result = run_skill(skill_id, raw=b"", period=period, dir_files=files, dir_name=dir_name)
            else:
                filename = str(payload.get("filename") or "")
                content_b64 = str(payload.get("content_b64") or "")
                if not content_b64:
                    return self._json({"ok": False, "error_title": "未收到文件内容", "error": "请重新选择文件上传。"})
                raw = base64.b64decode(content_b64)
                result = run_skill(skill_id, filename, raw, period)
            return self._json(result)
        except Exception as exc:  # 兜底：任何未捕获异常都返回 JSON，供前端弹错误提示
            import traceback
            traceback.print_exc()
            return self._json({"ok": False, "error_title": "工作台内部错误", "error": f"{type(exc).__name__}: {exc}"}, 500)


def main():
    port = int(os.environ.get("KIKI_PORT") or os.environ.get("WORKBENCH_PORT") or 8765)
    host = (os.environ.get("KIKI_HOST") or "127.0.0.1").strip() or "127.0.0.1"
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    RUNS_DIR.mkdir(parents=True, exist_ok=True)
    auth_mod.ensure_ready()
    names = auth_mod.account_names()
    m = check_skills.check()
    print(f"技能清单校验: {'通过' if m['all_available'] else '未通过'}")
    for s in m["skills"]:
        print(f"  [{'OK' if s['available'] else 'FAIL'}] {s['entry']} <- {s['skill']}")
    srv = ThreadingHTTPServer((host, port), Handler)
    print(f"登录保护: 已启用（已注册账号 {len(names)} 个：{', '.join(names) or '—'}；"
          f"新账号可在登录页「注册新账号」自助创建，或用 tools/set_login.py 管理）")
    print(f"数据目录: {DATA_DIR}（runs / auth.json / sessions.json）")
    if ALLOW_ORIGINS:
        print(f"跨源白名单: {', '.join(ALLOW_ORIGINS)}")
    print(f"工作台已启动: http://{host}:{port}")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()
