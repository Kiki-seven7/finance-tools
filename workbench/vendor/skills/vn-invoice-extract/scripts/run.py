#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
VN-invoice-extract 主编排：从「付款流水文件夹（内含 PDF）」一键生成越南发票抓取结果工作簿。

用法:
    python3 run.py <付款根目录> <输出目录> [--manual manual.json] [--name 结果文件名.xlsx]
                   [--force-extract] [--skip-extract] [--allow-pending]

流程:
    1. extract_text.py  批量提取 PDF 文本 -> <工作目录>/txt/
    2. parse.py         识别正式增值税发票、抓取 10 字段、金额对比 -> invoices.json
    3. build_rows.py    生成汇总表 + 明细表行数据 -> display_rows.json
    4. buildxlsx.mjs    构建 xlsx（同名旧文件先备份）
    5. verify.py        全量校验

工作目录: <输出目录>/.vn-invoice-work/
    txt/、manual.json、invoices.json、display_rows.json、spec.mjs、backup_<时间戳>/

环境依赖:
    - Python 3（标准库即可；校验脚本需 openpyxl）
    - Node.js
    - WorkBuddy 桌面端：workbuddy-pdf 提取引擎 + 本机 editor_sdk（buildxlsx 引擎依赖）
"""
import json
import os
import shutil
import subprocess
import sys
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
BUILDXLSX = os.path.join(HERE, "buildxlsx.mjs")
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import xlsx_build  # noqa: E402  构建器选择：editor_sdk 或 openpyxl 便携构建器
SPEC = os.path.join(HERE, "spec.mjs")
EXTRACT = os.path.join(HERE, "extract_text.py")
PARSE = os.path.join(HERE, "parse.py")
BUILD_ROWS = os.path.join(HERE, "build_rows.py")
VERIFY = os.path.join(HERE, "verify.py")


def run(cmd, env=None):
    print(f"\n>>> {' '.join(cmd)}")
    return subprocess.run(cmd, check=True, env=env)


def main():
    argv = sys.argv[1:]
    KNOWN_FLAGS = {"--force-extract", "--skip-extract", "--allow-pending"}
    opts = {"--manual": None, "--name": "越南发票抓取结果.xlsx"}
    flags = set()
    rest = []
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in KNOWN_FLAGS:
            flags.add(a)
            i += 1
        elif a in opts:
            if i + 1 >= len(argv):
                sys.exit(f"{a} 后需跟参数值")
            opts[a] = argv[i + 1]
            i += 2
        else:
            rest.append(a)
            i += 1
    if len(rest) < 2:
        sys.exit("用法: python3 run.py <付款根目录> <输出目录> [--manual manual.json] "
                 "[--name 结果文件名.xlsx] [--force-extract] [--skip-extract] [--allow-pending]")
    base, out_dir = os.path.abspath(rest[0]), os.path.abspath(rest[1])
    if not os.path.isdir(base):
        sys.exit(f"付款根目录不存在: {base}")
    os.makedirs(out_dir, exist_ok=True)
    work = os.path.join(out_dir, ".vn-invoice-work")
    os.makedirs(work, exist_ok=True)

    # manual 文件同步到工作目录
    manual_path = opts["--manual"]
    work_manual = os.path.join(work, "manual.json")
    if manual_path:
        manual_path = os.path.abspath(manual_path)
        if not os.path.exists(manual_path):
            sys.exit(f"manual 文件不存在: {manual_path}")
        if os.path.abspath(manual_path) != os.path.abspath(work_manual):
            shutil.copyfile(manual_path, work_manual)
    if os.path.exists(work_manual):
        manual_path = work_manual

    # Step 1: 提取文本
    if "--skip-extract" in flags and os.path.exists(os.path.join(work, "txt", "index.tsv")):
        print("\n[Step 1] 跳过文本提取（--skip-extract，复用已有 txt/）")
    else:
        cmd = [sys.executable, EXTRACT, base, work]
        if "--force-extract" in flags:
            cmd.append("--force")
        run(cmd)

    # Step 2: 解析
    cmd = [sys.executable, PARSE, work, "--out", os.path.join(work, "invoices.json")]
    if manual_path:
        cmd += ["--manual", manual_path]
    run(cmd)

    inv = json.load(open(os.path.join(work, "invoices.json"), encoding="utf-8"))
    unresolved = inv.get("unresolvedPending", [])
    if unresolved and "--allow-pending" not in flags:
        print("\n=== 存在提取失败且未人工补录的 PDF，已中止 ===")
        for p in unresolved:
            print(f"  #{p['id']} {p['rel']} ({p['reason']})")
        print("处理方式：用 PNG 视觉读取这些 PDF，将字段写入 manual.json（格式见 references/manual_example.json），"
              "然后重跑本命令。若确认它们不是正式发票，可加 {\"rel\": \"<相对路径>\", \"formal\": false}。")
        sys.exit(2)

    # Step 3: 行数据
    display = os.path.join(work, "display_rows.json")
    run([sys.executable, BUILD_ROWS, os.path.join(work, "invoices.json"), display])
    disp = json.load(open(display, encoding="utf-8"))

    # Step 4: 构建 xlsx
    out_xlsx = os.path.join(out_dir, opts["--name"])
    if not out_xlsx.lower().endswith(".xlsx"):
        out_xlsx += ".xlsx"
    if os.path.exists(out_xlsx):
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup = os.path.join(work, f"backup_{stamp}")
        os.makedirs(backup, exist_ok=True)
        shutil.move(out_xlsx, os.path.join(backup, os.path.basename(out_xlsx)))
        print(f"\n已备份旧版 -> {backup}")
    work_spec = os.path.join(work, "spec.mjs")
    shutil.copyfile(SPEC, work_spec)
    env = dict(os.environ, VN_DISPLAY_ROWS=os.path.abspath(display))
    builder = xlsx_build.build(work_spec, out_xlsx, run=lambda cmd, env=None: run(cmd, env=env), env=env)
    print(f"\n[xlsx 构建器: {builder}]")

    # Step 5: 校验
    s = disp["summary"]
    run([sys.executable, VERIFY, out_xlsx,
         "--expect-detail", str(s["detailRows"]), "--expect-summary", str(s["summaryRows"])])

    print("\n=== 完成 ===")
    print(f"输出文件: {out_xlsx}")
    print(f"汇总 {s['summaryRows']} 行 | 明细 {s['detailRows']} 张正式发票 | "
          f"金额不一致 {s['mismatch']} 个 | 多张发票 {s['multi']} 个 | 无发票 {s['noinv']} 个")
    if unresolved:
        print(f"注意：仍有 {len(unresolved)} 份提取失败的 PDF 未人工确认（--allow-pending）。")


if __name__ == "__main__":
    main()
