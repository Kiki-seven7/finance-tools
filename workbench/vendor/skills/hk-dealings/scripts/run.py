#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
HK-dealings 主编排：一键从银行流水生成三家公司金蝶凭证导入工作簿。

用法:
    python3 run.py <银行流水.xlsx> <输出目录> [--sheet <sheet名>] [--period <2026年12月>]

流程:
    1. prepare_data.py  提取/拆分/编码回填 -> vouchers.json
    2. gen_specs.mjs    生成三份 spec_*.mjs
    3. buildxlsx.mjs    构建三份 xlsx（不覆盖已有文件，自动备份旧版）
    4. verify.py        全量校验

环境依赖:
    - Python 3 + openpyxl
    - Node.js
    - WorkBuddy 桌面端常驻的本机 editor_sdk（buildxlsx 引擎通过它生成并计算公式）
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
GEN_SPECS = os.path.join(HERE, "gen_specs.mjs")
PREPARE = os.path.join(HERE, "prepare_data.py")
VERIFY = os.path.join(HERE, "verify.py")
COMPANIES = ["深圳佳友", "佳希亚", "北极燕鸥"]


def parse_args(argv):
    if len(argv) < 2:
        sys.exit("用法: python3 run.py <银行流水.xlsx> <输出目录> [--sheet <sheet名>] [--period <2026年12月>]")
    src, out_dir = argv[0], argv[1]
    sheet = None
    period = None
    if "--sheet" in argv:
        sheet = argv[argv.index("--sheet") + 1]
    if "--period" in argv:
        period = argv[argv.index("--period") + 1]
    return os.path.abspath(src), os.path.abspath(out_dir), sheet, period


def run(cmd, **kwargs):
    print(f"\n>>> {' '.join(cmd)}")
    return subprocess.run(cmd, check=True, **kwargs)


def main():
    src, out_dir, sheet, period_override = parse_args(sys.argv[1:])
    if not os.path.exists(src):
        sys.exit(f"源文件不存在: {src}")
    os.makedirs(out_dir, exist_ok=True)

    # 工作目录：输出目录下的 .hk-dealings-work
    work = os.path.join(out_dir, ".hk-dealings-work")
    os.makedirs(work, exist_ok=True)
    vouchers = os.path.join(work, "vouchers.json")

    # Step 1: 数据准备
    cmd = [sys.executable, PREPARE, src, vouchers]
    if sheet:
        cmd += ["--sheet", sheet]
    run(cmd)

    # 读取 period（供摘要与校验用）
    with open(vouchers, encoding="utf-8") as f:
        period = json.load(f).get("period")
    if period_override:
        period = period_override
    print(f"期间(period): {period}")

    # Step 2: 生成 spec
    run(["node", GEN_SPECS, vouchers, work])

    # Step 3: 构建 xlsx（先备份旧版，因为 buildxlsx 不覆盖）
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = os.path.join(work, f"backup_{stamp}")
    outputs = []
    for c in COMPANIES:
        spec = os.path.join(work, f"spec_{c}.mjs")
        out_xlsx = os.path.join(out_dir, f"{c}_凭证导入模板.xlsx")
        if os.path.exists(out_xlsx):
            os.makedirs(backup, exist_ok=True)
            shutil.move(out_xlsx, os.path.join(backup, os.path.basename(out_xlsx)))
            print(f"已备份旧版 -> {backup}")
        builder = xlsx_build.build(spec, out_xlsx, run=lambda cmd, env=None: run(cmd, env=env))
        print(f"    [xlsx 构建器: {builder}]")
        outputs.append(out_xlsx)

    # Step 4: 校验
    run([sys.executable, VERIFY, out_dir, "--period", period])

    print("\n=== 完成 ===")
    for p in outputs:
        print(f"  {p}")
    print("待手工填写：汇率面板本月汇率、主表日期列，并核对标红的混合主体行。")


if __name__ == "__main__":
    main()
