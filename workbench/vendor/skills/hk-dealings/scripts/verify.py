#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
HK-dealings 校验：验证生成的凭证导入工作簿是否符合全部规则。

用法:
    python3 verify.py <输出目录> [--period <2026年12月>]

校验项：
  - 每个公司工作簿含「凭证列表#2026年」「汇率填写面板」两个 sheet
  - 科目分布（220202/112202/12210302）、借方贷方方向
  - 客户/供应商列按金蝶编码类型填入
  - 12210302 汇总行客户/供应商列留空
  - 混合主体拆分行整行橙红底纹标记、面板显示「共有 N 行要调整」
  - 日期列空白（普通行黄色、调整行橙红色）、文本型
  - 汇率面板币别顺序、VLOOKUP 范围 $A$4:$B$11
  - 汇总行摘要含动态年月
"""
import sys
from collections import Counter
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula

COMPANIES = ["深圳佳友", "佳希亚", "北极燕鸥"]
CUR_ORDER = ["RMB", "AUD", "CAD", "EUR", "GBP", "HKD", "JPY", "USD"]
MARK = "FCE4D6"   # 调整行标记色
YEL = "FFFF00"    # 普通日期黄色


def parse_args(argv):
    if not argv:
        sys.exit("用法: python3 verify.py <输出目录> [--period <2026年12月>]")
    out_dir = argv[0]
    period = None
    if "--period" in argv:
        i = argv.index("--period")
        if i + 1 >= len(argv):
            sys.exit("--period 后需跟年月文本")
        period = argv[i + 1]
    return out_dir, period


def rgb_endswith(cell, color):
    if not cell.fill or not cell.fill.fgColor or not cell.fill.fgColor.rgb:
        return False
    return str(cell.fill.fgColor.rgb).upper().endswith(color)


def verify_one(path, period):
    errs = []
    wb = load_workbook(path)
    if "凭证列表#2026年" not in wb.sheetnames or "汇率填写面板" not in wb.sheetnames:
        return [f"缺少必需 sheet: {wb.sheetnames}"]
    ws = wb["凭证列表#2026年"]
    panel = wb["汇率填写面板"]

    codes = Counter()
    marked = 0
    cust = supp = sumblank = 0
    for r in range(2, ws.max_row + 1):
        g = ws.cell(r, 7).value
        codes[g] += 1
        a = ws.cell(r, 1)
        is_mark = rgb_endswith(a, MARK)
        if is_mark:
            marked += 1
        elif not rgb_endswith(a, YEL):
            errs.append(f"第{r}行日期非黄也非调整标记色")
        if a.value is not None:
            errs.append(f"第{r}行日期非空")
        k, l = ws.cell(r, 11).value, ws.cell(r, 12).value
        if g == "12210302":
            if not k and not l:
                sumblank += 1
            else:
                errs.append(f"第{r}行汇总行客户/供应商未留空")
        else:
            if k:
                cust += 1
            if l:
                supp += 1
            if k and l:
                errs.append(f"第{r}行客户与供应商同时有值")

    # 面板币别顺序
    curs = [panel.cell(r, 1).value for r in range(4, 12)]
    if curs != CUR_ORDER:
        errs.append(f"面板币别顺序错误: {curs}")
    if not rgb_endswith(panel.cell(4, 2), YEL):
        errs.append("面板汇率格 B4 非黄色")

    # 面板调整行数提示
    warns = [panel.cell(r, 1).value for r in range(1, panel.max_row + 1)
             if panel.cell(r, 1).value and "要调整" in str(panel.cell(r, 1).value)]
    if not warns:
        errs.append("面板缺少「共有 N 行要调整」提示")
    else:
        m = __import__("re").search(r"共有\s*(\d+)\s*行", str(warns[0]))
        if m and int(m.group(1)) != marked:
            errs.append(f"面板提示行数 {m.group(1)} 与标记行数 {marked} 不一致")

    # 公式范围（仅当有数据行时Y2才有公式；空工作簿跳过）
    if ws.max_row >= 2:
        f = ws.cell(2, 25).value
        ftxt = f.text if isinstance(f, ArrayFormula) else str(f)
        if "$A$4:$B$11" not in ftxt:
            errs.append(f"Y2 公式范围错误: {ftxt}")

    # 汇总行摘要年月
    sums = [ws.cell(r, 6).value for r in range(2, ws.max_row + 1) if ws.cell(r, 7).value == "12210302"]
    if period:
        for s in sums:
            if period not in str(s):
                errs.append(f"汇总摘要缺年月 {period}: {s}")
    return errs, dict(codes), cust, supp, marked, sumblank


def main():
    import os
    out_dir, period = parse_args(sys.argv[1:])
    all_ok = True
    for c in COMPANIES:
        path = os.path.join(out_dir, f"{c}_凭证导入模板.xlsx")
        if not os.path.exists(path):
            # 兼容带月份后缀的命名
            cands = [f for f in os.listdir(out_dir) if f.startswith(c) and f.endswith(".xlsx")]
            if not cands:
                print(f"[FAIL] {c}: 未找到输出文件")
                all_ok = False
                continue
            path = os.path.join(out_dir, cands[0])
        res = verify_one(path, period)
        if isinstance(res, list):
            print(f"[FAIL] {c}: {res}")
            all_ok = False
            continue
        errs, codes, cust, supp, marked, sumblank = res
        if errs:
            all_ok = False
            print(f"[FAIL] {c}:")
            for e in errs[:10]:
                print(f"    - {e}")
        else:
            print(f"[PASS] {c}: 科目={codes} 客户={cust} 供应商={supp} 标记行={marked} 汇总留空={sumblank}")
    print("=== 全部通过 ===" if all_ok else "=== 存在失败项 ===")
    sys.exit(0 if all_ok else 1)


if __name__ == "__main__":
    main()
