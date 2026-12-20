#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
HK-dealings 数据准备：从银行流水 Excel 直接生成 vouchers.json

合并了原流程的三步：提取目标主体行 -> 混合主体拆分 + 年月判断 -> 金蝶编码回填。

用法:
    python3 prepare_data.py <银行流水.xlsx> <输出vouchers.json> [--sheet <sheet名>]

输出 JSON 结构:
{
  "companies": {公司: {expense: [...], income: [...]}},
  "voucherMeta": {公司: {expense: {...}, income: {...}}},
  "mixedGroups": int,
  "period": "2026年12月"
}
"""
import json
import re
import sys
from collections import defaultdict, Counter
from openpyxl import load_workbook

# ---------- 业务常量 ----------
COMPANIES = ["深圳佳友", "佳希亚", "北极燕鸥"]
LABEL_FALLBACK = {"深圳佳友": "香港佳友"}
NUM = re.compile(r"\d[\d,]*(?:\.\d+)?")


def parse_args(argv):
    if len(argv) < 2:
        sys.exit("用法: python3 prepare_data.py <银行流水.xlsx> <输出vouchers.json> [--sheet <sheet名>]")
    src, out = argv[0], argv[1]
    sheet = None
    if "--sheet" in argv:
        i = argv.index("--sheet")
        if i + 1 >= len(argv):
            sys.exit("--sheet 后需跟 sheet 名")
        sheet = argv[i + 1]
    return src, out, sheet


def pick_sheet(wb, sheet_name):
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            sys.exit(f"指定的 sheet 不存在: {sheet_name}; 可选: {wb.sheetnames}")
        return wb[sheet_name]
    # 自动找含"香港佳友"的 sheet，否则取第一个 sheet
    for name in wb.sheetnames:
        if "香港佳友" in name:
            return wb[name]
    return wb[wb.sheetnames[0]]


def cell_str(ws, r, c):
    v = ws.cell(r, c).value
    return "" if v is None else str(v)


def num_or_none(ws, r, c):
    v = ws.cell(r, c).value
    if v is None or v == "":
        return None
    return v


def parse_mixed(subject):
    """解析混合主体文本，如 '深圳佳友USD17,564.76佳希亚11105' -> {公司: 金额}"""
    i1, i2 = subject.find("深圳佳友"), subject.find("佳希亚")
    if i1 < 0 or i2 <= i1:
        return None
    seg1 = subject[i1 + len("深圳佳友"):i2]
    seg2 = subject[i2 + len("佳希亚"):]
    m1, m2 = NUM.search(seg1), NUM.search(seg2)
    if not m1 or not m2:
        return None
    return {
        "深圳佳友": float(m1.group().replace(",", "")),
        "佳希亚": float(m2.group().replace(",", "")),
    }


def parse_kingdee(raw):
    """解析金蝶编码列：客户-KHxxx / 供应商-GYSxxx / 裸 KHxxx"""
    o = "" if raw is None else str(raw)
    if o.startswith("客户-"):
        return {"code": o[len("客户-"):], "type": "customer", "raw": o}
    if o.startswith("供应商-"):
        return {"code": o[len("供应商-"):], "type": "supplier", "raw": o}
    code = o.split("-", 1)[1] if "-" in o else o
    typ = "supplier" if code.startswith("GYS") else "customer"
    return {"code": code, "type": typ, "raw": o}


def parse_voucher(raw):
    """凭证号 '-' 后的部分：JY-转37 -> (转, 37)"""
    tail = raw.split("-", 1)[1] if "-" in raw else raw
    m = re.match(r"([^\d]*)(\d+)", tail)
    return (m.group(1), int(m.group(2))) if m else (tail, None)


def main():
    src, out, sheet_name = parse_args(sys.argv[1:])
    wb = load_workbook(src, data_only=True, read_only=True)
    ws = pick_sheet(wb, sheet_name)
    print(f"读取 sheet: {ws.title} (共 {ws.max_row} 行)")

    # 1) 从日期列(B列)判断年月，用于汇总行摘要
    ym = Counter()
    for r in range(2, ws.max_row + 1):
        subj = cell_str(ws, r, 9)
        if subj not in COMPANIES:
            continue
        d = ws.cell(r, 2).value
        if d is not None and hasattr(d, "year"):
            ym[(d.year, d.month)] += 1
    if not ym:
        sys.exit("银行流水中未找到目标主体的日期，无法确定年月")
    (year, month), _ = ym.most_common(1)[0]
    period = f"{year}年{month}月"
    print(f"从银行流水判断的年月: {period}  分布: {dict(ym)}")

    # 2) 提取目标主体行 + 混合主体行
    exact_rows, mixed_rows = [], []
    for r in range(2, ws.max_row + 1):
        subj = cell_str(ws, r, 9)
        is_exact = subj in COMPANIES
        is_mixed = (not is_exact) and sum(n in subj for n in COMPANIES) >= 2
        if not (is_exact or is_mixed):
            continue
        direction = "income" if num_or_none(ws, r, 4) is not None else "expense"
        amount = num_or_none(ws, r, 4) if direction == "income" else num_or_none(ws, r, 5)
        row = {
            "srcRow": r,
            "subject": subj,
            "voucherRaw": cell_str(ws, r, 14),
            "abstract": cell_str(ws, r, 16),   # 第二个摘要列(P列)
            "amount": amount,
            "currency": cell_str(ws, r, 18),
            "kingdee": parse_kingdee(ws.cell(r, 15).value),
            "isMixed": is_mixed,
        }
        (mixed_rows if is_mixed else exact_rows).append(row)
    print(f"精确主体行={len(exact_rows)}  混合主体行={len(mixed_rows)}")

    data = {c: {"expense": [], "income": []} for c in COMPANIES}

    # 3a) 精确行直接归集
    for row in exact_rows:
        c = row["subject"]
        if c not in data:
            continue
        # 用原始收入/支出列判断方向：有收入数则为收入凭证，否则为支出凭证
        direction = "income" if num_or_none(ws, row["srcRow"], 4) is not None else "expense"
        data[c][direction].append({
            "amount": row["amount"], "currency": row["currency"], "abstract": row["abstract"],
            "voucherRaw": row["voucherRaw"], "srcRow": row["srcRow"], "split": False,
            "kingdee": row["kingdee"],
        })

    # 3b) 混合行按组拆分（同描述同凭证同币种同方向合并为一组，避免重复拆分）
    groups = defaultdict(list)
    for row in mixed_rows:
        direction = "income" if num_or_none(ws, row["srcRow"], 4) is not None else "expense"
        key = (row["subject"], row["abstract"], row["voucherRaw"], row["currency"], direction)
        groups[key].append(row)

    unresolved = []
    for key, items in groups.items():
        subject, abstract, voucher_raw, currency, direction = key
        parsed = parse_mixed(subject)
        row_sum = round(sum(x["amount"] for x in items), 2)
        if parsed is None or abs(round(sum(parsed.values()), 2) - row_sum) > 0.02:
            unresolved.append((subject, row_sum, parsed))
            continue
        for company, amt in parsed.items():
            data[company][direction].append({
                "amount": amt, "currency": currency, "abstract": abstract,
                "voucherRaw": voucher_raw, "srcRow": items[0]["srcRow"], "split": True,
                "kingdee": items[0]["kingdee"],
            })
    if unresolved:
        print("警告: 未解析的混合主体组:", unresolved)

    # 4) 凭证字/号
    voucher_meta = {}
    for c in COMPANIES:
        voucher_meta[c] = {}
        for direction in ("expense", "income"):
            vraws = sorted({d["voucherRaw"] for d in data[c][direction]})
            zi, hao = parse_voucher(vraws[0]) if vraws else ("转", None)
            voucher_meta[c][direction] = {"字": zi, "号": hao, "raw": vraws}

    # 5) 明细按源行号排序
    for c in COMPANIES:
        for direction in ("expense", "income"):
            data[c][direction].sort(key=lambda x: x["srcRow"])

    result = {
        "companies": data,
        "voucherMeta": voucher_meta,
        "mixedGroups": len(groups),
        "period": period,
    }
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"已写出: {out}")
    for c in COMPANIES:
        for d in ("expense", "income"):
            print(f"  {c}/{d}: {len(data[c][d])} 行, 凭证={voucher_meta[c][d]['字']}{voucher_meta[c][d]['号']}")


if __name__ == "__main__":
    main()
