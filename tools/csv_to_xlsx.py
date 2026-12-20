#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CSV -> xlsx 预处理（给只吃 .xlsx/.xlsm 的 skill 当入口）

用法:
  python csv_to_xlsx.py <input.csv> [--out output.xlsx] [--sheet-name 名称] [--encoding auto]

约定:
  - 默认输出到源文件同目录，文件名 <stem>.xlsx
  - 编码自动探测: utf-8-sig -> utf-8 -> gb18030 -> utf-16 (可用 --encoding 指定)
  - 分隔符自动探测: 逗号 / 制表符 / 分号
  - 数值(含千分位)转为数字; 带前导零的编码类(凭证号/账号/科目代码)保持文本
  - 日期统一写成 yyyy-mm-dd 文本 (两个流水 skill 的日期解析都接受字符串)
  - 全部单元格不加样式，交由 skill 自己排版
"""
import argparse
import csv
import os
import re
import sys

from openpyxl import Workbook

ENCODINGS = ["utf-8-sig", "utf-8", "gb18030", "utf-16"]
DATE_PATTERNS = [
    re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$"),
    re.compile(r"^(\d{4})(\d{2})(\d{2})$"),
]
NUM_RE = re.compile(r"^[+-]?[\d,]+(?:\.\d+)?$")


def sniff_text(path: str, encoding: str) -> str:
    if encoding and encoding != "auto":
        with open(path, "r", encoding=encoding, newline="") as f:
            return f.read()
    raw = open(path, "rb").read()
    for enc in ENCODINGS:
        try:
            text = raw.decode(enc)
            if enc == "utf-16" and not raw.startswith((b"\xff\xfe", b"\xfe\xff")):
                continue
            return text
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("gb18030", errors="replace")


def sniff_delimiter(text: str) -> str:
    header = text.splitlines()[0] if text.splitlines() else ""
    counts = {d: header.count(d) for d in (",", "\t", ";")}
    return max(counts, key=counts.get) if any(counts.values()) else ","


def normalize_date(v: str):
    for pat in DATE_PATTERNS:
        m = pat.match(v.strip())
        if m:
            y, mo, d = m.groups()
            return f"{y}-{int(mo):02d}-{int(d):02d}"
    return None


def to_cell(v: str):
    if v is None:
        return None
    s = v.strip()
    if s == "":
        return None
    d = normalize_date(s)
    if d:
        return d
    # 前导零的编码类必须保持文本（凭证号 0012、账号 6222...、科目代码 1002.01 不在此列）
    if re.match(r"^0\d+$", s) or re.match(r"^\d{12,}$", s):
        return s
    if NUM_RE.match(s):
        raw = s.replace(",", "")
        return float(raw) if "." in raw else int(raw)
    return s


def convert(csv_path: str, out_path: str, sheet_name: str, encoding: str) -> tuple:
    text = sniff_text(csv_path, encoding)
    delim = sniff_delimiter(text)
    rows = list(csv.reader(text.splitlines(), delimiter=delim))
    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or os.path.splitext(os.path.basename(csv_path))[0])[:31]
    for r in rows:
        if not any(c.strip() for c in r):
            continue
        ws.append([to_cell(c) for c in r])
    wb.save(out_path)
    return len(rows), delim


def main():
    ap = argparse.ArgumentParser(description="CSV -> xlsx 预处理")
    ap.add_argument("source", help="CSV 文件路径")
    ap.add_argument("--out", help="输出 xlsx 路径（默认源文件同目录同名 .xlsx）")
    ap.add_argument("--sheet-name", default="", help="输出工作表名（默认取源文件名）")
    ap.add_argument("--encoding", default="auto", help="编码，默认 auto 探测")
    args = ap.parse_args()

    src = os.path.abspath(args.source)
    if not os.path.isfile(src):
        sys.exit(f"文件不存在: {src}")
    if not src.lower().endswith((".csv", ".txt")):
        sys.exit(f"仅接受 .csv/.txt 输入，当前: {os.path.splitext(src)[1]}")
    out = os.path.abspath(args.out) if args.out else os.path.splitext(src)[0] + ".xlsx"
    n, delim = convert(src, out, args.sheet_name, args.encoding)
    print(f"OK rows={n} delimiter={delim!r} out={out}")


if __name__ == "__main__":
    main()
