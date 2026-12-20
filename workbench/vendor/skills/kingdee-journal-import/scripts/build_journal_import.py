#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""金蝶日记账导入模板生成器。

读取银行流水 Excel（公式列取缓存显示值），按「账户归属公司 / 账户」拆分，
每个账户生成一个独立的单工作表工作簿，表头固定为金蝶日记账导入模板 10 列，
日期写为文本字符串 yyyy-mm-dd，并应用客户/供应商辅助核算清空规则。

用法：
  python build_journal_import.py --source <银行流水.xlsx> [--out-root <目录>]
                                 [--sheet <sheet名>] [--header-row 1]
                                 [--date-mode text|date] [--no-clear-rule]
                                 [--summary-json <路径>]

依赖：openpyxl（缺失时自动 pip 安装）。
"""
import argparse
import json
import sys
from collections import OrderedDict
from datetime import date, datetime
from pathlib import Path

try:
    import openpyxl
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

# ---------------- 固定配置（金蝶日记账导入模板） ----------------
HEADERS = ["日期", "流水号", "摘要", "账户对方科目", "辅助核算",
           "对方户名", "对方银行", "收入", "支出", "备注"]
WIDTHS = [13, 24, 30, 16, 24, 18, 18, 14, 14, 40]

# 源表列名 -> 内部字段。列名按文字匹配、前后去空格；找不到则报错。
COLUMN_MAP = {
    "日记账": "account",             # 账户标识，用于拆工作簿
    "日期": "date",
    "摘要": "voucher_no",            # 映射到模板「流水号」
    "凭证摘要": "summary",           # 映射到模板「摘要」
    "账户对方科目": "counter_account",
    "辅助核算": "assist",
    "收入金额": "income",
    "支出金额": "expense",
    "日记账备注": "remark",          # 映射到模板「备注」
    "账户归属公司": "company",       # 用于拆文件夹；缺失时归入「未分配公司」
    "业务类型": "business_type",     # 用于清空规则；缺失时跳过清空规则
}
REQUIRED = ["account", "date", "voucher_no", "summary", "counter_account",
            "assist", "income", "expense", "remark"]
BAD_CHARS = '\\/:*?"<>|[]'
ACCOUNT_PREFIX_END = "]"            # [RMB银行日记账]xxx -> xxx


def log(msg):
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        print(str(msg).encode("ascii", "ignore").decode(), flush=True)


def safe_name(text, limit=31):
    for ch in BAD_CHARS:
        text = text.replace(ch, "")
    text = text.strip() or "未命名"
    return text[:limit]


def short_account(account):
    """去掉 [RMB银行日记账] 前缀，得到账户短名。"""
    if ACCOUNT_PREFIX_END in account:
        account = account.split(ACCOUNT_PREFIX_END, 1)[1]
    return safe_name(account)


def norm(value):
    if value is None:
        return None
    if isinstance(value, str) and not value.strip():
        return None
    return value


def to_number(value):
    """保留原生数字；兼容带千分位/货币符号/括号负数的字符串。"""
    if value is None or isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        s = value.strip().replace(",", "").replace("¥", "").replace("￥", "").replace(" ", "")
        if not s:
            return None
        neg = s.startswith("(") and s.endswith(")")
        if neg:
            s = s[1:-1]
        try:
            num = float(s)
            return -num if neg else num
        except ValueError:
            return value
    return value


def to_date(value, date_mode):
    """日期 -> yyyy-mm-dd 文本（text）或 date 对象（date）。"""
    if value is None:
        return None
    if isinstance(value, (datetime, date)):
        d = value.date() if isinstance(value, datetime) else value
    elif isinstance(value, (int, float)):
        d = from_excel(value)
        d = d.date() if isinstance(d, datetime) else d
    elif isinstance(value, str) and value.strip():
        s = value.strip()
        if date_mode == "text":
            return s  # 已是文本则原样保留
        try:
            d = datetime.strptime(s, "%Y-%m-%d").date()
        except ValueError:
            return s
    else:
        return None
    return d.strftime("%Y-%m-%d") if date_mode == "text" else d


def resolve_fields(business_type, counter, assist, apply_clear_rule):
    """清空规则：客户/供应商业务，辅助核算须含本类型关键词，否则清空两项。"""
    if apply_clear_rule and business_type in ("客户", "供应商"):
        if not isinstance(assist, str) or business_type not in assist:
            return None, None, True
    return counter, assist, False


def locate_header(ws, wanted_row):
    """在指定行定位列；若不匹配，自动在前若干行寻找最匹配的一行。"""
    def mapping_of(values):
        m = {}
        for idx, val in enumerate(values):
            key = COLUMN_MAP.get(str(val).strip()) if val is not None else None
            if key and key not in m:
                m[key] = idx
        return m

    best_row, best_map = wanted_row, {}
    scan_rows = [wanted_row] + [r for r in range(1, min(11, (ws.max_row or 1) + 1)) if r != wanted_row]
    for r in scan_rows:
        values = next(ws.iter_rows(min_row=r, max_row=r, values_only=True))
        m = mapping_of(values)
        if len(m) > len(best_map):
            best_row, best_map = r, m
        if len(best_map) == len(COLUMN_MAP):
            break
    missing = [f for f in REQUIRED if f not in best_map]
    if missing:
        raise ValueError(
            f"无法在表头定位必要列：{missing}。请检查源表列名或 --header-row。"
            f"当前识别到的列映射：{best_map}"
        )
    return best_row, best_map


def read_source(src, sheet, header_row):
    """data_only=True + 按行流式读取，避免逐格随机访问，取公式缓存显示值。"""
    wb = load_workbook(src, data_only=True, read_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    actual_header, colmap = locate_header(ws, header_row)
    records = []
    for values in ws.iter_rows(min_row=actual_header + 1, values_only=True):
        if all(v is None for v in values):
            continue
        rec = {}
        for key, col in colmap.items():
            rec[key] = values[col] if col < len(values) else None
        records.append(rec)
    wb.close()
    return records, colmap, actual_header


def make_styles():
    def xl_color(css):
        v = css.removeprefix("#").upper()
        return "FF" + v
    thin = Side(style="thin", color=xl_color("#BFBFBF"))
    return (
        PatternFill(fill_type="solid", fgColor=xl_color("#4472C4")),
        Font(bold=True, color=xl_color("#FFFFFF"), name="微软雅黑", size=10),
        Font(name="微软雅黑", size=10),
        Border(left=thin, right=thin, top=thin, bottom=thin),
    )


def write_workbook(items, path, date_mode, apply_clear_rule):
    """一个账户 -> 一个工作簿（单工作表）。"""
    name = short_account(items[0]["account"])
    wb = Workbook()
    ws = wb.active
    ws.title = name
    wb.properties.title = f"{name}日记账导入模板"

    header_fill, header_font, body_font, border = make_styles()
    ws.append(HEADERS)
    for idx, width in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 24

    cleared = 0
    income = expense = 0.0
    for item in items:
        counter, assist, did_clear = resolve_fields(
            norm(item.get("business_type")), norm(item.get("counter_account")),
            norm(item.get("assist")), apply_clear_rule)
        cleared += 1 if did_clear else 0
        inc = to_number(item.get("income"))
        exp = to_number(item.get("expense"))
        income += inc or 0
        expense += exp or 0
        ws.append([
            to_date(item.get("date"), date_mode),
            item.get("voucher_no"),
            item.get("summary"),
            counter,
            assist,
            None,  # 对方户名：源表无对应字段，留空
            None,  # 对方银行：源表无对应字段，留空
            inc,
            exp,
            item.get("remark"),
        ])
        r = ws.max_row
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=r, column=col)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(
                horizontal="left" if col in (2, 3, 5, 10) else "center",
                vertical="center", wrap_text=col in (3, 5, 10))
        ws.cell(row=r, column=1).number_format = "@" if date_mode == "text" else "yyyy-mm-dd"
        for col in (8, 9):
            ws.cell(row=r, column=col).number_format = "#,##0.00"

    last_row = len(items) + 1
    ws.freeze_panes = "A2"
    if last_row >= 11:
        ws.auto_filter.ref = f"A1:J{last_row}"
    wb.save(path)
    return dict(account=name, rows=len(items), income=round(income, 2),
                expense=round(expense, 2), cleared=cleared, path=str(path))


def unique_path(path):
    if not path.exists():
        return path
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = path.with_name(f"{path.stem}_{stamp}{path.suffix}")
    i = 2
    while candidate.exists():
        candidate = path.with_name(f"{path.stem}_{stamp}_{i}{path.suffix}")
        i += 1
    return candidate


def main():
    ap = argparse.ArgumentParser(description="金蝶日记账导入模板生成器")
    ap.add_argument("--source", required=True, help="本次上传的银行流水 Excel 文件路径")
    ap.add_argument("--out-root", help="输出根目录，默认源文件同目录下的『银行流水』")
    ap.add_argument("--sheet", help="源表名，默认第一个工作表")
    ap.add_argument("--header-row", type=int, default=1, help="表头行号，默认 1")
    ap.add_argument("--date-mode", choices=["text", "date"], default="text",
                    help="日期写法：text=文本 yyyy-mm-dd（默认）；date=日期类型")
    ap.add_argument("--no-clear-rule", action="store_true",
                    help="不应用客户/供应商辅助核算清空规则")
    ap.add_argument("--summary-json", help="将校验摘要写入该 JSON 路径")
    args = ap.parse_args()

    src = Path(args.source).resolve()
    if not src.exists():
        raise SystemExit(f"源文件不存在：{src}")
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        raise SystemExit(f"仅支持 .xlsx / .xlsm，当前为 {src.suffix}")

    out_root = Path(args.out_root).resolve() if args.out_root else src.parent / "银行流水"
    out_root.mkdir(parents=True, exist_ok=True)

    records, colmap, header_row = read_source(src, args.sheet, args.header_row)
    log(f"源表读取：{len(records)} 行；表头行 {header_row}；列映射 {colmap}")

    grouped = OrderedDict()
    for rec in records:
        company = safe_name(str(norm(rec.get("company")) or "未分配公司"), 50)
        account = str(norm(rec.get("account")) or "未命名账户")
        grouped.setdefault((company, account), []).append(rec)

    apply_rule = not args.no_clear_rule
    outputs = []
    for (company, account), items in grouped.items():
        folder = out_root / company
        folder.mkdir(parents=True, exist_ok=True)
        target = unique_path(folder / f"{short_account(account)}.xlsx")
        out = write_workbook(items, target, args.date_mode, apply_rule)
        out["company"] = company
        outputs.append(out)

    summary = dict(
        source=str(src),
        out_root=str(out_root),
        total_rows=len(records),
        workbooks=len(outputs),
        income=round(sum(o["income"] for o in outputs), 2),
        expense=round(sum(o["expense"] for o in outputs), 2),
        cleared_rows=sum(o["cleared"] for o in outputs),
        date_mode=args.date_mode,
        clear_rule=apply_rule,
        files=outputs,
    )
    log("生成完成：" + json.dumps({k: v for k, v in summary.items() if k != "files"},
                                ensure_ascii=False))
    for o in outputs:
        log(f"  {o['company']}/{o['account']}: {o['rows']} 行, 收入 {o['income']}, "
            f"支出 {o['expense']}, 清空 {o['cleared']} -> {o['path']}")

    if args.summary_json:
        Path(args.summary_json).write_text(
            json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
