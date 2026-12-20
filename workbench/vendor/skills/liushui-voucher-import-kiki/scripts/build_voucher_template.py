#!/usr/bin/env python3
"""Generate a fixed Kingdee K3 Cloud voucher import template from a bank statement.

Only the bank statement path is required. The voucher template, account mapping,
business rules and styling are bundled in this script.
"""
import argparse
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADERS = [
    "日期", "凭证字", "凭证号", "附件数", "分录序号", "摘要", "科目代码", "科目名称",
    "借方金额", "贷方金额", "客户", "供应商", "职员", "项目", "部门", "存货",
    "自定义辅助核算1", "自定义辅助核算2", "自定义辅助核算3", "自定义辅助核算4",
    "数量", "单价", "原币金额", "币别", "汇率",
]

# (账户归属公司, 日记账) -> 科目代码 / 科目名称 / 是否可用
# 取自用户提供的固定账户映射表；已注销账户保留在说明页但不参与生成。
BANK_MAP = {
    ("深圳佳友", "[RMB银行日记账]向西路RMB"): ("100201", "银行存款_中国银行向西路RMB 769274959082", True),
    ("深圳佳友", "[RMB银行日记账]向西路USD"): ("100202", "银行存款_中国银行向西路USD 753674952424", True),
    ("深圳佳友", "[RMB银行日记账]佳友农业银行RMB"): ("100203", "银行存款_农业银行RMB 41-007100040043482", True),
    ("深圳佳友", "2026年之前已注销"): ("100204", "银行存款_中国银行向西路定期 757579009456", False),
    ("深圳佳友", "2026年之前已注销2"): ("100205", "银行存款_宁波银行深圳分行RMB 730501220000421213", False),
    ("深圳佳友", "[RMB银行日记账]中信银行RMB"): ("100206", "银行存款_中信银行RMB 8110301013700612358", True),
    ("深圳佳友", "[USD银行日记账]WCA USD"): ("100207", "银行存款_WCA", True),
    ("深圳佳友", "[USD银行日记账]PAYPAL USD"): ("100208", "银行存款_PAYPAL", True),
    ("深圳佳友", "[JPY银行日记账]向西路JPY"): ("100209", "银行存款_中国银行向西路JPY 757579546284", True),
    ("深圳佳友", "[RMB银行日记账]佳友招行RMB"): ("100210", "银行存款_招商银行RMB 755942415810001", True),
    ("深圳佳友", "[RMB银行日记账]佳友招行USD"): ("100211", "银行存款_招商银行USD 755942415832001", True),
    ("深圳佳友", "[RMB银行日记账]佳友农业银行9176 RMB"): ("100212", "银行存款_农业银行RMB 41-007000040049176", True),
    ("深圳佳友", "[RMB银行日记账]佳友招行HKD"): ("100213", "银行存款_招商银行HKD 755942415832001", True),
    ("北极燕鸥", "[RMB银行日记账]北极燕鸥中行RMB"): ("100201", "银行存款_中国银行的深圳向西支行 767975522531", True),
    ("北极燕鸥", "[RMB银行日记账]北极燕鸥中行USD"): ("100202", "银行存款_中国银行向西路USD 775775515917", True),
    ("佳希亚", "[RMB银行日记账]中国银行向西路）佳希亚RMB"): ("100201", "银行存款_向西路RMB758876469596", True),
    ("佳希亚", "[RMB银行日记账]中国银行向西路）佳希亚USD"): ("100202", "银行存款_向西路USD741947643571", True),
    ("佳希亚", "[RMB银行日记账]平安银行（佳希亚原卓业）RMB"): ("100203", "银行存款_平安银行1101481428108", True),
}

COLUMN_ALIASES = {
    "日记账": ["日记账", "银行账户", "账户"],
    "日期": ["日期", "交易日期", "记账日期"],
    "摘要": ["摘要", "对方户名", "对方单位", "交易摘要"],
    "支出金额": ["支出金额", "付款金额", "借方发生额", "支出", "付款"],
    "账户归属公司": ["账户归属公司", "归属公司", "公司名称"],
    "业务类型": ["业务类型"],
    "凭证号": ["凭证号", "凭证字号"],
    "凭证摘要": ["凭证摘要"],
    "辅助核算": ["辅助核算", "供应商编码", "供应商代码", "供应商"],
    "缺票人": ["缺票人", "缺票", "是否缺票"],
    "汇率": ["汇率"],
}

YELLOW = PatternFill("solid", fgColor="FFFF00")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WIDTHS = [12, 8, 9, 8, 10, 42, 11, 46, 14, 14, 14, 18, 10, 10, 10, 10,
          18, 18, 18, 18, 9, 9, 14, 8, 9]


def money(value):
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def resolve_columns(header, optional=()):
    """Locate source columns by exact alias first, then substring."""
    names = [str(h).strip() if h is not None else "" for h in header]
    resolved = {}
    for canonical, aliases in COLUMN_ALIASES.items():
        found = None
        for alias in aliases:
            if alias in names:
                found = alias
                break
        if found is None:
            for alias in aliases:
                for name in names:
                    if name and alias in name:
                        found = name
                        break
                if found:
                    break
        if found is None:
            if canonical in optional:
                resolved[canonical] = None
                continue
            raise ValueError(
                f"缺少必要列「{canonical}」；可用列：{'、'.join(n for n in names if n)}"
            )
        resolved[canonical] = names.index(found)
    return resolved


def parse_date(value):
    if isinstance(value, (datetime, date)):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日",
                "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return value


def parse_voucher(value, fallback):
    text = str(value or "").strip()
    match = re.match(r"^(\D*)(\d+)$", text)
    if match:
        return (match.group(1) or "记"), int(match.group(2))
    return "记", fallback


def currency_of(journal, rate):
    upper = str(journal).upper()
    for token in ("USD", "JPY", "HKD"):
        if token in upper:
            return token
    return "RMB" if Decimal(str(rate)) == 1 else "RMB"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", required=True, help="本次上传的银行流水 .xlsx 文件路径")
    parser.add_argument("--out", help="输出 .xlsx 路径；默认写到源文件同目录")
    args = parser.parse_args()

    source = Path(args.source).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(source)
    if source.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("仅支持 .xlsx / .xlsm；老式 .xls 请先另存为 .xlsx")

    ws_src = openpyxl.load_workbook(source, data_only=True).active
    header = [c.value for c in ws_src[1]]
    cols = resolve_columns(header, optional={"缺票人"})
    records = [r for r in ws_src.iter_rows(min_row=2, values_only=True)
               if any(v not in (None, "") for v in r)]

    seq = defaultdict(int)
    out_rows = []
    pending = []
    used_keys = set()
    supplier_short = 0
    skipped_no_voucher = 0

    for lineno, rec in enumerate(records, start=2):
        voucher_raw = rec[cols["凭证号"]]
        if voucher_raw is None or str(voucher_raw).strip() == "":
            skipped_no_voucher += 1
            continue
        journal = str(rec[cols["日记账"]] or "").strip()
        company = str(rec[cols["账户归属公司"]] or "").strip()
        key = (company, journal)
        if key not in BANK_MAP:
            raise ValueError(f"第 {lineno} 行账户未配置映射：公司={company!r}，日记账={journal!r}")
        bank_code, bank_name, active = BANK_MAP[key]
        if not active:
            raise ValueError(f"第 {lineno} 行使用了已注销账户：{journal}")
        used_keys.add(key)

        biz = str(rec[cols["业务类型"]] or "").strip()
        # 仅「供应商」「手续费」有专属分录；其余任何业务类型均按 1001 库存现金暂记待确认。

        raw_value = rec[cols["支出金额"]]
        if raw_value in (None, ""):
            raise ValueError(f"第 {lineno} 行支出金额为空")
        raw = money(raw_value)
        rate_value = rec[cols["汇率"]]
        rate = Decimal(str(rate_value)) if rate_value not in (None, "") else Decimal("1")
        local = money(raw * rate)
        currency = currency_of(journal, rate)
        word, number = parse_voucher(voucher_raw, lineno - 1)
        voucher = f"{word}{number}"
        voucher_summary = str(rec[cols["凭证摘要"]] or rec[cols["摘要"]] or "").strip()
        detail = str(rec[cols["摘要"]] or "").strip()
        supplier = rec[cols["辅助核算"]]
        supplier_code = str(supplier).strip() if supplier not in (None, "") else None
        if supplier_code and supplier_code.startswith("供应商-"):
            # 导入模板只保留编码本身，剔除「供应商-」前缀，其余内容原样保留
            supplier_code = supplier_code[len("供应商-"):]
        missing_col = cols.get("缺票人")
        missing_ticket = rec[missing_col] if missing_col is not None else None
        has_missing_ticket = missing_ticket is not None and str(missing_ticket).strip() not in ("", "nan")
        txn_date = parse_date(rec[cols["日期"]])

        def emit(desc, code, name, debit=None, credit=None, warn=False, aux=None,
                 orig=None, cur=None, fx=None):
            seq[voucher] += 1
            out_rows.append((
                [txn_date, word, number, 0, seq[voucher], desc, code, name,
                 float(debit) if debit is not None else None,
                 float(credit) if credit is not None else None,
                 None, aux, None, None, None, None,
                 None, None, None, None, None, None,
                 float(orig if orig is not None else raw),
                 cur if cur is not None else currency,
                 float(fx if fx is not None else rate)],
                warn,
            ))

        if biz == "供应商":
            cost_desc = "确认成本" + detail
            emit(voucher_summary, "220202", "应付账款_外部", debit=local, aux=supplier_code)
            emit(voucher_summary, bank_code, bank_name, credit=local)
            if has_missing_ticket:
                supplier_short += 1
            else:
                emit(cost_desc, "540101", "主营业务成本_开票成本", debit=local)
                emit(cost_desc, "220202", "应付账款_外部", credit=local, aux=supplier_code)
            if not supplier_code:
                pending.append([len(pending) + 1, voucher, txn_date, detail, float(raw),
                                currency, float(rate), float(local),
                                "供应商辅助核算编码缺失，需补充后导入"])
        elif biz == "手续费":
            # 借方手续费行统一按 RMB 入账：原币金额取本笔贷方金额（本币金额），汇率置 1。
            emit(voucher_summary, "560303", "财务费用_手续费", debit=local,
                 orig=local, cur="RMB", fx=Decimal("1"))
            emit(voucher_summary, bank_code, bank_name, credit=local)
        else:
            # 除「供应商」「手续费」外的所有业务类型：借方暂记 1001 库存现金，整行标黄待人工确认；贷方为银行存款。
            emit(voucher_summary, "1001", "库存现金", debit=local, warn=True)
            emit(voucher_summary, bank_code, bank_name, credit=local, warn=True)
            pending.append([len(pending) + 1, voucher, txn_date, detail, float(raw),
                            currency, float(rate), float(local),
                            f"业务类型为“{biz}”，借方科目暂记 1001 库存现金，需人工确认；整行已标黄"])

    balances = defaultdict(lambda: [Decimal("0"), Decimal("0")])
    for row, _ in out_rows:
        key = f"{row[1]}{row[2]}"
        balances[key][0] += Decimal(str(row[8] or 0))
        balances[key][1] += Decimal(str(row[9] or 0))
        if row[8] is not None and row[9] is not None:
            raise RuntimeError("同一分录行不可同时有借方和贷方金额")
    unbalanced = {k: (str(a), str(b)) for k, (a, b) in balances.items() if a != b}
    if unbalanced:
        raise RuntimeError(f"存在借贷不平凭证：{unbalanced}")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "凭证导入模板"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER

    for row, warn in out_rows:
        ws.append(row)
        r = ws.max_row
        for c in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            if warn:
                cell.fill = YELLOW
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        for c in (9, 10, 23):
            ws.cell(row=r, column=c).number_format = "0.00"
        ws.cell(row=r, column=25).number_format = "0.00##"
        if warn:
            note = "借方科目暂记 1001 库存现金（业务类型非供应商/手续费），需人工确认后再导入。"
            ws.cell(row=r, column=7).comment = Comment(note, "流水凭证导入_kiki")
    for i, width in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{ws.max_row}"

    ws2 = wb.create_sheet("待确认事项")
    ws2.append(["序号", "凭证字号", "日期", "对方单位/摘要", "原币金额", "币别", "汇率",
                "本币金额", "说明"])
    for item in pending:
        ws2.append(item)
        r = ws2.max_row
        for c in range(1, 10):
            ws2.cell(row=r, column=c).fill = YELLOW
            ws2.cell(row=r, column=c).border = BORDER
        ws2.cell(row=r, column=3).number_format = "yyyy-mm-dd"
        ws2.cell(row=r, column=5).number_format = "0.00"
        ws2.cell(row=r, column=8).number_format = "0.00"
    for cell in ws2[1]:
        cell.fill = HEADER_FILL
        cell.font = Font(bold=True)
    for col, width in zip("ABCDEFGHI", [7, 12, 12, 42, 14, 8, 9, 14, 46]):
        ws2.column_dimensions[col].width = width
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("账户映射")
    ws3.append(["账户归属公司", "日记账", "科目代码", "科目名称", "币别", "本次状态"])
    for (company, journal), (code, name, active) in BANK_MAP.items():
        status = "已注销" if not active else ("本次使用" if (company, journal) in used_keys else "未使用")
        ws3.append([company, journal, code, name, currency_of(journal, 1), status])
    for cell in ws3[1]:
        cell.fill = HEADER_FILL
        cell.font = Font(bold=True)
    for col, width in zip("ABCDEF", [16, 38, 12, 48, 8, 14]):
        ws3.column_dimensions[col].width = width

    out = Path(args.out).expanduser().resolve() if args.out else source.with_name(
        f"金蝶凭证导入模板_{source.stem}.xlsx")
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    total = sum((a for a, _ in balances.values()), Decimal("0"))
    print(f"输出文件：{out}")
    print(f"流水 {len(records)} 笔 -> 分录 {len(out_rows)} 行，凭证 {len(balances)} 张，待确认 {len(pending)} 笔")
    print(f"凭证号为空已跳过 {skipped_no_voucher} 笔（不生成凭证）")
    print(f"其中缺票人非空的供应商 {supplier_short} 笔，仅生成前两行（无确认成本分录）")
    print(f"借方合计 {total:.2f} / 贷方合计 {total:.2f}，逐凭证平衡")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(f"生成失败：{exc}", file=sys.stderr)
        sys.exit(1)
