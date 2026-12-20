#!/usr/bin/env python3
"""
计提收入+成本 —— 一键生成脚本

从含「应收明细表 / 开票收入 / 应付明细表 / 开票成本」四张源表的工作簿，
生成含「未开票收入 / 未开票成本 / 凭证导入模板」三个 sheet 的结果工作簿。

用法:
    python generate.py <输入工作簿.xlsx> [输出工作簿.xlsx] [--period 2026年11月]

依赖: openpyxl (>=3.1)
"""
import argparse
import os
import re
import sys
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖 openpyxl，请先执行: pip install openpyxl")


# ---------------------------------------------------------------- 基础工具
def num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def txt(v):
    return "" if v is None else str(v).strip()


def key(code, cur):
    return (txt(code), txt(cur))


def find_sheet(wb, *keywords):
    """按关键字模糊定位 sheet 名（忽略空格/大小写）。"""
    for ws in wb.worksheets:
        name = re.sub(r"\s+", "", ws.title).lower()
        if all(re.sub(r"\s+", "", k).lower() in name for k in keywords):
            return ws
    return None


def find_header(ws, header_text, max_scan=12):
    """在前 max_scan 行中查找某个单元格等于 header_text 的行号(1-based)。"""
    for r in range(1, min(ws.max_row, max_scan) + 1):
        for c in range(1, ws.max_column + 1):
            if txt(ws.cell(r, c).value) == header_text:
                return r
    return 0


def col_by_header(ws, row, *candidates):
    """在指定行按候选表头名定位列号，返回第一个命中。"""
    for c in range(1, ws.max_column + 1):
        v = txt(ws.cell(row, c).value)
        for cand in candidates:
            if v == cand:
                return c
    return 0


# ---------------------------------------------------------------- 源表解析
def parse_detail(ws):
    """应收/应付明细表：金蝶编码, 币种, 金额原币, 折合RMB, 结算对象"""
    hr = find_header(ws, "金蝶编码") or 1
    c_code = col_by_header(ws, hr, "金蝶编码") or 10
    c_cur = col_by_header(ws, hr, "币种") or 7
    c_amt = col_by_header(ws, hr, "应收金额", "应付金额") or 8
    c_rmb = col_by_header(ws, hr, "应收(折合RMB)", "应付(折合RMB)", "应收（折合RMB）", "应付（折合RMB）") or 9
    c_obj = col_by_header(ws, hr, "结算对象") or 2
    agg = defaultdict(lambda: [0.0, 0.0])
    obj_by_code = defaultdict(set)
    for r in range(hr + 1, ws.max_row + 1):
        code = txt(ws.cell(r, c_code).value)
        cur = txt(ws.cell(r, c_cur).value)
        if not code or not cur:
            continue
        k = key(code, cur)
        agg[k][0] += num(ws.cell(r, c_amt).value)
        agg[k][1] += num(ws.cell(r, c_rmb).value)
        o = txt(ws.cell(r, c_obj).value)
        if o and o != "-":
            obj_by_code[code].add(o)
    return agg, obj_by_code


def parse_invoice_income(ws):
    """开票收入：金蝶编码, 币种, 原币(空退金额), 折合RMB(空退原币*汇率), 结算对象"""
    hr = find_header(ws, "金蝶编码") or 1
    c_code = col_by_header(ws, hr, "金蝶编码") or 25
    c_cur = col_by_header(ws, hr, "币种") or 21
    c_orig = col_by_header(ws, hr, "原币") or 23
    c_rmb = col_by_header(ws, hr, "折合合计(CNY)", "折合合计（CNY）", "折合RMB") or 24
    c_amt = col_by_header(ws, hr, "金额") or 10
    c_rate = col_by_header(ws, hr, "汇率") or 22
    c_obj = col_by_header(ws, hr, "结算对象") or 20
    agg = defaultdict(lambda: [0.0, 0.0])
    obj_by_code = defaultdict(set)
    for r in range(hr + 1, ws.max_row + 1):
        code = txt(ws.cell(r, c_code).value)
        cur = txt(ws.cell(r, c_cur).value)
        if not code or not cur:
            continue
        w = ws.cell(r, c_orig).value
        x = ws.cell(r, c_rmb).value
        orig = num(w) if (w not in (None, "")) else num(ws.cell(r, c_amt).value)
        rmb = num(x) if (x not in (None, "")) else orig * num(ws.cell(r, c_rate).value)
        k = key(code, cur)
        agg[k][0] += orig
        agg[k][1] += rmb
        o = txt(ws.cell(r, c_obj).value)
        if o and o != "-":
            obj_by_code[code].add(o)
    return agg, obj_by_code


def parse_invoice_cost(ws):
    """开票成本(多级表头)：金蝶编码, 币种, 原币(空退借方原币), 折合RMB(空退借方本位币), 结算对象；跳期初"""
    hr = find_header(ws, "金蝶编码")
    if not hr:
        raise ValueError("开票成本表未找到「金蝶编码」表头")
    c_code = col_by_header(ws, hr, "金蝶编码") or 17
    c_cur = col_by_header(ws, hr, "币种") or 13
    c_obj = col_by_header(ws, hr, "结算对象") or 12
    c_rate = col_by_header(ws, hr, "汇率") or 14
    c_orig = col_by_header(ws, hr, "原币") or 15
    c_rmb = col_by_header(ws, hr, "折合合计(CNY)", "折合合计（CNY）", "折合RMB") or 16
    # 借方金额下的 原币/本位币（表头在 hr-1 行）
    borrow_orig = col_by_header(ws, hr - 1, "原币") or 6
    borrow_rmb = col_by_header(ws, hr - 1, "本位币") or 7
    agg = defaultdict(lambda: [0.0, 0.0])
    obj_by_code = defaultdict(set)
    for r in range(hr + 1, ws.max_row + 1):
        code = txt(ws.cell(r, c_code).value)
        cur = txt(ws.cell(r, c_cur).value)
        if not code or not cur:
            continue
        if "期初余额" in txt(ws.cell(r, 4).value):
            continue
        o = ws.cell(r, c_orig).value
        p = ws.cell(r, c_rmb).value
        orig = num(o) if (o not in (None, "")) else num(ws.cell(r, borrow_orig).value)
        rmb = num(p) if (p not in (None, "")) else num(ws.cell(r, borrow_rmb).value)
        k = key(code, cur)
        agg[k][0] += orig
        agg[k][1] += rmb
        obj = txt(ws.cell(r, c_obj).value)
        if obj and obj != "-":
            obj_by_code[code].add(obj)
    return agg, obj_by_code


# ---------------------------------------------------------------- 样式
THIN = Side(style="thin", color="D0D5DD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F3B57")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=11)
TOTAL_FILL = PatternFill("solid", fgColor="E8EFF7")
TOTAL_FONT = Font(bold=True)
NEG_FONT = Font(color="C00000")
YELLOW = PatternFill("solid", fgColor="FFFFFF00")
NUMFMT = '#,##0.00;[Red]-#,##0.00;"-"'
RATEFMT = "0.0000"


def build_summary_sheet(ws, rows, title_word, period):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:J1")
    c = ws["A1"]
    c.value = f"本月应计提未开票{title_word}汇总（{period}）"
    c.font = Font(bold=True, size=14, color="1F3B57")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.merge_cells("A2:J2")
    c = ws["A2"]
    c.value = ("口径：未开票 = 总金额 − 开票金额（开票含往期、含在总金额中）；按「金蝶编码 + 币种」聚合；"
               "负数表示开票大于当月计提，说明列标注冲减往期。")
    c.font = Font(size=9, italic=True, color="667085")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 30
    headers = ["结算对象", "金蝶编码", "币种",
               f"总{title_word}(原币)", f"总{title_word}(折合RMB)",
               "开票原币", "开票折合RMB",
               f"未开票{title_word}(原币)", f"未开票{title_word}(折合RMB)", "说明"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(3, col, h)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[3].height = 32
    r = 4
    for row in rows:
        for col, v in enumerate(row, 1):
            cell = ws.cell(r, col, round(v, 2) if isinstance(v, float) else v)
            cell.border = BORDER
            if col >= 4:
                cell.number_format = NUMFMT
                cell.alignment = Alignment(horizontal="right")
                if isinstance(cell.value, (int, float)) and cell.value < 0:
                    cell.font = NEG_FONT
            else:
                cell.alignment = Alignment(horizontal="left" if col == 1 else "center")
        r += 1
    # 合计
    total = ["合计", "", ""] + [round(sum(x[col - 1] for x in rows), 2) for col in range(4, 10)]
    for col, v in enumerate(total, 1):
        cell = ws.cell(r, col, v)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = BORDER
        if col >= 4:
            cell.number_format = NUMFMT
            cell.alignment = Alignment(horizontal="right")
        else:
            cell.alignment = Alignment(horizontal="center")
    for col, w in enumerate([36, 16, 9, 18, 20, 16, 18, 20, 22, 24], 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:J{r-1}"


VOUCHER_HEADERS = ["日期", "凭证字", "凭证号", "附件数", "分录序号", "摘要", "科目代码", "科目名称",
                   "借方金额", "贷方金额", "客户", "供应商", "职员", "项目", "部门", "存货",
                   "自定义辅助核算类别", "自定义辅助核算编码", "自定义辅助核算类别1", "自定义辅助核算编码1",
                   "数量", "单价", "原币金额", "币别", "汇率"]


def build_voucher_sheet(ws, summary_rev, summary_cost):
    ws.sheet_view.showGridLines = False
    for col, h in enumerate(VOUCHER_HEADERS, 1):
        cell = ws.cell(1, col, h)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 30
    widths = [13, 9, 10, 9, 10, 16, 11, 24, 16, 16, 16, 16, 9, 9, 9, 9,
              18, 18, 18, 18, 9, 9, 16, 8, 10]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    r = 2
    balance = defaultdict(lambda: [0.0, 0.0])
    yellow_rows = []

    def emit(seq, memo, code_acc, name, debit, credit, cust, supp, orig, cur):
        nonlocal r
        vals = [None, "转", None, 0, seq, memo, code_acc, name, debit, credit,
                cust, supp, None, None, None, None, None, None, None, None,
                None, None, orig, cur, None]
        rate = None
        if abs(num(orig)) > 1e-9:
            amt = num(debit) if num(debit) != 0 else num(credit)
            rate = round(amt / num(orig), 4)
            if rate < 0:
                rate = None
        for col, v in enumerate(vals, 1):
            cell = ws.cell(r, col, v)
            cell.border = BORDER
            if col == 25:
                cell.number_format = RATEFMT
                cell.alignment = Alignment(horizontal="right")
                if rate is None:
                    yellow_rows.append(r)
            elif col in (9, 10, 23):
                cell.number_format = NUMFMT
                cell.alignment = Alignment(horizontal="right")
            elif col in (1, 3, 6):
                cell.fill = YELLOW
        ws.cell(r, 25).value = rate
        if rate is None:
            for col in range(1, 26):
                ws.cell(r, col).fill = YELLOW
        r += 1

    def process(rows, word, is_revenue):
        nonlocal r
        groups = {}
        for row in rows:
            obj, code, cur = row[0], row[1], row[2]
            orig, rmb = row[7], row[8]
            if abs(orig) < 1e-9 and abs(rmb) < 1e-9:
                continue
            if row[9]:  # 说明含冲减 → 放到组尾但保持借贷方向
                pass
            groups.setdefault(cur, []).append(row)
        for cur, grp in groups.items():
            if is_revenue:
                for i, row in enumerate(grp, 1):
                    emit(i, f"计提{word}", "112202", "应收账款_外部",
                         row[8], None, row[1], None, row[7], cur)
                emit(len(grp) + 1, f"计提{word}", "500102", "主营业务收入_未开票收入",
                     None, round(sum(x[8] for x in grp), 2), None, None,
                     round(sum(x[7] for x in grp), 2), cur)
            else:
                emit(1, f"计提{word}", "540102", "主营业务成本_成本",
                     round(sum(x[8] for x in grp), 2), None, None, None,
                     round(sum(x[7] for x in grp), 2), cur)
                for i, row in enumerate(grp, 2):
                    emit(i, f"计提{word}", "220202", "应付账款_外部",
                         None, row[8], None, row[1], row[7], cur)
            balance[cur][0] += sum(x[8] for x in grp)
            balance[cur][1] += sum(x[8] for x in grp)

    process(summary_rev, "收入", True)
    process(summary_cost, "成本", False)
    ws.freeze_panes = "A2"
    return r - 2, balance, len(yellow_rows)


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser(description="计提收入+成本 一键生成")
    ap.add_argument("input", help="含四张源表的工作簿路径")
    ap.add_argument("output", nargs="?", help="输出工作簿路径（默认输出到输入同目录）")
    ap.add_argument("--period", default="", help="期间标签，如 2026年11月（默认从数据推断）")
    args = ap.parse_args()

    src = os.path.abspath(args.input)
    if not os.path.exists(src):
        sys.exit(f"输入文件不存在: {src}")
    out = os.path.abspath(args.output) if args.output else os.path.join(
        os.path.dirname(src), "计提未开票收入成本结果.xlsx")

    wb = openpyxl.load_workbook(src, data_only=True)
    ws_ar = find_sheet(wb, "应收", "明细")
    ws_ap = find_sheet(wb, "应付", "明细")
    ws_ir = find_sheet(wb, "开票", "收入")
    ws_ic = find_sheet(wb, "开票", "成本")
    missing = [n for n, ws in [("应收明细表", ws_ar), ("应付明细表", ws_ap),
                               ("开票收入", ws_ir), ("开票成本", ws_ic)] if ws is None]
    if missing:
        sys.exit(f"缺少源表: {', '.join(missing)}")

    ar, obj_ar = parse_detail(ws_ar)
    ap_, obj_ap = parse_detail(ws_ap)
    ir, obj_ir = parse_invoice_income(ws_ir)
    ic, obj_ic = parse_invoice_cost(ws_ic)

    # 金蝶编码 -> 结算对象集合（收入侧取应收+开票收入；成本侧取应付+开票成本）
    obj_rev, obj_cost = defaultdict(set), defaultdict(set)
    for d in (obj_ar, obj_ir):
        for code, objs in d.items():
            obj_rev[code] |= objs
    for d in (obj_ap, obj_ic):
        for code, objs in d.items():
            obj_cost[code] |= objs

    period = args.period or "本期"
    if not args.period and ws_ar.max_row > 1:
        for r in range(2, min(ws_ar.max_row, 20) + 1):
            v = ws_ar.cell(r, 1).value
            if v:
                m = re.search(r"(20\d{2})[-/年](\d{1,2})", str(v))
                if m:
                    period = f"{m.group(1)}年{int(m.group(2))}月"
                    break

    def assemble(detail, inv, obj_map, word):
        rows = []
        for k in sorted(set(detail) | set(inv)):
            t = detail.get(k, [0.0, 0.0])
            i = inv.get(k, [0.0, 0.0])
            objs = sorted(obj_map.get(k[0], set()))
            note = f"冲减往期未开票{word}" if (k in inv and k not in detail) else ""
            rows.append([ "；".join(objs), k[0], k[1], t[0], t[1], i[0], i[1],
                          t[0] - i[0], t[1] - i[1], note ])
        return rows

    rev_rows = assemble(ar, ir, obj_rev, "收入")
    cost_rows = assemble(ap_, ic, obj_cost, "成本")

    out_wb = openpyxl.Workbook()
    ws1 = out_wb.active
    ws1.title = "未开票收入"
    build_summary_sheet(ws1, rev_rows, "收入", period)
    ws2 = out_wb.create_sheet("未开票成本")
    build_summary_sheet(ws2, cost_rows, "成本", period)
    ws3 = out_wb.create_sheet("凭证导入模板")
    n_voucher, bal, n_yellow = build_voucher_sheet(ws3, rev_rows, cost_rows)
    out_wb.save(out)

    # 报告
    def tot(rows, idx):
        return round(sum(x[idx] for x in rows), 2)
    print(f"输出文件: {out}")
    print(f"期间: {period}")
    print(f"未开票收入: {len(rev_rows)} 组 | 原币 {tot(rev_rows,7):,.2f} | 折合RMB {tot(rev_rows,8):,.2f}")
    print(f"未开票成本: {len(cost_rows)} 组 | 原币 {tot(cost_rows,7):,.2f} | 折合RMB {tot(cost_rows,8):,.2f}")
    print(f"凭证明细行: {n_voucher} | 汇率异常整行标黄: {n_yellow}")
    for cur, v in sorted(bal.items()):
        print(f"  {cur}: 借 {v[0]:,.2f} / 贷 {v[1]:,.2f} {'平衡' if abs(v[0]-v[1])<0.01 else '不平衡!'}")


if __name__ == "__main__":
    main()
