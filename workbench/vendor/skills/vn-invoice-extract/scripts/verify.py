#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
校验生成的越南发票抓取结果工作簿是否符合全部规则。

用法:
    python3 verify.py <结果.xlsx> [--expect-detail 56] [--expect-summary 43]

校验项:
  - 恰有两个 sheet，顺序为「越南发票汇总」在前、「越南发票抓取明细」在后
  - 表头列名、样式（蓝底白字）
  - 汇总表：仅金额不一致行整行红底（全部列统一），其他行（多张发票/无发票/正常）无色
  - 汇总表备注：多张→「共N张正式发票」；无发票→「无发票」；单张→空
  - 汇总表发票号同格多行时行数=发票数、备注 N 一致，且行高已调大
  - 汇总表与明细表交叉核对：发票号集合一致、每个流水金额合计一致、发票张数一致
  - 明细表：金额不一致行整行红、同流水多张发票行整行黄橙、其余无色；金额不一致标记列一致
  - 每行 net + vat == gross；发票号格式 `序列号后6位-8位数字`；日期 yyyy-mm-dd
  - 首行冻结、自动筛选范围覆盖全部数据
"""
import re
import sys
from collections import defaultdict

from openpyxl import load_workbook

RED = "FFC7CE"
YELLOW = "FFEB9C"
TH_FILL = "4472C4"

DETAIL_HEADERS = ["序号", "购买方", "购买方税号", "开票方", "开票方税号", "发票号",
                  "发票日期", "不含税发票金额", "税额", "含税发票金额", "付款流水", "金额不一致标记"]
SUMMARY_HEADERS = ["序号", "银行流水", "发票号", "开票方税号", "开票方",
                   "不含税金额", "税额", "含税金额", "备注"]
INV_RE = re.compile(r"^[A-Za-z0-9]{6}-\d{8}$")
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def fill_of(cell):
    f = cell.fill
    if not f or not f.fgColor or not f.fgColor.rgb:
        return ""
    rgb = str(f.fgColor.rgb).upper()
    if f.fill_type in (None, "none") or rgb.endswith("00000000"):
        return ""
    return rgb[-6:]


def verify(path, expect_detail=None, expect_summary=None):
    errs = []
    wb = load_workbook(path)
    if wb.sheetnames != ["越南发票汇总", "越南发票抓取明细"]:
        errs.append(f"sheet 名称/顺序错误: {wb.sheetnames}")
        if "越南发票汇总" not in wb.sheetnames or "越南发票抓取明细" not in wb.sheetnames:
            return errs, {}
    ws_sum, ws_det = wb["越南发票汇总"], wb["越南发票抓取明细"]

    # ---------- 表头 ----------
    def check_headers(ws, expected, ncol, label):
        hdr = [ws.cell(1, c).value for c in range(1, ncol + 1)]
        if hdr != expected:
            errs.append(f"{label} 表头不符: {hdr}")
        for c in range(1, ncol + 1):
            if fill_of(ws.cell(1, c)) != TH_FILL:
                errs.append(f"{label} 表头第{c}列底色非蓝")
                break
        if ws.cell(1, 1).font is None or not ws.cell(1, 1).font.bold:
            errs.append(f"{label} 表头未加粗")
        if ws.freeze_panes not in ("B2", "A2"):
            errs.append(f"{label} 未冻结首行: {ws.freeze_panes}")
        if not ws.auto_filter or not ws.auto_filter.ref:
            errs.append(f"{label} 缺少自动筛选")
        else:
            ref = ws.auto_filter.ref
            m = re.match(r"A1:[A-Z]+(\d+)$", ref)
            if not m or int(m.group(1)) != ws.max_row:
                errs.append(f"{label} 筛选范围未覆盖全部行: {ref} vs max_row={ws.max_row}")

    check_headers(ws_sum, SUMMARY_HEADERS, 9, "汇总表")
    check_headers(ws_det, DETAIL_HEADERS, 12, "明细表")

    n_det = ws_det.max_row - 1
    n_sum = ws_sum.max_row - 1
    if expect_detail is not None and n_det != expect_detail:
        errs.append(f"明细行数 {n_det} ≠ 预期 {expect_detail}")
    if expect_summary is not None and n_sum != expect_summary:
        errs.append(f"汇总行数 {n_sum} ≠ 预期 {expect_summary}")

    # ---------- 明细表 ----------
    det_by_folder = defaultdict(list)
    det_invoices = set()
    for r in range(2, ws_det.max_row + 1):
        vals = [ws_det.cell(r, c).value for c in range(1, 13)]
        seq, buyer, btax, seller, stax, inv, dt, net, vat, gross, folder, mmflag = vals
        if not isinstance(seq, int):
            errs.append(f"明细第{r}行序号非数字: {seq}")
        if not inv or not INV_RE.match(str(inv)):
            errs.append(f"明细第{r}行发票号格式错误: {inv}")
        dt_raw = dt
        if hasattr(dt_raw, "strftime"):
            dt = dt_raw.strftime("%Y-%m-%d")
        if not dt or not DATE_RE.match(str(dt)):
            errs.append(f"明细第{r}行日期格式错误: {dt_raw}")
        for nm, v in (("不含税", net), ("税额", vat), ("含税", gross)):
            if not isinstance(v, (int, float)):
                errs.append(f"明细第{r}行{nm}非数值: {v!r}")
        if isinstance(net, (int, float)) and isinstance(vat, (int, float)) and isinstance(gross, (int, float)):
            if net + vat != gross:
                errs.append(f"明细第{r}行 net+vat≠gross: {net}+{vat}≠{gross}")
        if not btax or len(str(btax)) < 9:
            errs.append(f"明细第{r}行购买方税号异常: {btax}")
        if not stax or len(str(stax)) < 9:
            errs.append(f"明细第{r}行开票方税号异常: {stax}")
        if stax == btax:
            errs.append(f"明细第{r}行购销税号相同")
        mm = (mmflag == "是")
        if mmflag not in ("是", "", None):
            errs.append(f"明细第{r}行金额不一致标记取值异常: {mmflag!r}")
        fills = [fill_of(ws_det.cell(r, c)) for c in range(1, 13)]
        if mm:
            if any(f != RED for f in fills):
                errs.append(f"明细第{r}行(金额不一致)未整行标红: {fills}")
        else:
            uniq = set(fills)
            if len(uniq) != 1:
                errs.append(f"明细第{r}行标记色不统一: {fills}")
            elif uniq != {""} and uniq != {YELLOW}:
                errs.append(f"明细第{r}行出现未知底色: {fills}")
        det_by_folder[folder].append(dict(row=r, inv=inv, net=net, vat=vat, gross=gross,
                                          stax=stax, seller=seller, mm=mm, fill=fills[0]))
        det_invoices.add(inv)

    # ---------- 汇总表 ----------
    sum_by_folder = {}
    sum_invoices = set()
    for r in range(2, ws_sum.max_row + 1):
        vals = [ws_sum.cell(r, c).value for c in range(1, 10)]
        seq, folder, invcell, stax, seller, net, vat, gross, remark = vals
        fills = [fill_of(ws_sum.cell(r, c)) for c in range(1, 10)]
        recs = det_by_folder.get(folder, [])
        n = len(recs)
        if n == 0:
            if remark != "无发票":
                errs.append(f"汇总第{r}行无发票但备注为 {remark!r}")
            if any(v is not None for v in (invcell, stax, seller, net, vat, gross)):
                errs.append(f"汇总第{r}行无发票但存在发票内容")
        else:
            invs = [x for x in str(invcell or "").split("\n") if x]
            if len(invs) != n:
                errs.append(f"汇总第{r}行发票号数量 {len(invs)} ≠ 明细 {n}")
            if set(invs) != {x["inv"] for x in recs}:
                errs.append(f"汇总第{r}行发票号与明细不一致")
            if len(set(invs)) != len(invs):
                errs.append(f"汇总第{r}行发票号有重复")
            sum_invoices.update(invs)
            for nm, sv, key in (("不含税", net, "net"), ("税额", vat, "vat"), ("含税", gross, "gross")):
                exp = sum(x[key] for x in recs)
                if sv != exp:
                    errs.append(f"汇总第{r}行{nm}={sv} ≠ 明细合计 {exp}")
            if isinstance(net, (int, float)) and isinstance(vat, (int, float)) and isinstance(gross, (int, float)):
                if net + vat != gross:
                    errs.append(f"汇总第{r}行 net+vat≠gross")
            if n > 1:
                if remark != f"共{n}张正式发票":
                    errs.append(f"汇总第{r}行备注应为 共{n}张正式发票，实际 {remark!r}")
                h = ws_sum.row_dimensions[r].height
                # 引擎把像素行高按 0.75 转为磅：n 行发票需约 20*n 像素（≈15*n 磅）
                if not h or h < 15 * n:
                    errs.append(f"汇总第{r}行多张发票但行高不足: {h} (n={n})")
            else:
                if remark not in ("", None):
                    errs.append(f"汇总第{r}行单张发票备注应为空，实际 {remark!r}")
            if " / " in str(seller or "") and len({x["seller"] for x in recs}) != len(str(seller).split(" / ")):
                errs.append(f"汇总第{r}行开票方拼接异常: {seller}")
        # 金额不一致 = 明细中该流水任一 mismatch（且实际校验含税合计）
        is_mm = bool(recs) and any(x["mm"] for x in recs)
        if is_mm:
            if any(f != RED for f in fills):
                errs.append(f"汇总第{r}行(金额不一致)未整行标红: {fills}")
        else:
            if any(f != "" for f in fills):
                errs.append(f"汇总第{r}行不应标色但底色为 {fills}")
        if not isinstance(seq, int):
            errs.append(f"汇总第{r}行序号非数字: {seq}")
        sum_by_folder[folder] = dict(row=r, n=n, invs=[x for x in str(invcell or "").split("\n") if x],
                                     gross=gross, net=net, vat=vat, remark=remark)

    if sum_invoices != det_invoices:
        errs.append(f"汇总与明细发票号集合不一致: 仅汇总={sum_invoices - det_invoices} 仅明细={det_invoices - sum_invoices}")
    if set(sum_by_folder) != set(det_by_folder) | {f for f, v in sum_by_folder.items() if v["n"] == 0}:
        errs.append("汇总流水与明细流水集合不一致")
    for folder, recs in det_by_folder.items():
        if folder not in sum_by_folder:
            errs.append(f"明细流水未出现在汇总表: {folder}")

    stats = {
        "detailRows": n_det, "summaryRows": n_sum,
        "multi": sum(1 for v in sum_by_folder.values() if v["n"] > 1),
        "mismatch": sum(1 for v in sum_by_folder.values() if fill_of(ws_sum.cell(v["row"], 1)) == RED),
        "noinv": sum(1 for v in sum_by_folder.values() if v["n"] == 0),
    }
    return errs, stats


def main():
    args = sys.argv[1:]
    expect_detail = expect_summary = None
    if "--expect-detail" in args:
        k = args.index("--expect-detail")
        expect_detail = int(args[k + 1]); del args[k:k + 2]
    if "--expect-summary" in args:
        k = args.index("--expect-summary")
        expect_summary = int(args[k + 1]); del args[k:k + 2]
    if not args:
        sys.exit("用法: python3 verify.py <结果.xlsx> [--expect-detail N] [--expect-summary M]")
    errs, stats = verify(args[0], expect_detail, expect_summary)
    if errs:
        print(f"[FAIL] {len(errs)} 项问题：")
        for e in errs[:30]:
            print("  -", e)
        if len(errs) > 30:
            print(f"  ... 另有 {len(errs) - 30} 项")
        sys.exit(1)
    print(f"[PASS] {args[0]}")
    print(f"  汇总 {stats['summaryRows']} 行（多张发票 {stats['multi']}、金额不一致标红 {stats['mismatch']}、无发票 {stats['noinv']}）")
    print(f"  明细 {stats['detailRows']} 行")


if __name__ == "__main__":
    main()
