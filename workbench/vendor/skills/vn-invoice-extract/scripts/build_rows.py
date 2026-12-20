#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
由 invoices.json 生成两张表的行数据 display_rows.json：
  1) 越南发票汇总：按付款流水（银行流水）一行，同文件夹多张发票时发票号同格换行
  2) 越南发票抓取明细：每张正式发票一行（无备注列，仅金额不一致标记列）

用法:
    python3 build_rows.py <invoices.json> <display_rows.json>

标记规则:
    汇总表 —— 仅「含税合计 ≠ 支付VND金额」的行整行标红（mismatch），
              多张发票行、无发票行均不标色，仅用备注文字说明。
    明细表 —— 金额不一致行标红（mismatch）；同一流水多张正式发票行标黄橙（multi）；
              其余不标色（normal）。
"""
import json
import sys
from collections import defaultdict
from datetime import date

DETAIL_HEADERS = ["序号", "购买方", "购买方税号", "开票方", "开票方税号", "发票号",
                  "发票日期", "不含税发票金额", "税额", "含税发票金额", "付款流水", "金额不一致标记"]
SUMMARY_HEADERS = ["序号", "银行流水", "发票号", "开票方税号", "开票方",
                   "不含税金额", "税额", "含税金额", "备注"]


def main():
    if len(sys.argv) < 3:
        sys.exit("用法: python3 build_rows.py <invoices.json> <display_rows.json>")
    inv_path, out_path = sys.argv[1], sys.argv[2]
    d = json.load(open(inv_path, encoding="utf-8"))
    records = d["records"]
    folders = [f["name"] for f in d.get("paymentFolders", [])]

    groups = defaultdict(list)
    for r in records:
        groups[r["folder"]].append(r)

    # ---------- Sheet2 明细 ----------
    detail_rows = []
    for i, r in enumerate(records, 1):
        n = len(groups[r["folder"]])
        mark = "mismatch" if r.get("mismatch") else ("multi" if n > 1 else "normal")
        detail_rows.append({
            "seq": i,
            "buyer": r["buyer"], "buyerTax": r["buyerTax"],
            "seller": r["seller"], "sellerTax": r["sellerTax"],
            "invoiceNo": r["invoiceField"], "date": r["date"],
            "net": r["net"], "vat": r["vat"], "gross": r["gross"],
            "folder": r["folder"], "mismatch": bool(r.get("mismatch")),
            "mark": mark,
        })

    # ---------- Sheet1 汇总 ----------
    summary_rows = []
    row_heights = {}
    for i, f in enumerate(folders, 1):
        recs = groups.get(f, [])
        if not recs:
            row = {
                "seq": i, "folder": f, "invoiceNos": [],
                "sellerTax": "", "seller": "",
                "net": None, "vat": None, "gross": None,
                "remark": "无发票", "mark": "normal", "count": 0,
            }
        else:
            mismatch = any(r.get("mismatch") for r in recs)
            n = len(recs)
            # 汇总表仅金额不一致整行标红，其余不标色
            mark = "mismatch" if mismatch else "normal"
            remark = f"共{n}张正式发票" if n > 1 else ""
            sellers = sorted({r["seller"] for r in recs})
            taxes = sorted({r["sellerTax"] for r in recs})
            row = {
                "seq": i, "folder": f,
                "invoiceNos": [r["invoiceField"] for r in recs],
                "sellerTax": " / ".join(taxes),
                "seller": " / ".join(sellers),
                "net": sum(r["net"] for r in recs),
                "vat": sum(r["vat"] for r in recs),
                "gross": sum(r["gross"] for r in recs),
                "remark": remark, "mark": mark, "count": n,
            }
            if n > 1:
                # 发票号同格分行：每张一行，行高按行数给足（Excel 行号 = 序号 + 1）
                row_heights[str(i + 1)] = 20 * n + 10
        summary_rows.append(row)

    out = {
        "detailHeaders": DETAIL_HEADERS,
        "detailRows": detail_rows,
        "summaryHeaders": SUMMARY_HEADERS,
        "summaryRows": summary_rows,
        "summaryRowHeights": row_heights,
        "summary": {
            "detailRows": len(detail_rows),
            "summaryRows": len(summary_rows),
            "multi": sum(1 for r in summary_rows if r["count"] > 1),
            "mismatch": sum(1 for r in summary_rows if r["mark"] == "mismatch"),
            "noinv": sum(1 for r in summary_rows if r["count"] == 0),
            "multiFolders": [(r["folder"], r["count"]) for r in summary_rows if r["count"] > 1],
            "noinvFolders": [r["folder"] for r in summary_rows if r["count"] == 0],
            "mismatchFolders": [r["folder"] for r in summary_rows if r["mark"] == "mismatch"],
        },
        "generatedAt": date.today().isoformat(),
    }
    json.dump(out, open(out_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    s = out["summary"]
    print(f"明细行: {s['detailRows']}  汇总行: {s['summaryRows']}")
    print(f"汇总: 多张发票 {s['multi']}  金额不一致 {s['mismatch']}  无发票 {s['noinv']}")
    print(f"多张发票流水: {s['multiFolders']}")
    print(f"金额不一致流水: {s['mismatchFolders']}")


if __name__ == "__main__":
    main()
