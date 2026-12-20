#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成冒烟测试用的样例数据（与真实业务数据无关，仅用于验证工作台链路）。"""
from pathlib import Path

import openpyxl

OUT = Path(__file__).resolve().parent / "samples"
OUT.mkdir(parents=True, exist_ok=True)

BANK_HEADER = ["日记账", "日期", "摘要", "凭证摘要", "账户对方科目", "辅助核算", "收入金额", "支出金额",
               "日记账备注", "账户归属公司", "业务类型", "凭证号", "缺票人", "汇率"]
ACCT = "[RMB银行日记账]向西路RMB"
BANK_ROWS = [
    [ACCT, "2026-12-01", "付S001货款", "付S001货款", "220202", "供应商-S001", None, 1234.50, "", "深圳佳友", "供应商", "0012", "", 1],
    [ACCT, "2026-12-01", "银行手续费", "银行手续费", "560303", "", None, 35.00, "", "深圳佳友", "手续费", "0013", "", 1],
    [ACCT, "2026-12-02", "收C009货款", "收C009货款", "112202", "客户-C009", 5000.00, None, "", "深圳佳友", "客户", "", "", 1],
    [ACCT, "2026-12-03", "收不明款项", "收不明款项", "1001", "供应商-X", 200.00, None, "", "深圳佳友", "客户", "", "", 1],
    [ACCT, "2026-12-05", "其他业务支出", "其他业务支出", "1001", "", None, 88.00, "", "深圳佳友", "其他", "0015", "", 1],
]


def make_bank_xlsx():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "银行流水"
    ws.append(BANK_HEADER)
    for r in BANK_ROWS:
        ws.append(r)
    p = OUT / "银行流水样例.xlsx"
    wb.save(p)
    return p


def make_bank_csv():
    import csv
    p = OUT / "银行流水样例_GBK.csv"
    with open(p, "w", encoding="gb18030", newline="") as f:
        w = csv.writer(f)
        w.writerow(BANK_HEADER)
        for r in BANK_ROWS:
            w.writerow(["" if v is None else v for v in r])
    return p


def make_accrual_xlsx():
    wb = openpyxl.Workbook()
    # 应收明细表
    ws = wb.active
    ws.title = "应收明细表"
    ws.append(["财务日期", "结算对象", "是否应收", "工作号", "费用名称", "ETD", "币种", "应收金额", "应收(折合RMB)", "金蝶编码"])
    ws.append(["2026-11-20", "客户甲", "是", "J001", "海运费", "2026-11-25", "CNY", 11300.00, 11300.00, "C001"])
    ws.append(["2026-11-21", "客户乙", "是", "J002", "空运费", "2026-11-26", "USD", 1000.00, 7200.00, "C002"])
    # 应付明细表
    ws2 = wb.create_sheet("应付明细表")
    ws2.append(["财务日期", "结算对象", "是否应付", "工作号", "费用名称", "ETD", "币种", "应付金额", "应付(折合RMB)", "金蝶编码"])
    ws2.append(["2026-11-20", "供应商甲", "是", "J001", "海运成本", "2026-11-25", "CNY", 8000.00, 8000.00, "S001"])
    # 开票收入（表头取模板 25 列）
    ws3 = wb.create_sheet("开票收入")
    ws3.append(["序号", "发票代码", "发票号码", "数电发票号码", "销方识别号", "销方名称", "购方识别号", "购买方名称",
                "开票日期", "金额", "税额", "价税合计", "发票来源", "发票票种", "发票状态", "是否正数发票",
                "发票风险等级", "开票人", "备注", "结算对象", "币种", "汇率", "原币", "折合合计(CNY)", "金蝶编码"])
    ws3.append([1, "", "", "", "", "", "", "", "2026-11-28", 5300.00, 0, 5300.00, "", "", "", "", "", "", "",
                "客户甲", "CNY", 1, 5300.00, 5300.00, "C001"])
    # 开票成本（多级表头：第1行标题、第3行分组表头、第4行原币/本位币、第5行扩展表头）
    ws4 = wb.create_sheet("开票成本")
    ws4["A1"] = "明细账"
    ws4.append([])
    ws4.append(["科目", "日期", "凭证字号", "摘要", "币别", "借方金额", None, "贷方金额", None, "余额"])
    ws4.append([None, None, None, None, None, "原币", "本位币", "原币", "本位币", "方向", "本位币"])
    hdr = [None] * 17
    hdr[3], hdr[4] = "摘要", "币别"
    hdr[5], hdr[6] = "原币", "本位币"
    hdr[11], hdr[12], hdr[13], hdr[14], hdr[15], hdr[16] = "结算对象", "币种", "汇率", "原币", "折合合计(CNY)", "金蝶编码"
    ws4.append(hdr)
    row = [None] * 17
    row[3], row[4], row[5], row[6] = "期初余额", "CNY", 0, 0
    ws4.append(row)
    row = [None] * 17
    row[3], row[4], row[5], row[6] = "采购成本", "CNY", 3000.00, 3000.00
    row[11], row[12], row[13], row[14], row[15], row[16] = "供应商甲", "CNY", 1, 3000.00, 3000.00, "S001"
    ws4.append(row)
    p = OUT / "计提四表样例.xlsx"
    wb.save(p)
    return p


def make_bad_xlsx():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["乱七八糟列A", "乱七八糟列B"])
    ws.append(["x", "y"])
    p = OUT / "坏样例_缺列.xlsx"
    wb.save(p)
    return p


if __name__ == "__main__":
    for fn in (make_bank_xlsx, make_bank_csv, make_accrual_xlsx, make_bad_xlsx):
        print(fn())
