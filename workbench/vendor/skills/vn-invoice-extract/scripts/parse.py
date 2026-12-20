#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从提取文本中识别越南正式增值税发票并抓取 10 个字段。

用法:
    python3 parse.py <工作目录> [--manual manual.json] [--out invoices.json]

输入（工作目录，由 extract_text.py 生成）:
    txt/<序号>.txt、txt/index.tsv、meta.json、pending_manual.json

输出:
    invoices.json      {records, errors, paymentFolders, summary}
    pending_manual.json 中已由 manual.json 覆盖的条目标记为 resolved

规则要点:
    - 只把正文含「GIÁ TRỊ GIA TĂNG」的 PDF 当作正式增值税发票；
      付款申请单 / PROFORMA / 账单副本 / 提单等不计入。
    - 提取失败的 PDF（如引擎崩溃）不当作无发票，需用 manual.json 补录
      （字段格式见 references/manual_example.json）。
    - 发票号 = 序列号后 6 位 + "-" + 发票号（去前导 0 后左补 0 至 8 位）。
    - 同一付款文件夹下所有正式发票含税金额合计 ≠ 文件夹名「支付VND」金额
      → 该文件夹全部记录标记 mismatch。
"""
import json
import os
import re
import sys
import unicodedata
from collections import defaultdict

DEFAULT_BUYER = "CÔNG TY TNHH BEST PARTNER INTERNATIONAL FREIGHT FORWARDERS VIỆT NAM"
DEFAULT_BUYER_TAX = "0317915454"
PAY_RE = re.compile(r"支付VND(\d+)-")


def norm(t):
    return unicodedata.normalize("NFC", t or "")


def digits(s):
    return re.sub(r"\D", "", s or "")


def num(s):
    # 金额可能用 "." 或 "," 作千分位（部分开票软件导出为 11,350,000）
    s = re.sub(r"[.,\s]", "", s or "")
    try:
        return int(s)
    except ValueError:
        return None


AMOUNT_PAT = r"\d{1,3}(?:[.,]\d{3})+|\d{4,}"


def find_amount(patterns, txt):
    """逐行匹配，返回第一个带数字值的分组（int）。"""
    for line in txt.split("\n"):
        for pat in patterns:
            m = re.search(pat, line)
            if m:
                v = num(m.group(1))
                if v is not None:
                    return v
    return None


def amounts_in(segment):
    """提取片段里的金额（排除百分数，如 8%、5% 里的数字）。"""
    out = []
    for m in re.finditer(AMOUNT_PAT, segment or ""):
        rest = segment[m.end():m.end() + 3].lstrip()
        if rest.startswith("%") or rest.startswith("％"):
            continue
        v = num(m.group(0))
        if v is not None:
            out.append(v)
    return out


def is_formal_text(txt):
    return ("GIÁ TRỊ GIA TĂNG" in txt) or ("GIA TRỊ GIA TĂNG" in txt)


def parse_invoice_text(i, rel, txt_dir):
    """从单份正式发票文本提取字段；返回 dict 或 None（金额解析失败返回 error dict）。"""
    p = os.path.join(txt_dir, f"{i}.txt")
    if not os.path.exists(p):
        return None
    txt = norm(open(p, encoding="utf-8", errors="replace").read())
    if not is_formal_text(txt):
        return None
    lines = [l.strip() for l in txt.split("\n") if l.strip()]
    if not lines:
        return None

    # 开票方：优先「Đơn vị bán (Seller):」同行公司名 → 抬头区首个公司名行（跳过购买方/税号/地址等行）→ 文本首行
    seller = ""
    for pat in (r"(?:Đơn vị bán(?: hàng)?|Tên đơn vị)\s*\(Seller\)[ \t]*:[ \t]*([^\n]+)",
                r"Đơn vị bán(?: hàng)?[ \t]*:[ \t]*([^\n]+)"):
        m = re.search(pat, txt)
        if m and m.group(1).strip():
            seller = m.group(1).strip()
            break
    if not seller:
        skip_re = re.compile(r"khách hàng|Customer|Company name|Company's name|Co\.name|Người mua|"
                             r"Mã số thuế|Mã\s*số\s*thuế|Tax code|Địa chỉ|Điện thoại|Tel\b|Fax|"
                             r"Ngân hàng|Hotline|Đơn vị bán|Đơn vị \(|Tên đơn vị", re.I)
        comp_re = re.compile(r"(CÔNG\s*TY|CHI\s*NHÁNH|CTY|CỬA\s*HÀNG|HỘ\s*KINH\s*DOANH|"
                             r"DOANH\s*NGHIỆP|TỔNG\s*CÔNG\s*TY)")
        for ln in lines[:16]:
            if len(ln) > 140 or skip_re.search(ln):
                continue
            if comp_re.search(ln):
                seller = ln
                break
    if not seller:
        for ln in lines[:8]:
            if len(re.findall(r"[A-Za-zÀ-ỹ]", ln)) >= 3:
                seller = ln
                break
    if not seller:
        seller = lines[0]

    # 开票方名称末尾误并入版式标题（如 "… HẢI PHÒNG HÓA ĐƠN"）时剥掉
    seller = re.sub(r"\s+(?:HÓA ĐƠN(?:\s+GTGT)?|HOÁ ĐƠN(?:\s+GTGT)?|GIÁ TRỊ GIA TĂNG|VAT\s*INVOICE)\s*$",
                    "", seller or "", flags=re.I).strip() or seller
    # 版式双栏被重组到同一行时，开票方后面会跟着右栏标签（Ký hiệu / Mẫu số / Số (Invoice No.) 等），截断
    seller = re.split(r"\s+(?:K[ýí] hiệu|Mẫu số|Serial\s*(?:No|number|No\.)|Số\s*\(|Ngày\s*\(|Ngày hóa đơn"
                      r"|Hình thức thanh toán|Mã số thuế|MST\b|Tax code|Điện thoại|Tel\s*[:.]|Fax\s*[:.])",
                      seller, maxsplit=1, flags=re.I)[0].strip() or seller

    # 序列号：Mẫu số / Ký hiệu 后内容；若为纯数字（表单号），改从文件名前缀取序列号
    serial = ""
    for pat in (r"Mẫu số[^\n]*?:\s*([A-Za-z0-9]+)",
                r"K[ýí] hiệu[^\n]*?:\s*([A-Za-z0-9]+)",
                r"Serial\s*No\.?[^\n]*?:\s*([A-Za-z0-9]+)"):
        m = re.search(pat, txt)
        if m and not m.group(1).isdigit():
            serial = m.group(1)
            break
    if not serial:
        m2 = re.match(r"([A-Za-z0-9]+)-(\d+)", os.path.basename(rel))
        if m2:
            serial = m2.group(1)

    # 发票号：Số (Invoice No.): 数字；失败则从文件名取
    invoice_no = ""
    for pat in (r"Số \(Invoice No\.\)\s*:\s*(\d+)",
                r"Số\s*\([^)]*\)\s*:\s*(\d+)",
                r"Số\s*:\s*(\d+)"):
        m = re.search(pat, txt)
        if m:
            invoice_no = m.group(1)
            break
    if not invoice_no:
        bn = os.path.basename(rel)
        m2 = re.match(r"[A-Za-z0-9]+-(\d+)", bn) or re.match(r"[A-Za-z0-9]+_(\d{4,})", bn)
        invoice_no = m2.group(1) if m2 else ""
    # 注：原文「Số (No.): <Chưa cấp số>」等未赋号情形，invoiceNo 留空，展示为 序列号-00000000

    # 日期：dd/mm/yyyy 或 "Ngày ... D tháng M năm Y"
    date = ""
    m = re.search(r"Ngày[^\n]*?(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})", txt)
    if m:
        date = f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    else:
        m = re.search(r"Ngày[^\n]*?(\d{1,2})\s*tháng[^\n]*?(\d{1,2})\s*năm[^\n]*?(\d{4})", txt)
        if m:
            date = f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"

    # 税号：取 Mã số thuế 后的数字；分行税号带 -002 后缀取前 10 位主码
    taxes = [digits(x) for x in re.findall(r"Mã\s*số\s*thuế[^\n]*?:[ \t]*([0-9][0-9 \t\-]*)", txt)]
    taxes = [x[:10] if len(x) > 10 else x for x in taxes if len(x) >= 9]
    buyer_tax = next((t for t in taxes if t.startswith(DEFAULT_BUYER_TAX)), DEFAULT_BUYER_TAX)
    seller_tax = next((t for t in taxes if not t.startswith(DEFAULT_BUYER_TAX)), "")
    if not seller_tax:
        # 部分版式税号单独成行（无标签或数字间带空格），在抬头前几行找 10 位数字
        for ln in lines[:12]:
            s = ln.strip()
            if re.fullmatch(r"[\d\s]{10,24}", s):
                d = digits(s)
                if len(d) == 10 and not d.startswith(DEFAULT_BUYER_TAX):
                    seller_tax = d
                    break
    if seller_tax and not any(k in seller for k in ("CÔNG TY", "CHI NHÁNH", "CTY")):
        # 抬头未出现公司名（如先列明细的版式）：用「公司名, MST <开票方税号>」定位开票方
        m = re.search(r"((?:CÔNG TY|CHI NHÁNH|CTY)[^\n,]*?)[,\s]+(?:[-–]\s*)?(?:MST|Mã\s*số\s*thuế)[:\s]*"
                      + re.escape(seller_tax), txt, re.I)
        if m and len(m.group(1).strip()) >= 6:
            seller = m.group(1).strip()

    # 购买方名称（长公司名可能折行：下一行不是「标签:」形式则拼回）
    buyer = ""
    buyer_pats = [r"Tên khách hàng[^\n]*?:\s*([^\n]+)",
                  r"(?:Tên )?[Đđ]ơn vị\s*\((?:Company(?:'s)?\s*name|Co\.name)\)\s*:\s*([^\n]+)",
                  r"Customer name[^\n]*?:\s*([^\n]+)"]
    for pat in buyer_pats:
        rx = re.compile(pat)
        for idx, ln in enumerate(lines):
            m = rx.search(ln)
            if not (m and m.group(1).strip()):
                continue
            val = m.group(1).strip()
            if idx + 1 < len(lines):
                nxt = lines[idx + 1].strip()
                if nxt and ":" not in nxt and len(nxt) <= 60 \
                        and re.fullmatch(r"[A-ZÀ-Ỹ0-9 .,&'\-]+", nxt):
                    val = (val + " " + nxt).strip()
            buyer = val
            break
        if buyer:
            break
    if not buyer:
        buyer = DEFAULT_BUYER

    # 金额：优先含 Tổng 的合计行，取该行最后 3 个金额（未税 / 税额 / 含税）
    def last3(line):
        vals = []
        for x in re.findall(AMOUNT_PAT, line):
            v = num(x)
            if v is not None and v >= 100:
                vals.append(v)
        return vals[-3:] if len(vals) >= 3 else None

    amounts = None
    total_re = re.compile(r"Tổng cộng tiền thanh toán|Tổng tiền thanh toán|Tổng cộng \(Total"
                          r"|Tổng cộng\s*:|Tổng cộng \(")
    for line in lines:
        if total_re.search(line) and "viết bằng chữ" not in line:
            amounts = last3(line)
            if amounts:
                break
    # 兜底 1a：Cộng tiền hàng 标签行自带 3 个金额（未税 / 税额 / 含税）且相加成立
    if not amounts:
        for ln in lines:
            if re.search(r"Cộng tiền hàng|Tổng tiền hàng|Cộng tiền dịch vụ|Sub[- ]?total", ln, re.I):
                vals = amounts_in(ln)
                if len(vals) >= 3 and vals[-3] >= 100 and vals[-3] + vals[-2] == vals[-1]:
                    amounts = vals[-3:]
                    break
    # 兜底 1b：分列标签（Cộng tiền hàng / Tiền thuế GTGT / Tổng cộng tiền thanh toán）各自取值；
    #          支持「标签后同行取值」与「标签与金额分行（下一行金额带 VNĐ/USD 前缀）」两种版式
    if not amounts:
        def is_amount_line(st):
            """下一行是否为纯金额行（只允许币种符号/括号/冒号与一个金额，排除含 % 或其它文字的行）。"""
            if not st or "%" in st or "％" in st:
                return False
            t = re.sub(r"(?i)\b(?:VND|VNĐ|USD)\b", " ", st)
            t = re.sub(r"[đ$\s:：()\-]", " ", t)
            return bool(re.fullmatch(r"\s*[\d.,]+\s*", t)) and bool(re.search(r"\d", t))

        def find_label_amount(patterns, text, lookahead=2):
            ls = text.split("\n")
            for i, ln in enumerate(ls):
                for pat in patterns:
                    m = re.search(pat, ln, re.I)
                    if not m:
                        continue
                    vals = amounts_in(ln[m.end():])
                    if vals:
                        return vals[0]
                    for nxt in ls[i + 1:i + 1 + lookahead]:
                        st = nxt.strip()
                        if is_amount_line(st):
                            nv = amounts_in(st)
                            if len(nv) == 1:
                                return nv[0]
            return None

        net = find_label_amount([
            r"(?:Cộng tiền hàng|Tổng tiền hàng|Cộng tiền dịch vụ|Sub[- ]?total|Total amount)[^\n]*?(?::|：)"], txt)
        vat = find_label_amount([r"Tiền thuế GTGT|VAT amount"], txt)
        gross = find_label_amount([
            r"Tổng cộng tiền thanh toán|Tổng tiền thanh toán|Tổng cộng \(Total[^)]*\)|Cộng tiền thanh toán|Grand total"], txt)
        if net is not None and gross is not None:
            if vat is None and gross >= net:
                vat = gross - net  # 0% / 免税发票：VAT 栏为空，税额 = 含税 - 未税
            if vat is not None and net + vat == gross:
                amounts = [net, vat, gross]
    # 兜底：版式错位时（标签与金额分离），找连续的 3 个独立金额行，且 未税+税额=含税
    if not amounts:
        run = []
        for ln in lines:
            s = ln.strip()
            if re.fullmatch(r"[\d.,]+", s):
                v = num(s)
                if v is not None:
                    run.append(v)
                if len(run) >= 3:
                    a, b, c = run[-3], run[-2], run[-1]
                    if a >= 100 and c >= 1000 and a + b == c:
                        amounts = [a, b, c]
                        break
            else:
                run = []
    # 再兜底：找只含 3 个金额且 未税+税额=含税 的单行
    if not amounts:
        for ln in lines:
            if re.search(r"[A-Za-zÀ-ỹ]{2,}", ln):
                continue
            vals = [num(x) for x in re.findall(AMOUNT_PAT, ln)]
            if len(vals) == 3 and all(v is not None for v in vals) \
                    and vals[0] >= 100 and vals[0] + vals[1] == vals[2]:
                amounts = vals
                break
    if not amounts or any(a is None for a in amounts):
        return {"error": "no amounts", "srcFile": rel, "lines_tail": lines[-8:]}
    net, vat, gross = amounts

    return {
        "serialRaw": serial, "invoiceNo": invoice_no, "date": date,
        "seller": seller, "sellerTax": seller_tax,
        "buyer": buyer, "buyerTax": buyer_tax,
        "net": net, "vat": vat, "gross": gross, "srcFile": rel,
    }


def load_manual(path):
    """manual.json -> {rel_or_key: fields}；支持 list 或 dict 两种写法。"""
    data = json.load(open(path, encoding="utf-8"))
    out = {}
    if isinstance(data, dict) and "records" in data:
        data = data["records"]
    if isinstance(data, list):
        for item in data:
            key = item.get("rel") or item.get("srcFile") or item.get("file") or item.get("name")
            if not key:
                raise SystemExit(f"manual 条目缺少 rel/srcFile: {item}")
            out[key] = item
    elif isinstance(data, dict):
        for k, v in data.items():
            if not isinstance(v, dict):
                continue
            v = dict(v)
            v.setdefault("rel", k)
            out[k] = v
    else:
        raise SystemExit("manual.json 必须是对象数组或 {路径: 字段} 对象")
    return out


def find_manual_entry(key, manual, rels):
    """按完整相对路径 / 后缀 / 文件名匹配 manual 条目。"""
    if key in manual:
        return manual[key]
    for k, v in manual.items():
        if key.endswith(k) or k.endswith(key) or os.path.basename(k) == os.path.basename(key):
            return v
    return None


def to_record(src, rel, i):
    d = {k: src[k] for k in ("serialRaw", "invoiceNo", "date", "seller", "sellerTax",
                             "buyer", "buyerTax", "net", "vat", "gross")}
    d["srcFile"] = rel
    d["id"] = i
    d["folder"] = rel.split("/")[0] if "/" in rel else ""
    return d


def main():
    args = [a for a in sys.argv[1:]]
    manual_path = None
    out_path = None
    if "--manual" in args:
        k = args.index("--manual")
        manual_path = args[k + 1]
        del args[k:k + 2]
    if "--out" in args:
        k = args.index("--out")
        out_path = args[k + 1]
        del args[k:k + 2]
    if not args:
        sys.exit("用法: python3 parse.py <工作目录> [--manual manual.json] [--out invoices.json]")
    work = os.path.abspath(args[0])
    txt_dir = os.path.join(work, "txt")
    meta = json.load(open(os.path.join(work, "meta.json"), encoding="utf-8"))
    base = meta["base"]
    out_path = os.path.abspath(out_path or os.path.join(work, "invoices.json"))

    # 索引
    idx = {}
    for line in open(os.path.join(txt_dir, "index.tsv"), encoding="utf-8"):
        if not line.strip():
            continue
        i, rel = line.rstrip("\n").split("\t", 1)
        idx[int(i)] = rel
    rel_to_id = {rel: i for i, rel in idx.items()}

    manual = load_manual(manual_path) if manual_path else {}
    if manual_path:
        # 同步到工作目录，方便 run.py 后续复用
        dst = os.path.join(work, "manual.json")
        if os.path.abspath(manual_path) != os.path.abspath(dst):
            json.dump(json.load(open(manual_path, encoding="utf-8")),
                      open(dst, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    records = []
    errors = []
    used_manual = set()

    # 1) 文本识别出的正式发票
    for i in sorted(idx):
        rel = idx[i]
        p = os.path.join(txt_dir, f"{i}.txt")
        if not os.path.exists(p):
            continue
        txt = norm(open(p, encoding="utf-8", errors="replace").read())
        if not is_formal_text(txt) or not txt.strip():
            continue
        # manual 里对该文件有显式覆盖时，以 manual 为准
        m = find_manual_entry(rel, manual, idx)
        if m:
            records.append(to_record(m, rel, i))
            used_manual.add(id(m))
            continue
        d = parse_invoice_text(i, rel, txt_dir)
        if not d:
            continue
        if "error" in d:
            errors.append({"id": i, "rel": rel, "error": d.get("error"), "lines_tail": d.get("lines_tail")})
            continue
        records.append(to_record(d, rel, i))

    # 2) 文本提取失败、由 manual 补录的正式发票
    pending_path = os.path.join(work, "pending_manual.json")
    pending = json.load(open(pending_path, encoding="utf-8")) if os.path.exists(pending_path) else []
    unresolved = []
    for p in pending:
        rel = p["rel"]
        m = find_manual_entry(rel, manual, idx)
        if not m:
            unresolved.append(p)
            continue
        if id(m) in used_manual:
            continue
        i = rel_to_id.get(rel)
        if i is None:
            i = (max(idx) + 1) if idx else 1
            rel_to_id[rel] = i
            idx[i] = rel
        # manual 中显式标记为非正式发票（formal: false）时跳过
        if m.get("formal") is False:
            continue
        records.append(to_record(m, rel, i))
        used_manual.add(id(m))

    # 不在 index 中的 manual 条目（单独给定的发票）
    for k, m in manual.items():
        if id(m) in used_manual or m.get("formal") is False:
            continue
        rel = m.get("srcFile") or m.get("rel") or k
        if any(r["srcFile"] == rel for r in records):
            continue
        i = rel_to_id.get(rel, (max(idx) + 1) if idx else 1)
        idx.setdefault(i, rel)
        rel_to_id[rel] = i
        records.append(to_record(m, rel, i))

    records.sort(key=lambda r: (r["id"], r["srcFile"]))

    # 发票号字段：序列号后 6 位 + "-" + 发票号（去前导 0 后补足 8 位）
    for r in records:
        s = r["serialRaw"] or ""
        tail = s[-6:] if len(s) > 6 else s
        inv = r["invoiceNo"].lstrip("0").zfill(8)
        r["invoiceField"] = f"{tail}-{inv}"
        if r["net"] + r["vat"] != r["gross"]:
            r["amount_check"] = False

    # 付款文件夹与支付金额
    payment_folders = []
    folder_amt = {}
    for f in sorted(os.listdir(base)):
        if not os.path.isdir(os.path.join(base, f)):
            continue
        m = PAY_RE.search(f)
        if m:
            folder_amt[f] = int(m.group(1))
            payment_folders.append(f)

    # 按付款文件夹分组对比：发票含税合计 vs 支付金额
    groups = defaultdict(list)
    for r in records:
        groups[r["folder"]].append(r)
    for folder in payment_folders:
        recs = groups.get(folder, [])
        total = sum(r["gross"] for r in recs)
        paid = folder_amt.get(folder)
        mismatch = (paid is None) or (total != paid)
        for r in recs:
            r["folderTotal"] = total
            r["paid"] = paid
            r["mismatch"] = mismatch

    # 未识别出的手动失败文件
    out = {
        "records": records,
        "errors": errors,
        "paymentFolders": [{"name": f, "paid": folder_amt[f]} for f in payment_folders],
        "unresolvedPending": unresolved,
        "summary": {
            "formalInvoices": len(records),
            "paymentFolders": len(payment_folders),
            "foldersWithInvoices": len(groups),
            "foldersWithNoInvoice": [f for f in payment_folders if not groups.get(f)],
            "mismatchFolders": [f for f in payment_folders
                                if groups.get(f) and any(r["mismatch"] for r in groups[f])],
            "multiFolders": [(f, len(groups[f])) for f in payment_folders if len(groups.get(f, [])) > 1],
        },
    }
    json.dump(out, open(out_path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    s = out["summary"]
    print(f"正式发票: {s['formalInvoices']} 张  付款文件夹: {s['paymentFolders']} 个  "
          f"解析错误: {len(errors)}  待人工补录: {len(unresolved)}")
    if errors:
        print("=== 解析错误 ===")
        for e in errors:
            print(f"  #{e['id']} {e['rel']} -> {e['error']}")
    if unresolved:
        print("=== 待人工补录（提取失败且 manual 中无记录）===")
        for p in unresolved:
            print(f"  #{p['id']} {p['rel']}")
        print("  请视觉读取后写入 manual.json 再重跑（格式见 references/manual_example.json）")
    print(f"金额不一致文件夹({len(s['mismatchFolders'])}): {s['mismatchFolders']}")
    print(f"无正式发票文件夹({len(s['foldersWithNoInvoice'])}): {s['foldersWithNoInvoice']}")
    print(f"多张正式发票文件夹({len(s['multiFolders'])}): {s['multiFolders']}")
    print(f"已写出: {out_path}")


if __name__ == "__main__":
    main()
