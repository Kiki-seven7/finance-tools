#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量提取付款文件夹下所有 PDF 的纯文本。

用法:
    python3 extract_text.py <付款根目录> <工作目录> [--force]

产物（均在工作目录下）:
    txt/<序号>.txt   每份 PDF 的提取文本
    txt/<序号>.err   提取失败时的 stderr
    txt/index.tsv    序号 -> 相对路径（相对付款根目录，POSIX 分隔）
    pending_manual.json  提取失败、需要人工视觉读取的 PDF 列表
    meta.json        记录付款根目录绝对路径

提取后端（按顺序，前一个失败/为空才尝试下一个）:
    1. WorkBuddy 自带 workbuddy-pdf CLI（仅桌面端存在时；环境变量 VN_SKIP_PDF_ENGINE=1 可跳过）
    2. PyMuPDF（pymupdf / fitz）文本层提取 —— Linux / Docker / NAS 默认路径
    3. Tesseract OCR（PyMuPDF 渲染页面为 PNG → `tesseract -l vie+eng ... tsv` 按行重组）扫描件
    4. macOS 原生回退（PDFKit 文本 → Vision OCR，仅 darwin 且装有 osascript 时）
    全部失败才记录到 pending_manual.json，交由人工补录 manual.json。
    默认复用已存在的非空 txt（--force 可强制重提）。

依赖:
    pip install pymupdf          （必需，文本提取 + OCR 页面渲染）
    tesseract + tesseract-ocr-vie（扫描件 OCR 可选；Docker 镜像已装）
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
MACOS_HELPER = os.path.join(HERE, "macos_pdf_text.js")

PDF_RUN_CANDIDATES = [
    os.environ.get("WORKBUDDY_PDF_RUN", ""),
    "/Applications/WorkBuddy.app/Contents/Resources/app.asar.unpacked/resources/plugins/workbuddy-builtin/skills/workbuddy-pdf/scripts/run.sh",
]

_TESS_LANGS_CACHE = None


def find_pdf_run():
    if os.environ.get("VN_SKIP_PDF_ENGINE") == "1":
        return None
    for p in PDF_RUN_CANDIDATES:
        if p and os.path.exists(p):
            return p
    return None


def import_fitz():
    """兼容 pymupdf 新包名与旧 fitz 包名；未安装返回 None。"""
    try:
        import pymupdf as fitz  # type: ignore
        return fitz
    except Exception:
        pass
    try:
        import fitz  # type: ignore
        return fitz
    except Exception:
        return None


def ocr_pages_to_text(pages):
    """把 Vision OCR 的带坐标文本块按视觉行重组（同一行从左到右拼接）。"""
    out = []
    for pg in pages or []:
        items = [o for o in (pg.get("items") or []) if str(o.get("t") or "").strip()]
        items.sort(key=lambda o: -(o["y"] + o["h"] / 2.0))
        rows = []
        for o in items:
            cy = o["y"] + o["h"] / 2.0
            for row in rows:
                if abs(row["cy"] - cy) <= 0.5 * min(row["h"], o["h"]):
                    row["items"].append(o)
                    row["cy"] = sum(i["y"] + i["h"] / 2.0 for i in row["items"]) / len(row["items"])
                    break
            else:
                rows.append({"cy": cy, "h": o["h"], "items": [o]})
        rows.sort(key=lambda r: -r["cy"])
        for row in rows:
            row["items"].sort(key=lambda o: o["x"])
            out.append("  ".join(str(i["t"]).strip() for i in row["items"]))
        out.append("")
    return "\n".join(out).strip()


def words_to_lines(words, y_tol=0.75):
    """把 PyMuPDF words（x0,y0,x1,y1,word...）按视觉行重组：同一行按 x 从左到右拼接。

    发票表格的「项目 / 金额 / 税额 / 合计」常由多个独立文本块组成，PyMuPDF 默认
    get_text("text") 会把它们拆成多行；按坐标重组后与桌面引擎/PDFKit 的逐行文本一致，
    下游 parse.py 才能按行识别金额。
    """
    items = []
    for w in words:
        try:
            x0, y0, x1, y1, txt = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4] or "")
        except (IndexError, ValueError, TypeError):
            continue
        t = txt.strip()
        if not t:
            continue
        items.append({"x": x0, "y": (y0 + y1) / 2.0, "h": max(1.0, y1 - y0), "t": t})
    items.sort(key=lambda o: (o["y"], o["x"]))
    rows = []
    for o in items:
        for row in rows:
            if abs(row["cy"] - o["y"]) <= y_tol * min(row["h"], o["h"]):
                row["items"].append(o)
                row["cy"] = sum(i["y"] for i in row["items"]) / len(row["items"])
                break
        else:
            rows.append({"cy": o["y"], "h": o["h"], "items": [o]})
    rows.sort(key=lambda r: r["cy"])
    out = []
    for row in rows:
        row["items"].sort(key=lambda o: o["x"])
        out.append(" ".join(i["t"] for i in row["items"]))
    return out


def pymupdf_extract(src):
    """用 PyMuPDF 提取文本层（words 按坐标重组成视觉行）。文本层为空或乱码过多时返回空串，交给 OCR。"""
    fitz = import_fitz()
    if fitz is None:
        return "", "pymupdf not installed"
    try:
        doc = fitz.open(src)
    except Exception as exc:
        return "", f"pymupdf open failed: {exc}"[:160]
    try:
        chunks = []
        for page in doc:
            try:
                lines = words_to_lines(page.get_text("words") or [])
            except Exception:
                try:
                    lines = (page.get_text("text") or "").splitlines()
                except Exception:
                    lines = []
            chunks.append("\n".join(lines))
        text = "\n\n".join(c.strip("\n") for c in chunks).strip()
    except Exception as exc:
        return "", f"pymupdf extract failed: {exc}"[:160]
    finally:
        try:
            doc.close()
        except Exception:
            pass
    if not text:
        return "", "pymupdf empty"
    bad = text.count("\ufffd")
    if bad > 3 and bad > len(text) * 0.05:
        return "", "pymupdf garbled (too many replacement chars)"
    return text, ""


def tesseract_langs():
    global _TESS_LANGS_CACHE
    if _TESS_LANGS_CACHE is not None:
        return _TESS_LANGS_CACHE
    tess = os.environ.get("KIKI_TESSERACT") or shutil.which("tesseract")
    if not tess:
        _TESS_LANGS_CACHE = ""
        return ""
    try:
        out = subprocess.run([tess, "--list-langs"], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                             timeout=15).stdout.decode("utf-8", errors="replace")
    except Exception:
        out = ""
    langs = [ln.strip() for ln in out.splitlines()[1:] if ln.strip() and " " not in ln.strip()]
    prefer = [l for l in ("vie", "eng") if l in langs]
    _TESS_LANGS_CACHE = "+".join(prefer) if prefer else (langs[0] if langs else "")
    return _TESS_LANGS_CACHE


def tsv_to_text(tsv):
    """把 tesseract TSV 输出按视觉行重组为文本（同一行从左到右，行自上而下）。"""
    lines = {}
    for ln in tsv.splitlines()[1:]:
        parts = ln.split("\t")
        if len(parts) < 12 or parts[0] != "5":
            continue
        word = parts[11].strip()
        if not word:
            continue
        try:
            conf = float(parts[10])
            left, top = int(parts[6]), int(parts[7])
        except ValueError:
            continue
        if conf < 0:
            continue
        key = (int(parts[1]), int(parts[2]), int(parts[3]), int(parts[4]))
        item = lines.setdefault(key, {"top": top, "left": left, "words": []})
        item["top"] = min(item["top"], top)
        item["left"] = min(item["left"], left)
        item["words"].append((left, word))
    ordered = sorted(lines.values(), key=lambda it: (it["top"], it["left"]))
    out = []
    for it in ordered:
        it["words"].sort(key=lambda w: w[0])
        out.append(" ".join(w for _, w in it["words"]))
    return "\n".join(out).strip()


def tesseract_extract(src, tmp_base):
    """扫描件回退：PyMuPDF 渲染每页 PNG（300dpi）→ tesseract TSV → 按行重组。"""
    fitz = import_fitz()
    if fitz is None:
        return "", "pymupdf not installed (needed to render pages for OCR)"
    tess = os.environ.get("KIKI_TESSERACT") or shutil.which("tesseract")
    if not tess:
        return "", "tesseract not installed"
    lang = tesseract_langs() or "eng"
    try:
        doc = fitz.open(src)
    except Exception as exc:
        return "", f"pymupdf open failed: {exc}"[:160]
    pages_text = []
    try:
        for idx, page in enumerate(doc, 1):
            img = f"{tmp_base}_ocr_p{idx}.png"
            try:
                pix = page.get_pixmap(dpi=300)
                pix.save(img)
                proc = subprocess.run([tess, img, "stdout", "-l", lang, "--psm", "3", "tsv"],
                                      stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=240)
            except subprocess.TimeoutExpired:
                return "", f"tesseract timeout(240s) on page {idx}"
            except Exception as exc:
                return "", f"tesseract render failed: {exc}"[:160]
            finally:
                if os.path.exists(img):
                    try:
                        os.remove(img)
                    except OSError:
                        pass
            if proc.returncode != 0:
                err = proc.stderr.decode("utf-8", errors="replace").strip()
                return "", f"tesseract exit={proc.returncode} {err[:120]}".strip()
            txt = tsv_to_text(proc.stdout.decode("utf-8", errors="replace"))
            if txt:
                pages_text.append(txt)
    finally:
        try:
            doc.close()
        except Exception:
            pass
    text = "\n\n".join(pages_text).strip()
    return (text, "") if text else ("", "ocr empty (no text recognized)")


def macos_extract(src, tmp_base):
    """macOS 原生回退：PDFKit 文本 → Vision OCR 扫描件（仅 darwin）。"""
    if sys.platform != "darwin" or not os.path.exists(MACOS_HELPER):
        return "", "", "no macOS fallback on this platform"
    osascript = shutil.which("osascript")
    if not osascript:
        return "", "", "osascript not found"
    try:
        proc = subprocess.run(
            [osascript, "-l", "JavaScript", MACOS_HELPER, src, tmp_base],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=180)
    except subprocess.TimeoutExpired:
        return "", "", "pdfkit/ocr timeout(180s)"
    out = proc.stdout.decode("utf-8", errors="replace").strip()
    err = proc.stderr.decode("utf-8", errors="replace").strip()
    if proc.returncode != 0 or not out:
        return "", "", f"osascript exit={proc.returncode} {err[:120]}".strip()
    try:
        data = json.loads(out)
    except ValueError:
        return "", "", "fallback output not JSON"
    if not data.get("ok"):
        return "", "", str(data.get("error") or "fallback failed")
    method = data.get("method") or ""
    if method == "pdfkit":
        text = (data.get("text") or "").strip()
        return (text, "pdfkit", "") if text else ("", "", "pdfkit empty")
    if method == "ocr":
        text = ocr_pages_to_text(data.get("pages"))
        return (text, "ocr", "") if text else ("", "", "ocr empty (no text recognized)")
    return "", "", "unknown fallback method"


def fallback_extract(src, tmp_base):
    """无桌面引擎时的跨平台回退链：PyMuPDF 文本 → Tesseract OCR → macOS 原生。"""
    notes = []
    text, why = pymupdf_extract(src)
    if text:
        return text, "pymupdf", ""
    notes.append(f"pymupdf: {why}")
    text, why = tesseract_extract(src, tmp_base)
    if text:
        return text, "tesseract", ""
    notes.append(f"tesseract: {why}")
    text, method, why2 = macos_extract(src, tmp_base)
    if text:
        return text, method, ""
    if why2 and why2 != "no macOS fallback on this platform":
        notes.append(f"macos: {why2}")
    return "", "", "; ".join(notes)


def list_pdfs(base):
    """返回按相对路径排序的所有 PDF（相对路径使用 / 分隔）。"""
    rels = []
    for root, dirs, files in os.walk(base):
        dirs.sort()
        for f in files:
            if f.lower().endswith(".pdf"):
                full = os.path.join(root, f)
                rels.append(os.path.relpath(full, base).replace(os.sep, "/"))
    rels.sort()
    return rels


def main():
    args = [a for a in sys.argv[1:]]
    force = "--force" in args
    args = [a for a in args if not a.startswith("--")]
    if len(args) < 2:
        sys.exit("用法: python3 extract_text.py <付款根目录> <工作目录> [--force]")
    base, work = os.path.abspath(args[0]), os.path.abspath(args[1])
    if not os.path.isdir(base):
        sys.exit(f"付款根目录不存在: {base}")

    pdf_run = find_pdf_run()
    has_fallback = import_fitz() is not None or sys.platform == "darwin"
    if not pdf_run and not has_fallback:
        sys.exit("未找到 PDF 提取后端：请安装 PyMuPDF（pip install pymupdf），"
                 "或设置 WORKBUDDY_PDF_RUN 指向 workbuddy-pdf 引擎。")

    txt_dir = os.path.join(work, "txt")
    os.makedirs(txt_dir, exist_ok=True)
    if force:
        shutil.rmtree(txt_dir, ignore_errors=True)
        os.makedirs(txt_dir, exist_ok=True)

    rels = list_pdfs(base)
    if not rels:
        sys.exit(f"该目录下没有 PDF: {base}")

    index_rows = []
    pending = []
    counts = {"engine": 0, "pymupdf": 0, "tesseract": 0, "pdfkit": 0, "vision": 0}
    cached = 0
    tmpdir = tempfile.mkdtemp(prefix="vn_pdf_")
    try:
        for i, rel in enumerate(rels, 1):
            src = os.path.join(base, rel)
            out_txt = os.path.join(txt_dir, f"{i}.txt")
            out_err = os.path.join(txt_dir, f"{i}.err")
            index_rows.append(f"{i:04d}\t{rel}")
            if (not force) and os.path.exists(out_txt) and os.path.getsize(out_txt) > 0:
                cached += 1
                continue
            rc, err = 0, ""
            if pdf_run:
                try:
                    proc = subprocess.run(
                        ["sh", pdf_run, src, out_txt, "-f", "txt", "-q"],
                        stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, timeout=180,
                    )
                    rc = proc.returncode
                    err = proc.stderr.decode("utf-8", errors="replace")
                except subprocess.TimeoutExpired:
                    rc, err = -9, "timeout(180s)"
            if pdf_run and rc == 0 and os.path.exists(out_txt) and os.path.getsize(out_txt) > 0:
                if os.path.exists(out_err):
                    os.remove(out_err)
                counts["engine"] += 1
                continue
            # 引擎不可用 / 崩溃 / 空输出：跨平台回退
            text, method, ferr = fallback_extract(src, os.path.join(tmpdir, f"p{i}"))
            if text:
                with open(out_txt, "w", encoding="utf-8") as f:
                    f.write(text + "\n")
                if os.path.exists(out_err):
                    os.remove(out_err)
                if method == "tesseract":
                    counts["tesseract"] += 1
                elif method == "pymupdf":
                    counts["pymupdf"] += 1
                elif method == "ocr":
                    counts["vision"] += 1
                else:
                    counts["pdfkit"] += 1
                continue
            reason = f"engine exit={rc}" if pdf_run else "no-engine"
            with open(out_err, "w", encoding="utf-8") as f:
                f.write(f"{reason}\n{err}\nfallback: {ferr}\n")
            pending.append({"id": i, "rel": rel, "reason": reason})
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    with open(os.path.join(txt_dir, "index.tsv"), "w", encoding="utf-8") as f:
        f.write("\n".join(index_rows) + "\n")
    with open(os.path.join(work, "meta.json"), "w", encoding="utf-8") as f:
        json.dump({"base": base, "pdfCount": len(rels)}, f, ensure_ascii=False, indent=2)
    with open(os.path.join(work, "pending_manual.json"), "w", encoding="utf-8") as f:
        json.dump(pending, f, ensure_ascii=False, indent=2)

    fb_total = counts["pymupdf"] + counts["tesseract"] + counts["pdfkit"] + counts["vision"]
    print(f"PDF 总数: {len(rels)}  引擎新提取: {counts['engine']}  回退提取: {fb_total}"
          f"（PyMuPDF {counts['pymupdf']} / Tesseract OCR {counts['tesseract']}"
          f" / PDFKit {counts['pdfkit']} / Vision OCR {counts['vision']}）"
          f"  复用缓存: {cached}  提取失败: {len(pending)}")
    for p in pending:
        print(f"  [待人工读取] #{p['id']} {p['rel']} ({p['reason']})")
    if pending:
        print("提示：失败的 PDF 需人工读取后写入 manual.json（格式见 references/manual_example.json），"
              "再以 --manual 传入 parse.py / run.py。")


if __name__ == "__main__":
    main()
