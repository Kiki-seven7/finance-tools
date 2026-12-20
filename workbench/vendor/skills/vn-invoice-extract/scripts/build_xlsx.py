#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把声明式表格 spec（JSON）用 openpyxl 落成 xlsx。

用途：在没有 WorkBuddy 桌面端 editor_sdk 的环境（Linux 服务器 / Docker / NAS）里，
替代 buildxlsx.mjs 生成与 spec 一致的工作簿；本仓库 hk-dealings 与 vn-invoice-extract
两个技能用到的特性全部支持：
    rows（v / f / d + style + format）、styles、styleRanges、merges、freeze、
    filter、columns、rowHeights

用法:
    python3 build_xlsx.py <spec.json> <output.xlsx>

说明:
    - 公式按原样写入 .xlsx，并设置「打开时全量重算」(fullCalcOnLoad)，Excel/WPS 打开即得结果；
    - styles 字段口径与 buildxlsx.mjs 完全一致（#RRGGBB / align / valign / border 等）。
"""
import json
import sys
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

SUPPORTED_SHEET_KEYS = {
    "name", "rows", "styles", "styleRanges", "merges", "freeze", "filter",
    "columns", "rowHeights",
}
UNSUPPORTED_SHEET_KEYS = ("validations", "conditionalFormats", "charts", "links", "dateSequences")


def argb(hex6: str) -> str:
    return "FF" + str(hex6).lstrip("#").upper()


def _side(value) -> Side:
    if isinstance(value, str):
        return Side(style=value, color="FF000000")
    if isinstance(value, dict):
        color = value.get("color") or "000000"
        return Side(style=value.get("style"), color=argb(color))
    raise ValueError(f"非法边框定义: {value!r}")


def border_sides(raw):
    """返回 {top,bottom,left,right,innerV,innerH} -> Side 的映射。"""
    if isinstance(raw, str):
        s = _side(raw)
        return {"top": s, "bottom": s, "left": s, "right": s}
    if isinstance(raw, dict):
        out = {}
        for k in ("top", "bottom", "left", "right", "innerV", "innerH"):
            if raw.get(k):
                out[k] = _side(raw[k])
        return out
    raise ValueError(f"非法 border: {raw!r}")


def make_font(style: dict) -> Font:
    underline = style.get("underline")
    if underline is True or underline == "single":
        underline = "single"
    elif underline == "none":
        underline = None
    color = style.get("color")
    return Font(
        name=style.get("font") or "Calibri",
        sz=style.get("size") or 11,
        bold=bool(style.get("bold")),
        italic=bool(style.get("italic")),
        strike=bool(style.get("strike")),
        underline=underline if underline in ("single", "double", None) and underline != False else None,
        color=argb(color) if color else None,
    )


def make_fill(style: dict):
    fill = style.get("fill")
    if not fill:
        return None
    c = argb(fill)
    return PatternFill(fill_type="solid", start_color=c, end_color=c)


def make_alignment(style: dict) -> Alignment:
    h = style.get("align")
    if h == "general":
        h = None
    v = style.get("valign")
    return Alignment(horizontal=h, vertical=v, wrap_text=style.get("wrap"))


def apply_border(cell, raw_border, r, c, ctx=None):
    """把 border 合并到单元格已有边框上。ctx=(r1,c1,r2,c2) 用于样式区域内部线。"""
    sides = border_sides(raw_border)
    existing = cell.border
    cur = {k: getattr(existing, k) for k in ("left", "right", "top", "bottom")}
    cur = {k: (v if getattr(v, "style", None) else Side()) for k, v in cur.items()}

    def put(k, side):
        if side is not None:
            cur[k] = side

    put("top", sides.get("top"))
    put("bottom", sides.get("bottom"))
    put("left", sides.get("left"))
    put("right", sides.get("right"))
    if ctx:
        r1, c1, r2, c2 = ctx
        if "innerV" in sides:
            if c < c2:
                put("right", sides["innerV"])
            if c > c1:
                put("left", sides["innerV"])
        if "innerH" in sides:
            if r < r2:
                put("bottom", sides["innerH"])
            if r > r1:
                put("top", sides["innerH"])
    cell.border = Border(left=cur["left"], right=cur["right"], top=cur["top"], bottom=cur["bottom"])


def apply_style(cell, styles: dict, style_name, fmt_override=None, ctx=None):
    """按命名样式设置字体/填充/对齐/数字格式/边框；fmt_override 优先于样式里的 format。"""
    if not style_name:
        if fmt_override:
            cell.number_format = fmt_override
        return
    style = styles.get(style_name)
    if style is None:
        raise ValueError(f"style 引用了未定义的样式: {style_name}")
    unsupported = set(style) - {
        "bold", "italic", "underline", "strike", "font", "size", "color",
        "fill", "align", "valign", "wrap", "format", "border",
    }
    if unsupported:
        raise ValueError(f"style {style_name} 含不支持的字段: {sorted(unsupported)}")
    cell.font = make_font(style)
    fill = make_fill(style)
    if fill is not None:
        cell.fill = fill
    cell.alignment = make_alignment(style)
    nf = fmt_override if fmt_override is not None else style.get("format")
    if nf is not None:
        cell.number_format = nf
    if style.get("border"):
        apply_border(cell, style["border"], cell.row, cell.column, ctx)


def parse_date_value(raw: str):
    """把 YYYY-MM-DD[ HH:mm[:ss]] 转成 datetime（保留日期/时间部分）。"""
    s = str(raw).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"无法解析日期: {raw!r}")


def default_date_format(raw: str) -> str:
    s = str(raw).strip()
    if " " in s:
        return "yyyy-mm-dd hh:mm:ss" if s.count(":") == 2 else "yyyy-mm-dd hh:mm"
    return "yyyy-mm-dd"


def write_cell(ws, r, c, cell, styles):
    if cell is None:
        return
    if isinstance(cell, bool):
        ws.cell(row=r, column=c, value=cell)
        return
    if isinstance(cell, (int, float, str)):
        ws.cell(row=r, column=c, value=cell)
        return
    if not isinstance(cell, dict):
        raise ValueError(f"非法单元格 (row {r}, col {c}): {cell!r}")

    unknown = set(cell) - {"v", "f", "d", "style", "format", "link"}
    if unknown:
        raise ValueError(f"单元格含不支持字段 {sorted(unknown)} (row {r}, col {c})")
    if cell.get("link"):
        raise ValueError("link 单元格在本构建器中不支持")

    style_name = cell.get("style")
    fmt = cell.get("format")
    xl = ws.cell(row=r, column=c)
    kinds = [k for k in ("v", "f", "d") if k in cell]
    if len(kinds) != 1:
        raise ValueError(f"单元格必须且只能指定 v/f/d 之一 (row {r}, col {c}): {cell!r}")
    kind = kinds[0]
    if kind == "v":
        v = cell.get("v")
        if v is not None:
            xl.value = v
    elif kind == "f":
        f = cell.get("f")
        if not isinstance(f, str) or not f.startswith("="):
            raise ValueError(f"公式必须以 = 开头 (row {r}, col {c}): {f!r}")
        xl.value = f
    else:
        raw = cell.get("d")
        xl.value = parse_date_value(raw)
        if fmt is None:
            st_fmt = (styles.get(style_name) or {}).get("format") if style_name else None
            if not st_fmt:
                fmt = default_date_format(str(raw))
    apply_style(xl, styles, style_name, fmt)


def write_sheet(wb, raw):
    unknown = set(raw) - SUPPORTED_SHEET_KEYS - set(UNSUPPORTED_SHEET_KEYS)
    if unknown:
        raise ValueError(f"sheet 不支持字段: {sorted(unknown)}")
    for k in UNSUPPORTED_SHEET_KEYS:
        if raw.get(k):
            raise ValueError(f"sheet 字段 {k} 在本构建器中不支持（两个技能均未使用）")

    name = raw.get("name") or "Sheet"
    if wb.sheetnames == ["Sheet"] and wb["Sheet"].max_row == 1 and wb["Sheet"]["A1"].value is None:
        ws = wb["Sheet"]
        ws.title = name
    else:
        ws = wb.create_sheet(title=name)
    styles = raw.get("styles") or {}

    for r, row in enumerate(raw.get("rows") or [], 1):
        if not isinstance(row, list):
            raise ValueError(f"sheet {name} rows[{r}] 必须是数组")
        for c, cell in enumerate(row, 1):
            write_cell(ws, r, c, cell, styles)

    for sr in raw.get("styleRanges") or []:
        min_col, min_row, max_col, max_row = range_boundaries(sr["range"])
        r1, c1, r2, c2 = min_row, min_col, max_row, max_col
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                apply_style(ws.cell(row=r, column=c), styles, sr["style"], None, (r1, c1, r2, c2))

    for m in raw.get("merges") or []:
        min_col, min_row, max_col, max_row = range_boundaries(m)
        ws.merge_cells(start_row=min_row, start_column=min_col, end_row=max_row, end_column=max_col)

    freeze = raw.get("freeze")
    if freeze:
        rows = int(freeze.get("rows") or 0)
        cols = int(freeze.get("cols") or 0)
        if rows or cols:
            ws.freeze_panes = ws.cell(row=rows + 1, column=cols + 1)

    if raw.get("filter"):
        ws.auto_filter.ref = str(raw["filter"])

    for key, width in (raw.get("columns") or {}).items():
        m = str(key).upper().split(":")
        c1 = column_index_from_string(m[0])
        c2 = column_index_from_string(m[1]) if len(m) > 1 else c1
        for c in range(min(c1, c2), max(c1, c2) + 1):
            ws.column_dimensions[get_column_letter(c)].width = float(width)

    for key, height in (raw.get("rowHeights") or {}).items():
        m = str(key).split(":")
        r1 = int(m[0])
        r2 = int(m[1]) if len(m) > 1 else r1
        for r in range(min(r1, r2), max(r1, r2) + 1):
            ws.row_dimensions[r].height = round(float(height) * 0.75, 2)  # 像素 -> 磅


def build(spec: dict, out_path: str):
    sheets = spec.get("sheets")
    if not isinstance(sheets, list) or not sheets:
        raise ValueError("spec.sheets 必须是非空数组")
    wb = Workbook()
    for raw in sheets:
        write_sheet(wb, raw)
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(out_path)


def main():
    if len(sys.argv) < 3:
        sys.exit("用法: python3 build_xlsx.py <spec.json> <output.xlsx>")
    spec_path, out_path = sys.argv[1], sys.argv[2]
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)
    build(spec, out_path)
    print(f"[build_xlsx] openpyxl 已生成 {out_path}（{len(spec['sheets'])} 个工作表）")


if __name__ == "__main__":
    main()
