# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Open an existing .xlsx / .csv file into the editable document.

Zero dependencies (zipfile + ElementTree).  The window grid uses a
fixed layout -- row 1 title, row 2 subtitle, row 3 headers, data from
row 4 -- so imported sheets are mapped onto that layout and formula
row references are shifted to match.  Files produced by this app are
detected and opened exactly as they were saved.

Honest boundaries: values, formulas (incl. shared formulas), number
formats, bold/fill/colour/alignment, column widths, dropdown
validations and colour scales come across.  Charts, images, macros,
pivot tables and merged ranges beyond the title are not imported;
the caller gets warning codes so the window can say so.
"""
import csv
import datetime
import io
import os
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET

from .planner import _FORMULA_OK

MAX_FILE_BYTES = 20 * 1024 * 1024
MAX_UNPACKED_BYTES = 120 * 1024 * 1024
MAX_SHEETS = 10
MAX_ROWS = 500
MAX_COLS = 26

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships",
       "pr": "http://schemas.openxmlformats.org/package/2006/"
             "relationships"}
_BUILTIN_FMT = {
    1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%",
    11: "0.00E+00", 12: "# ?/?", 13: "# ??/??", 14: "yyyy-mm-dd",
    15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "yyyy-mm-dd h:mm",
    37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
    44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}
_TOTAL_LABELS = {"合计", "总计", "总和", "total", "totals", "sum"}


# ------------------------------------------------------------------ helpers
def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _children(el, name):
    return [c for c in el if _local(c.tag) == name]


def _child(el, name):
    for c in el:
        if _local(c.tag) == name:
            return c
    return None


def _desc(el, name):
    for c in el.iter():
        if _local(c.tag) == name:
            return c
    return None


def _rich_text(el):
    """Text of a shared-string / inline-string element (no phonetics)."""
    if el is None:
        return ""
    parts = []
    for node in el:
        name = _local(node.tag)
        if name == "t":
            parts.append(node.text or "")
        elif name == "r":
            t = _child(node, "t")
            if t is not None:
                parts.append(t.text or "")
    return "".join(parts)


def _col_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


_REF_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")


def _parse_ref(ref):
    m = _REF_RE.match(ref or "")
    if not m:
        return None
    return int(m.group(4)), _col_index(m.group(2))


def _fmt_type(fmt):
    if not fmt:
        return None
    low = fmt.lower()
    # strip quoted literals / bracketed locale & colour codes
    clean = re.sub(r'"[^"]*"', "", low)
    clean = re.sub(r"\[[^\]]*\]", "", clean)
    if "%" in clean:
        return "percent"
    if re.search(r"[ymdhs]", clean) and not re.search(r"[#0]", clean):
        return "date"
    if any(sym in fmt for sym in ("¥", "￥", "$", "€", "£")):
        return "money" if "." in clean else "money0"
    if "#" in clean or "0" in clean:
        return "number" if "." in clean else "int"
    return None


def _serial_to_iso(value, date1904=False):
    base = datetime.datetime(1904, 1, 1) if date1904 else \
        datetime.datetime(1899, 12, 30)
    try:
        dt = base + datetime.timedelta(days=float(value))
    except (OverflowError, ValueError):
        return str(value)
    if dt.hour or dt.minute or dt.second:
        return dt.strftime("%Y-%m-%d %H:%M")
    return dt.date().isoformat()


def _number(text):
    try:
        value = float(text)
    except (TypeError, ValueError):
        return text
    return int(value) if value == int(value) and abs(value) < 1e15 \
        else value


# ------------------------------------------------------- formula row shift
def _shift_formula(formula, row_map, sheet_maps, current_sheet):
    """Shift row references through each sheet's row mapping.

    row_map / sheet_maps: callable(original_row) -> editor_row.
    String literals, function names and column-only refs are untouched.
    """
    out = []
    i, n = 0, len(formula)
    while i < n:
        ch = formula[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(formula[i:j + 1])
            i = j + 1
            continue
        # optional sheet prefix: 'My Sheet'! or Sheet1!
        sheet_name = None
        rest = formula[i:]
        m = re.match(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u4e00-\u9fff]+))!",
                     rest)
        prefix_len = 0
        if m and (i == 0 or not re.match(r"[A-Za-z0-9_.]",
                                         formula[i - 1])):
            sheet_name = (m.group(1) or m.group(2)).replace("''", "'")
            prefix_len = m.end()
            rest = formula[i + prefix_len:]
        m2 = re.match(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)", rest)
        prev_ok = i == 0 or not re.match(r"[A-Za-z0-9_.]", formula[i - 1])
        if m2 and prev_ok and not rest[m2.end():].startswith("("):
            target = sheet_maps.get(sheet_name, row_map) \
                if sheet_name else row_map
            if sheet_name and sheet_name not in sheet_maps:
                out.append(formula[i:i + prefix_len + m2.end()])
            else:
                new_row = target(int(m2.group(4)))
                out.append(formula[i:i + prefix_len] + m2.group(1) +
                           m2.group(2) + m2.group(3) + str(new_row))
            i += prefix_len + m2.end()
            continue
        # row-only range such as 2:5 (not a time / ratio inside a call)
        m3 = re.match(r"(\$?)(\d+):(\$?)(\d+)", rest)
        if m3 and prev_ok:
            target = sheet_maps.get(sheet_name, row_map) \
                if sheet_name else row_map
            if sheet_name and sheet_name not in sheet_maps:
                out.append(formula[i:i + prefix_len + m3.end()])
            else:
                out.append(formula[i:i + prefix_len] + m3.group(1) +
                           str(target(int(m3.group(2)))) + ":" +
                           m3.group(3) +
                           str(target(int(m3.group(4)))))
            i += prefix_len + m3.end()
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def _shift_relative(formula, d_row, d_col):
    """Expand a shared formula for a cell offset from its master."""
    def col_name(idx):
        out = ""
        idx += 1
        while idx > 0:
            idx, rem = divmod(idx - 1, 26)
            out = chr(65 + rem) + out
        return out
    out, i, n = [], 0, len(formula)
    while i < n:
        if formula[i] == '"':
            j = formula.find('"', i + 1)
            j = n - 1 if j < 0 else j
            out.append(formula[i:j + 1])
            i = j + 1
            continue
        m = re.match(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)", formula[i:])
        prev_ok = i == 0 or not re.match(r"[A-Za-z0-9_.!]",
                                         formula[i - 1])
        if m and prev_ok and not formula[i + m.end():].startswith("("):
            col = _col_index(m.group(2))
            row = int(m.group(4))
            if not m.group(1):
                col += d_col
            if not m.group(3):
                row += d_row
            out.append(m.group(1) + col_name(max(0, col)) +
                       m.group(3) + str(max(1, row)))
            i += m.end()
            continue
        out.append(formula[i])
        i += 1
    return "".join(out)


def _clean_formula(formula):
    """Return the formula if the editor/exporter can keep it, else None."""
    if not formula:
        return None
    text = formula if formula.startswith("=") else "=" + formula
    if len(text) > 200 or "[" in text or "]" in text:
        return None
    if not _FORMULA_OK.match(text):
        return None
    return text


# ------------------------------------------------------------------- styles
class _Styles:
    def __init__(self, xml_bytes):
        self.numfmts = dict(_BUILTIN_FMT)
        self.fonts = []
        self.fills = []
        self.xfs = []
        if not xml_bytes:
            return
        root = ET.fromstring(xml_bytes)
        for el in root.iter():
            name = _local(el.tag)
            if name == "numFmt":
                try:
                    self.numfmts[int(el.get("numFmtId"))] = \
                        el.get("formatCode") or ""
                except (TypeError, ValueError):
                    pass
        fonts = _child(root, "fonts")
        if fonts is not None:
            for font in _children(fonts, "font"):
                color = _child(font, "color")
                rgb = color.get("rgb") if color is not None else None
                self.fonts.append({
                    "bold": _child(font, "b") is not None,
                    "color": rgb[-6:].upper() if rgb and len(rgb) >= 6
                    else None})
        fills = _child(root, "fills")
        if fills is not None:
            for fill in _children(fills, "fill"):
                pattern = _child(fill, "patternFill")
                fg = _child(pattern, "fgColor") \
                    if pattern is not None else None
                rgb = fg.get("rgb") if fg is not None else None
                kind = pattern.get("patternType") \
                    if pattern is not None else None
                self.fills.append(
                    rgb[-6:].upper()
                    if rgb and len(rgb) >= 6 and kind == "solid" else None)
        xfs = _child(root, "cellXfs")
        if xfs is not None:
            for xf in _children(xfs, "xf"):
                align = _child(xf, "alignment")
                try:
                    fmt_id = int(xf.get("numFmtId") or 0)
                    font_id = int(xf.get("fontId") or 0)
                    fill_id = int(xf.get("fillId") or 0)
                except ValueError:
                    fmt_id = font_id = fill_id = 0
                self.xfs.append({
                    "fmt": self.numfmts.get(fmt_id, ""),
                    "font": self.fonts[font_id]
                    if font_id < len(self.fonts) else {},
                    "fill": self.fills[fill_id]
                    if fill_id < len(self.fills) else None,
                    "align": align.get("horizontal")
                    if align is not None else None})

    def cell(self, style_idx):
        if style_idx is None or style_idx >= len(self.xfs):
            return {}
        return self.xfs[style_idx]


# --------------------------------------------------------------------- xlsx
def _read_zip(data):
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise ValueError("文件不是有效的 .xlsx（无法打开压缩包）")
    total = 0
    names = {}
    for info in zf.infolist():
        total += info.file_size
        if total > MAX_UNPACKED_BYTES:
            raise ValueError("文件解压后过大，已停止打开")
        names[info.filename.replace("\\", "/")] = info
    return zf, names


def _zip_read(zf, names, path):
    info = names.get(path)
    if info is None:
        return None
    raw = zf.read(info)
    if b"<!DOCTYPE" in raw[:4096]:
        raise ValueError("文件包含不安全的 XML 声明，已停止打开")
    return raw


def _rels(zf, names, path):
    raw = _zip_read(zf, names, path)
    out = {}
    if not raw:
        return out
    for el in ET.fromstring(raw):
        out[el.get("Id")] = el.get("Target") or ""
    return out


def _resolve(base_dir, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target))


def _parse_sheet(raw, shared, styles, date1904):
    root = ET.fromstring(raw)
    cells = {}
    widths = {}
    merges = []
    validations = []
    color_scale = False
    shared_formulas = {}
    max_row = max_col = 0

    cols_el = _child(root, "cols")
    if cols_el is not None:
        for col in _children(cols_el, "col"):
            try:
                lo, hi = int(col.get("min")), int(col.get("max"))
                width = float(col.get("width"))
            except (TypeError, ValueError):
                continue
            for idx in range(lo - 1, min(hi, MAX_COLS)):
                widths[idx] = max(6.0, min(48.0, width))

    sheet_data = _child(root, "sheetData")
    pending_shared = []
    if sheet_data is not None:
        for row_el in _children(sheet_data, "row"):
            try:
                row_no = int(row_el.get("r"))
            except (TypeError, ValueError):
                row_no = max_row + 1
            next_col = 0
            for c in _children(row_el, "c"):
                ref = _parse_ref(c.get("r"))
                if ref:
                    r, col = ref
                else:
                    r, col = row_no, next_col
                next_col = col + 1
                if col >= MAX_COLS + 40 or r > MAX_ROWS + 200:
                    # keep scanning for size reporting, store nothing huge
                    max_row = max(max_row, r)
                    max_col = max(max_col, col)
                    continue
                try:
                    style_idx = int(c.get("s"))
                except (TypeError, ValueError):
                    style_idx = None
                style = styles.cell(style_idx)
                cell_type = c.get("t")
                value_el = _child(c, "v")
                formula_el = _child(c, "f")
                formula = None
                if formula_el is not None:
                    if formula_el.get("t") == "shared":
                        si = formula_el.get("si")
                        if formula_el.text:
                            shared_formulas[si] = (formula_el.text, r, col)
                            formula = formula_el.text
                        else:
                            pending_shared.append((r, col, si))
                    else:
                        formula = formula_el.text
                raw_value = value_el.text if value_el is not None else None
                if cell_type == "s":
                    try:
                        value = shared[int(raw_value)]
                    except (TypeError, ValueError, IndexError):
                        value = ""
                elif cell_type == "inlineStr":
                    value = _rich_text(_child(c, "is"))
                elif cell_type == "b":
                    value = "TRUE" if raw_value in ("1", "true") else "FALSE"
                elif cell_type in ("str", "e"):
                    value = raw_value or ""
                elif raw_value is None:
                    value = ""
                else:
                    value = _number(raw_value)
                    if isinstance(value, (int, float)) and \
                            _fmt_type(style.get("fmt")) == "date":
                        value = _serial_to_iso(value, date1904)
                if value == "" and not formula and \
                        not (style.get("fill") or
                             (style.get("font") or {}).get("bold")):
                    continue
                cells[(r, col)] = {"v": value, "f": formula,
                                   "style": style}
                max_row = max(max_row, r)
                max_col = max(max_col, col)
    for r, col, si in pending_shared:
        master = shared_formulas.get(si)
        cell = cells.get((r, col))
        if master and cell is not None:
            text, mr, mc = master
            cell["f"] = _shift_relative(text, r - mr, col - mc)

    merge_el = _child(root, "mergeCells")
    if merge_el is not None:
        for m in _children(merge_el, "mergeCell"):
            merges.append(m.get("ref") or "")
    dvs = _child(root, "dataValidations")
    if dvs is not None:
        for dv in _children(dvs, "dataValidation"):
            f1 = _child(dv, "formula1")
            validations.append((dv.get("sqref") or "",
                                dv.get("type") or "",
                                f1.text if f1 is not None else ""))
    for el in root.iter():
        if _local(el.tag) == "colorScale":
            color_scale = True
    return {"cells": cells, "widths": widths, "merges": merges,
            "validations": validations, "color_scale": color_scale,
            "max_row": max_row, "max_col": max_col,
            "drawing": _child(root, "drawing") is not None}


def _row_values(sheet, row, ncols):
    return [sheet["cells"].get((row, c), {}).get("v", "")
            for c in range(ncols)]


def _nonempty(values):
    return [v for v in values if v != "" and v is not None]


def _layout(sheet, filename_stem):
    """Decide title/subtitle/header mapping for one raw sheet.

    Returns dict with title, subtitle, header_row, first_data_row,
    row_map(original_row) -> editor_row and note_row (or None).
    """
    cells = sheet["cells"]
    rows_with = sorted({r for r, _c in cells
                        if cells[(r, _c)].get("v") not in ("", None)})
    if not rows_with:
        return {"title": filename_stem, "subtitle": "", "header_row": 1,
                "first_data": 2, "kind": "empty",
                "row_map": lambda r: r + 2}
    first = rows_with[0]
    ncols = sheet["max_col"] + 1

    def count(row):
        return len(_nonempty(_row_values(sheet, row, ncols)))

    def first_value(row):
        values = _nonempty(_row_values(sheet, row, ncols))
        return str(values[0]) if values else ""

    merged_title = any(
        re.match(r"A%d:" % first, m or "") for m in sheet["merges"])
    # App layout: title / subtitle / headers on rows 1-3
    if first == 1 and count(1) == 1 and count(2) <= 1 and count(3) >= 2:
        return {"title": first_value(1), "subtitle": first_value(2),
                "header_row": 3, "first_data": 4, "kind": "app",
                "row_map": lambda r: r}
    # Title row, then headers
    if count(first) == 1 and (merged_title or first == 1) and \
            count(first + 1) >= 2:
        header = first + 1

        def row_map(r, first=first, header=header):
            if r <= first:
                return 1
            return r + (3 - header)
        return {"title": first_value(first), "subtitle": "",
                "header_row": header, "first_data": header + 1,
                "kind": "title", "row_map": row_map}
    # Plain table: first non-empty row is the header
    header = first
    shift = 3 - header
    return {"title": filename_stem, "subtitle": "",
            "header_row": header, "first_data": header + 1,
            "kind": "plain", "row_map": lambda r, s=shift: r + s}


def _infer_type(name, values, fmt_types):
    from .planner import _guess_type
    for kind in ("percent", "date", "money", "money0"):
        if fmt_types.count(kind) >= max(1, len(fmt_types) // 2):
            return kind
    guessed = _guess_type(name)
    if re.search(r"率|占比|比例|percent|rate|ratio", name, re.I):
        guessed = "percent"
    plain = [v.get("v") if isinstance(v, dict) else v for v in values]
    numeric = [v for v in plain if isinstance(v, (int, float))]
    formulas = [v for v in values if isinstance(v, dict)]
    if guessed in ("money", "money0", "percent", "int", "number") and \
            (numeric or formulas):
        return guessed
    if numeric and len(numeric) == len(_nonempty(plain)):
        if guessed in ("money", "money0", "percent", "int", "number"):
            return guessed
        return "int" if all(float(v) == int(v) for v in numeric) \
            else "number"
    dates = [v for v in _nonempty(plain)
             if isinstance(v, str) and
             re.match(r"^\d{4}-\d{2}-\d{2}", v)]
    if dates and len(dates) == len(_nonempty(plain)):
        return "date"
    if fmt_types:
        return fmt_types[0]
    return guessed if guessed == "center" else "text"


def _editor_sheet(raw, layout, sheet_maps, current_name, warnings):
    cells = raw["cells"]
    header_row = layout["header_row"]
    first_data = layout["first_data"]
    last_row = raw["max_row"]
    # trailing note row (app layout: blank row, then one long text)
    note = ""
    if layout["kind"] == "app" and last_row > first_data:
        values = _nonempty(_row_values(raw, last_row, raw["max_col"] + 1))
        above = _nonempty(_row_values(raw, last_row - 1,
                                       raw["max_col"] + 1))
        if len(values) == 1 and not above and len(str(values[0])) > 12:
            note = str(values[0])
            last_row -= 2
    data_end = last_row
    summary_row = None
    if data_end >= first_data:
        label = str(cells.get((data_end, 0), {}).get("v") or "") \
            .strip().lower()
        if label in _TOTAL_LABELS and data_end > first_data:
            summary_row = data_end
            data_end -= 1
    ncols = raw["max_col"] + 1
    if ncols > MAX_COLS:
        warnings.add("truncated_cols")
        ncols = MAX_COLS
    ncols = max(1, ncols)
    row_count = max(0, data_end - first_data + 1)
    if row_count > MAX_ROWS:
        warnings.add("truncated_rows")
        data_end = first_data + MAX_ROWS - 1
        row_count = MAX_ROWS
        summary_row = None

    headers = []
    for c in range(ncols):
        value = cells.get((header_row, c), {}).get("v", "")
        headers.append(str(value).strip()[:30] if value != ""
                       else "列%d" % (c + 1))

    def convert(r, c):
        cell = cells.get((r, c))
        if not cell:
            return ""
        formula = cell.get("f")
        if formula:
            shifted = _shift_formula("=" + formula.lstrip("="),
                                     layout["row_map"], sheet_maps,
                                     current_name)
            cleaned = _clean_formula(shifted)
            if cleaned:
                cached = cell.get("v")
                return {"f": cleaned,
                        "v": cached if isinstance(cached, (int, float, str))
                        and not isinstance(cached, bool) else None}
            warnings.add("formulas_cached")
            return cell.get("v", "")
        return cell.get("v", "")

    rows = [[convert(r, c) for c in range(ncols)]
            for r in range(first_data, data_end + 1)]
    while rows and all(v == "" for v in rows[-1]):
        rows.pop()
    summary = None
    if summary_row is not None:
        summary = [convert(summary_row, c) for c in range(ncols)]

    columns = []
    for c in range(ncols):
        fmt_types = []
        for r in range(first_data, data_end + 1):
            style = cells.get((r, c), {}).get("style") or {}
            kind = _fmt_type(style.get("fmt"))
            if kind:
                fmt_types.append(kind)
        width = raw["widths"].get(c)
        if not width:
            longest = max([len(headers[c])] +
                          [len(str(row[c].get("v", "") if
                                   isinstance(row[c], dict) else row[c]))
                           for row in rows[:50]] or [8])
            width = max(10.0, min(36.0, longest * 1.7 + 4))
        columns.append({
            "name": headers[c],
            "type": _infer_type(headers[c], [row[c] for row in rows],
                                fmt_types),
            "width": round(float(width), 1)})

    cell_styles = {}
    for (r, c), cell in cells.items():
        if c >= ncols or r > (summary_row or data_end):
            continue
        style = cell.get("style") or {}
        font = style.get("font") or {}
        entry = {}
        if font.get("bold"):
            entry["bold"] = True
        if style.get("fill") and style["fill"] != "FFFFFF":
            entry["fill"] = style["fill"]
        if font.get("color") and font["color"] not in ("000000",):
            entry["color"] = font["color"]
        if style.get("align") in ("left", "center", "right"):
            entry["align"] = style["align"]
        if not entry:
            continue
        editor_row = layout["row_map"](r)
        if r < header_row and layout["kind"] == "plain":
            continue
        if editor_row <= 3 and entry.get("fill") and "color" not in entry:
            entry["color"] = "1F2937"
        cell_styles["%d:%d" % (editor_row, c)] = entry

    validations = {}
    for sqref, kind, formula in raw["validations"]:
        if kind != "list" or not formula:
            continue
        text = formula.strip()
        if not (text.startswith('"') and text.endswith('"')):
            continue
        options = [o for o in text[1:-1].split(",") if o]
        for part in sqref.split():
            start = part.split(":")[0]
            ref = _parse_ref(start.replace("$", ""))
            if ref and ref[1] < ncols and options:
                validations.setdefault(headers[ref[1]], options[:30])

    for merge in raw["merges"]:
        start = _parse_ref((merge or "").split(":")[0].replace("$", ""))
        if not start:
            continue
        # title / subtitle / footer-note merges are recreated on save
        if start[0] <= 2 or start[0] > (summary_row or data_end):
            continue
        warnings.add("merged_dropped")
        break

    subtitle = layout["subtitle"]
    if layout["kind"] == "plain":
        subtitle = "由上传文件导入 · 改完点下载保存"
    return {"name": current_name[:31], "title": layout["title"][:80],
            "subtitle": subtitle[:120], "note": note[:160],
            "columns": columns, "rows": rows, "summary": summary,
            "chart": None, "validations": validations,
            "color_scale": bool(raw["color_scale"]),
            "cell_styles": cell_styles}


def import_xlsx(data, filename):
    zf, names = _read_zip(data)
    if "xl/workbook.xml" not in names:
        raise ValueError("文件不是有效的 .xlsx（缺少工作簿）")
    warnings = set()
    if any(name.startswith("xl/charts/") for name in names):
        warnings.add("charts_dropped")
    if any(name.startswith("xl/media/") for name in names):
        warnings.add("images_dropped")
    if "xl/vbaProject.bin" in names:
        warnings.add("macros_dropped")
    if any(name.startswith("xl/externalLinks/") for name in names):
        warnings.add("external_links")

    shared = []
    raw_shared = _zip_read(zf, names, "xl/sharedStrings.xml")
    if raw_shared:
        root = ET.fromstring(raw_shared)
        shared = [_rich_text(si) for si in _children(root, "si")]
    styles = _Styles(_zip_read(zf, names, "xl/styles.xml"))

    workbook = ET.fromstring(_zip_read(zf, names, "xl/workbook.xml"))
    date1904 = False
    for el in workbook.iter():
        if _local(el.tag) == "workbookPr":
            date1904 = el.get("date1904") in ("1", "true")
    rels = _rels(zf, names, "xl/_rels/workbook.xml.rels")
    sheets_el = _desc(workbook, "sheets")
    sheet_defs = []
    if sheets_el is not None:
        for el in _children(sheets_el, "sheet"):
            rid = el.get("{%s}id" % _NS["r"]) or el.get("r:id")
            target = rels.get(rid, "")
            path = _resolve("xl", target) if target else ""
            sheet_defs.append((el.get("name") or "工作表",
                               el.get("state") or "visible", path))
    visible = [(name, path) for name, state, path in sheet_defs
               if state == "visible" and path in names]
    if len(visible) < len(sheet_defs):
        warnings.add("hidden_sheets")
    if not visible:
        raise ValueError("文件里没有可打开的工作表")
    if len(visible) > MAX_SHEETS:
        warnings.add("truncated_sheets")
        visible = visible[:MAX_SHEETS]

    stem = os.path.splitext(os.path.basename(filename or "表格"))[0]
    raw_sheets = []
    for name, path in visible:
        raw = _parse_sheet(_zip_read(zf, names, path), shared, styles,
                           date1904)
        raw_sheets.append((name, raw))
    layouts = {name: _layout(raw, stem) for name, raw in raw_sheets}
    sheet_maps = {name: layout["row_map"]
                  for name, layout in layouts.items()}
    sheets = [_editor_sheet(raw, layouts[name], sheet_maps, name,
                            warnings)
              for name, raw in raw_sheets]
    title = sheets[0]["title"] if layouts[visible[0][0]]["kind"] != "plain" \
        else stem
    doc = {"title": title[:80], "theme": "green", "engine": "import",
           "model": "", "sheets": sheets}
    info = {"format": "xlsx", "sheets": len(sheets),
            "rows": sum(len(s["rows"]) for s in sheets),
            "columns": max(len(s["columns"]) for s in sheets),
            "warnings": sorted(warnings)}
    return doc, info


# ---------------------------------------------------------------------- csv
def _csv_cell(text):
    s = text.strip()
    if s.startswith("="):
        cleaned = _clean_formula(s)
        return {"f": cleaned, "v": None} if cleaned else s
    if re.match(r"^-?\d+(\.\d+)?%$", s):
        return float(s[:-1]) / 100
    cleaned = s.replace(",", "").replace("¥", "").replace("￥", "")
    if re.match(r"^-?\d+(\.\d+)?$", cleaned):
        return _number(cleaned)
    return s


def import_csv(data, filename):
    text = None
    for encoding in ("utf-8-sig", "gb18030", "big5"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("文件编码无法识别，请另存为 UTF-8 的 CSV")
    sample = text.strip("\ufeff\r\n ")
    if not sample:
        raise ValueError("文件是空的")
    first_line = sample.splitlines()[0]
    delimiter = max([",", "\t", ";", "|"],
                    key=lambda d: first_line.count(d))
    rows = [r for r in csv.reader(io.StringIO(sample),
                                  delimiter=delimiter)
            if any(cell.strip() for cell in r)]
    if not rows:
        raise ValueError("文件里没有数据")
    warnings = set()
    ncols = max(len(r) for r in rows)
    if ncols > MAX_COLS:
        warnings.add("truncated_cols")
        ncols = MAX_COLS
    header = [rows[0][i].strip()[:30] if i < len(rows[0]) and
              rows[0][i].strip() else "列%d" % (i + 1)
              for i in range(ncols)]
    body_raw = rows[1:]
    if len(body_raw) > MAX_ROWS:
        warnings.add("truncated_rows")
        body_raw = body_raw[:MAX_ROWS]
    body = [[_csv_cell(r[i]) if i < len(r) else ""
             for i in range(ncols)] for r in body_raw]
    summary = None
    if body and str(body[-1][0]).strip().lower() in _TOTAL_LABELS \
            and len(body) > 1:
        summary = body.pop()
    columns = []
    for c in range(ncols):
        values = [row[c] for row in body]
        plain = [v.get("v") if isinstance(v, dict) else v for v in values]
        columns.append({"name": header[c],
                        "type": _infer_type(header[c], plain, []),
                        "width": 16})
    stem = os.path.splitext(os.path.basename(filename or "数据表"))[0]
    sheet = {"name": "数据表", "title": stem[:80],
             "subtitle": "由上传文件导入 · 改完点下载保存", "note": "",
             "columns": columns, "rows": body, "summary": summary,
             "chart": None, "validations": {}, "color_scale": False,
             "cell_styles": {}}
    doc = {"title": stem[:80], "theme": "green", "engine": "import",
           "model": "", "sheets": [sheet]}
    info = {"format": "csv", "sheets": 1, "rows": len(body),
            "columns": ncols, "warnings": sorted(warnings)}
    return doc, info


def import_file(data, filename):
    """bytes + filename -> (editor doc, info). Raises ValueError."""
    if not data:
        raise ValueError("文件是空的")
    if len(data) > MAX_FILE_BYTES:
        raise ValueError("文件超过 20MB，已停止打开")
    ext = os.path.splitext(filename or "")[1].lower()
    if ext in (".xlsx", ".xlsm") or data[:2] == b"PK":
        return import_xlsx(data, filename)
    if ext in (".csv", ".tsv", ".txt"):
        return import_csv(data, filename)
    raise ValueError("只支持 .xlsx 和 .csv 文件")
