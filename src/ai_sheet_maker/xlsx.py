# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
"""Zero-dependency .xlsx writer: styles, formulas, charts, validation.

Writes real Office Open XML (the .xlsx zip format) with the standard
library only, so the packaged app needs no third-party spreadsheet
library.  Supports multi-sheet workbooks, merged titles, themed
headers, banded rows, number formats (money/percent/date), live
formulas with cached values, freeze panes, filters, print setup,
data validation dropdowns, colour-scale conditional formatting and
native bar / line / pie charts.
"""
import datetime
import io
import zipfile
from xml.sax.saxutils import escape as _esc

THEMES = {
    "blue":   {"main": "2563EB", "dark": "1E40AF", "light": "DBEAFE",
               "alt": "EFF6FF"},
    "green":  {"main": "16A34A", "dark": "166534", "light": "DCFCE7",
               "alt": "F0FDF4"},
    "orange": {"main": "EA580C", "dark": "9A3412", "light": "FFEDD5",
               "alt": "FFF7ED"},
    "purple": {"main": "7C3AED", "dark": "5B21B6", "light": "EDE9FE",
               "alt": "F5F3FF"},
    "pink":   {"main": "DB2777", "dark": "9D174D", "light": "FCE7F3",
               "alt": "FDF2F8"},
    "teal":   {"main": "0D9488", "dark": "115E59", "light": "CCFBF1",
               "alt": "F0FDF9"},
    "mono":   {"main": "374151", "dark": "111827", "light": "E5E7EB",
               "alt": "F9FAFB"},
}
PALETTE = ["2563EB", "16A34A", "EA580C", "7C3AED", "DB2777",
           "0D9488", "CA8A04", "DC2626"]


def col_letter(index):
    """1 -> A, 27 -> AA."""
    out = ""
    while index > 0:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


def _a(text):
    return _esc(str(text), {'"': "&quot;"})


class _Styles:
    """Collect fonts/fills/borders/numFmts and hand out cellXfs ids."""

    def __init__(self, theme):
        self.t = theme
        self.fonts = []
        self.fills = []
        self.numfmts = {}
        self.xfs = []
        self._xf_cache = {}
        self._font_cache = {}
        self._fill_cache = {}
        # mandatory first fills: none + gray125
        self._fill(None)
        self._fill("gray125")

    def _font(self, size=11, bold=False, color="1F2937", name="Calibri"):
        key = (size, bold, color, name)
        if key not in self._font_cache:
            self._font_cache[key] = len(self.fonts)
            self.fonts.append(key)
        return self._font_cache[key]

    def _fill(self, color):
        if color not in self._fill_cache:
            self._fill_cache[color] = len(self.fills)
            self.fills.append(color)
        return self._fill_cache[color]

    def _numfmt(self, fmt):
        if not fmt:
            return 0
        builtin = {"0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4,
                   "0%": 9, "0.0%": 10, "yyyy-mm-dd": 14}
        if fmt in builtin:
            return builtin[fmt]
        if fmt not in self.numfmts:
            self.numfmts[fmt] = 164 + len(self.numfmts)
        return self.numfmts[fmt]

    def xf(self, font=None, fill=None, fmt=None, align=None, border=1):
        f = self._font(**(font or {}))
        fl = self._fill(fill)
        nf = self._numfmt(fmt)
        key = (f, fl, nf, align, border)
        if key not in self._xf_cache:
            self._xf_cache[key] = len(self.xfs)
            self.xfs.append(key)
        return self._xf_cache[key]

    def xml(self):
        fonts = "".join(
            "<font>%s<sz val=\"%s\"/><color rgb=\"FF%s\"/>"
            "<name val=\"%s\"/></font>"
            % ("<b/>" if b else "", s, c, _a(n))
            for s, b, c, n in self.fonts)
        fills = ""
        for c in self.fills:
            if c is None:
                fills += '<fill><patternFill patternType="none"/></fill>'
            elif c == "gray125":
                fills += ('<fill><patternFill patternType="gray125"/>'
                          '</fill>')
            else:
                fills += ('<fill><patternFill patternType="solid">'
                          '<fgColor rgb="FF%s"/><bgColor rgb="FF%s"/>'
                          '</patternFill></fill>' % (c, c))
        thin = ('<border><left style="thin"><color rgb="FFD1D5DB"/></left>'
                '<right style="thin"><color rgb="FFD1D5DB"/></right>'
                '<top style="thin"><color rgb="FFD1D5DB"/></top>'
                '<bottom style="thin"><color rgb="FFD1D5DB"/></bottom>'
                '</border>')
        borders = "<border/><border>%s</border>" % thin[8:-9] \
            if False else "<border/>" + thin
        numfmts = ""
        if self.numfmts:
            numfmts = '<numFmts count="%d">%s</numFmts>' % (
                len(self.numfmts),
                "".join('<numFmt numFmtId="%d" formatCode="%s"/>'
                        % (i, _a(f)) for f, i in self.numfmts.items()))
        xfs = ""
        for f, fl, nf, align, border in self.xfs:
            al = ""
            if align:
                h, v, wrap = align
                al = ('<alignment horizontal="%s" vertical="%s"%s/>'
                      % (h, v, ' wrapText="1"' if wrap else ""))
            xfs += ('<xf numFmtId="%d" fontId="%d" fillId="%d" '
                    'borderId="%d" xfId="0" applyNumberFormat="%d" '
                    'applyFont="1" applyFill="1" applyBorder="1" '
                    'applyAlignment="1">%s</xf>'
                    % (nf, f, fl, border, 1 if nf else 0, al))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/'
                'spreadsheetml/2006/main">%s'
                '<fonts count="%d">%s</fonts>'
                '<fills count="%d">%s</fills>'
                '<borders count="2">%s</borders>'
                '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" '
                'fillId="0" borderId="0"/></cellStyleXfs>'
                '<cellXfs count="%d">%s</cellXfs>'
                '<cellStyles count="1"><cellStyle name="Normal" xfId="0" '
                'builtinId="0"/></cellStyles></styleSheet>'
                % (numfmts, len(self.fonts), fonts, len(self.fills),
                   fills, borders, len(self.xfs), xfs))


_FMT = {"money": "¥#,##0.00", "money0": "¥#,##0", "number": "#,##0.00",
        "int": "#,##0", "percent": "0.0%", "date": "yyyy-mm-dd"}


def _cell_xml(ref, value, style):
    if value is None or value == "":
        return '<c r="%s" s="%d"/>' % (ref, style)
    if isinstance(value, dict) and "f" in value:
        formula = str(value["f"]).lstrip("=")
        cached = value.get("v")
        if cached is None:
            return ('<c r="%s" s="%d"><f>%s</f></c>'
                    % (ref, style, _esc(formula)))
        if isinstance(cached, str):
            return ('<c r="%s" s="%d" t="str"><f>%s</f><v>%s</v></c>'
                    % (ref, style, _esc(formula), _esc(cached)))
        return ('<c r="%s" s="%d"><f>%s</f><v>%r</v></c>'
                % (ref, style, _esc(formula), float(cached)))
    if isinstance(value, bool):
        return ('<c r="%s" s="%d" t="b"><v>%d</v></c>'
                % (ref, style, 1 if value else 0))
    if isinstance(value, (int, float)):
        return ('<c r="%s" s="%d"><v>%r</v></c>'
                % (ref, style, float(value)))
    if isinstance(value, (datetime.date, datetime.datetime)):
        base = datetime.datetime(1899, 12, 30)
        dt = value if isinstance(value, datetime.datetime) else \
            datetime.datetime(value.year, value.month, value.day)
        serial = (dt - base).days + (dt - base).seconds / 86400.0
        return ('<c r="%s" s="%d"><v>%r</v></c>' % (ref, style, serial))
    return ('<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">'
            '%s</t></is></c>' % (ref, style, _esc(str(value))))


def _sheet_xml(sheet, styles, theme, has_drawing):
    cols = sheet["columns"]
    rows = sheet.get("rows") or []
    title = sheet.get("title") or ""
    subtitle = sheet.get("subtitle") or ""
    n = len(cols)
    last = col_letter(n)
    header_row = 3 if title else 1
    if title and not subtitle:
        header_row = 2
    first_data = header_row + 1
    last_data = first_data + len(rows) - 1
    summary = sheet.get("summary") or []
    summary_row = last_data + 1 if summary else None

    s_title = styles.xf(font=dict(size=16, bold=True, color="FFFFFF"),
                        fill=theme["main"], align=("left", "center", False),
                        border=0)
    s_sub = styles.xf(font=dict(size=10, color="6B7280"),
                      align=("left", "center", False), border=0)
    s_head = styles.xf(font=dict(size=11, bold=True, color="FFFFFF"),
                       fill=theme["dark"],
                       align=("center", "center", True))
    s_sum = styles.xf(font=dict(size=11, bold=True, color=theme["dark"]),
                      fill=theme["light"], align=("right", "center", False))
    s_note = styles.xf(font=dict(size=9, color="9CA3AF"),
                       align=("left", "center", True), border=0)

    cell_styles = sheet.get("cell_styles") or {}

    def styled(abs_row, col_idx, base_font, base_fill, fmt, base_align):
        st = cell_styles.get("%d:%d" % (abs_row, col_idx))
        if not st:
            return None
        font = dict(base_font)
        if st.get("bold"):
            font["bold"] = True
        color = str(st.get("color") or "").lstrip("#").upper()
        if len(color) == 6 and all(c in "0123456789ABCDEF"
                                   for c in color):
            font["color"] = color
        fill = str(st.get("fill") or "").lstrip("#").upper()
        if not (len(fill) == 6 and all(c in "0123456789ABCDEF"
                                       for c in fill)):
            fill = base_fill
        align = base_align
        if st.get("align") in ("left", "center", "right"):
            align = (st["align"], "center", False)
        return styles.xf(font=font, fill=fill, fmt=fmt, align=align)

    def data_style(col, alt):
        fmt = _FMT.get(col.get("type"))
        numeric = col.get("type") in ("money", "money0", "number",
                                      "int", "percent")
        align = ("right" if numeric else
                 "center" if col.get("type") in ("date", "center")
                 else "left", "center", False)
        return styles.xf(fill=theme["alt"] if alt else "FFFFFF",
                         fmt=fmt, align=align)

    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="http://schemas.openxmlformats.org/'
           'spreadsheetml/2006/main" xmlns:r="http://schemas.'
           'openxmlformats.org/officeDocument/2006/relationships">']
    out.append('<sheetPr><tabColor rgb="FF%s"/>'
               '<pageSetUpPr fitToPage="1"/></sheetPr>' % theme["main"])
    out.append('<dimension ref="A1:%s%d"/>'
               % (last, (summary_row or last_data) + 2))
    out.append('<sheetViews><sheetView workbookViewId="0" '
               'showGridLines="0"><pane ySplit="%d" topLeftCell="A%d" '
               'activePane="bottomLeft" state="frozen"/>'
               '<selection pane="bottomLeft" activeCell="A%d" '
               'sqref="A%d"/></sheetView></sheetViews>'
               % (header_row, first_data, first_data, first_data))
    out.append('<sheetFormatPr defaultRowHeight="18"/>')
    out.append("<cols>" + "".join(
        '<col min="%d" max="%d" width="%s" customWidth="1"/>'
        % (i + 1, i + 1, col.get("width") or 16)
        for i, col in enumerate(cols)) + "</cols>")
    out.append("<sheetData>")

    if title:
        out.append('<row r="1" ht="30" customHeight="1">%s</row>'
                   % _cell_xml("A1", title,
                               styled(1, 0, dict(size=16, bold=True,
                                                 color="FFFFFF"),
                                      theme["main"], None,
                                      ("left", "center", False))
                               or s_title))
        if subtitle:
            out.append('<row r="2" ht="18" customHeight="1">%s</row>'
                       % _cell_xml("A2", subtitle, s_sub))
    out.append('<row r="%d" ht="24" customHeight="1">%s</row>' % (
        header_row,
        "".join(_cell_xml("%s%d" % (col_letter(i + 1), header_row),
                          col["name"],
                          styled(header_row, i,
                                 dict(size=11, bold=True, color="FFFFFF"),
                                 theme["dark"], None,
                                 ("center", "center", True)) or s_head)
                for i, col in enumerate(cols))))
    for r, row in enumerate(rows):
        rr = first_data + r
        cells = []
        for i, col in enumerate(cols):
            value = row[i] if i < len(row) else None
            fmt = _FMT.get(col.get("type"))
            numeric = col.get("type") in ("money", "money0", "number",
                                          "int", "percent")
            align = ("right" if numeric else
                     "center" if col.get("type") in ("date", "center")
                     else "left", "center", False)
            cells.append(_cell_xml(
                "%s%d" % (col_letter(i + 1), rr), value,
                styled(rr, i, dict(size=11),
                       theme["alt"] if r % 2 == 1 else "FFFFFF",
                       fmt, align) or data_style(col, r % 2 == 1)))
        out.append('<row r="%d" ht="19" customHeight="1">%s</row>'
                   % (rr, "".join(cells)))
    if summary:
        cells = []
        for i, col in enumerate(cols):
            value = summary[i] if i < len(summary) else None
            fmt = _FMT.get(col.get("type"))
            style = styles.xf(
                font=dict(size=11, bold=True, color=theme["dark"]),
                fill=theme["light"], fmt=fmt,
                align=("right" if i else "left", "center", False))
            cells.append(_cell_xml(
                "%s%d" % (col_letter(i + 1), summary_row), value,
                styled(summary_row, i,
                       dict(size=11, bold=True, color=theme["dark"]),
                       theme["light"], fmt,
                       ("right" if i else "left", "center", False))
                or style))
        out.append('<row r="%d" ht="22" customHeight="1">%s</row>'
                   % (summary_row, "".join(cells)))
    note = sheet.get("note") or ""
    if note:
        nr = (summary_row or last_data) + 2
        out.append('<row r="%d">%s</row>' % (nr, _cell_xml(
            "A%d" % nr, note, s_note)))
    out.append("</sheetData>")

    if rows:
        out.append('<autoFilter ref="A%d:%s%d"/>'
                   % (header_row, last, last_data))
    merges = []
    if title and n > 1:
        merges.append("A1:%s1" % last)
        if subtitle:
            merges.append("A2:%s2" % last)
    if note and n > 1:
        nr = (summary_row or last_data) + 2
        merges.append("A%d:%s%d" % (nr, last, nr))
    if merges:
        out.append('<mergeCells count="%d">%s</mergeCells>' % (
            len(merges),
            "".join('<mergeCell ref="%s"/>' % m for m in merges)))

    # colour-scale conditional formatting on numeric columns
    if sheet.get("color_scale") and len(rows) >= 3:
        chart_vals = (sheet.get("chart") or {}).get("values") or []
        numeric = [i for i, c in enumerate(cols)
                   if c.get("type") in ("money", "number", "int", "percent")]
        pick = [chart_vals[0]] if chart_vals and chart_vals[0] in numeric \
            else numeric[:1]
        for i in pick:
            col = cols[i]
            if True:
                letter = col_letter(i + 1)
                out.append(
                    '<conditionalFormatting sqref="%s%d:%s%d">'
                    '<cfRule type="colorScale" priority="%d">'
                    '<colorScale><cfvo type="min"/>'
                    '<cfvo type="percentile" val="50"/>'
                    '<cfvo type="max"/>'
                    '<color rgb="FFF8696B"/><color rgb="FFFFEB84"/>'
                    '<color rgb="FF63BE7B"/></colorScale></cfRule>'
                    '</conditionalFormatting>'
                    % (letter, first_data, letter, last_data, i + 1))

    validations = sheet.get("validations") or {}
    if validations and rows:
        dvs = []
        for col_name, options in validations.items():
            idx = [c["name"] for c in cols].index(col_name) \
                if col_name in [c["name"] for c in cols] else None
            if idx is None:
                continue
            letter = col_letter(idx + 1)
            formula = '"' + ",".join(str(o).replace('"', "'")
                                     for o in options) + '"'
            dvs.append(
                '<dataValidation type="list" allowBlank="1" '
                'showDropDown="0" showErrorMessage="1" '
                'errorTitle="请选择" error="请从下拉列表中选择" '
                'sqref="%s%d:%s%d"><formula1>%s</formula1>'
                '</dataValidation>'
                % (letter, first_data, letter, last_data,
                   _esc(formula)))
        if dvs:
            out.append('<dataValidations count="%d">%s</dataValidations>'
                       % (len(dvs), "".join(dvs)))

    out.append('<pageSetup orientation="%s" paperSize="9" '
               'fitToWidth="1" fitToHeight="0"/>'
               % ("landscape" if n > 7 else "portrait"))
    out.append('<pageMargins left="0.4" right="0.4" top="0.5" '
               'bottom="0.5" header="0.3" footer="0.3"/>')
    out.append('<printOptions horizontalCentered="1"/>')
    out.append('<headerFooter><oddFooter><C>&amp;P / &amp;N</C>'
               '</oddFooter></headerFooter>')
    if has_drawing:
        out.append('<drawing r:id="rId1"/>')
    out.append("</worksheet>")
    layout = {"header_row": header_row, "first_data": first_data,
              "last_data": last_data}
    return "".join(out), layout


def _chart_xml(sheet, layout):
    chart = sheet.get("chart") or {}
    cols = sheet["columns"]
    rows = sheet.get("rows") or []
    name = sheet["name"]
    cat_idx = chart.get("category", 0)
    val_idxs = chart.get("values") or []
    kind = chart.get("type", "bar")
    cats = []
    for row in rows:
        v = row[cat_idx] if cat_idx < len(row) else ""
        if isinstance(v, dict):
            v = v.get("v", "")
        cats.append(str(v))

    def num_cache(values):
        pts = "".join('<c:pt idx="%d"><c:v>%r</c:v></c:pt>'
                      % (i, float(v)) for i, v in enumerate(values))
        return ('<c:numCache><c:formatCode>General</c:formatCode>'
                '<c:ptCount val="%d"/>%s</c:numCache>'
                % (len(values), pts))

    def str_cache(values):
        pts = "".join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>'
                      % (i, _esc(v)) for i, v in enumerate(values))
        return ('<c:strCache><c:ptCount val="%d"/>%s</c:strCache>'
                % (len(values), pts))

    def ref(col_idx, r1, r2):
        letter = col_letter(col_idx + 1)
        return "'%s'!$%s$%d:$%s$%d" % (name.replace("'", "''"),
                                        letter, r1, letter, r2)

    series = ""
    for s, vi in enumerate(val_idxs):
        values = []
        for row in rows:
            v = row[vi] if vi < len(row) else 0
            if isinstance(v, dict):
                v = v.get("v", 0)
            try:
                values.append(float(v or 0))
            except (TypeError, ValueError):
                values.append(0.0)
        color = PALETTE[s % len(PALETTE)] if kind != "pie" else None
        fill = ""
        if color:
            fill = ('<c:spPr><a:solidFill><a:srgbClr val="%s"/>'
                    '</a:solidFill><a:ln><a:solidFill>'
                    '<a:srgbClr val="%s"/></a:solidFill></a:ln></c:spPr>'
                    % (color, color))
        dpts = ""
        if kind == "pie":
            dpts = "".join(
                '<c:dPt><c:idx val="%d"/><c:spPr><a:solidFill>'
                '<a:srgbClr val="%s"/></a:solidFill></c:spPr></c:dPt>'
                % (i, PALETTE[i % len(PALETTE)])
                for i in range(len(rows)))
        series += (
            '<c:ser><c:idx val="%d"/><c:order val="%d"/>'
            '<c:tx><c:strRef><c:f>%s</c:f>%s</c:strRef></c:tx>%s%s'
            '<c:cat><c:strRef><c:f>%s</c:f>%s</c:strRef></c:cat>'
            '<c:val><c:numRef><c:f>%s</c:f>%s</c:numRef></c:val>'
            '%s</c:ser>'
            % (s, s,
               _esc(ref(vi, layout["header_row"], layout["header_row"])),
               str_cache([cols[vi]["name"]]), fill, dpts,
               _esc(ref(cat_idx, layout["first_data"],
                        layout["last_data"])),
               str_cache(cats),
               _esc(ref(vi, layout["first_data"], layout["last_data"])),
               num_cache(values),
               '<c:smooth val="0"/>' if kind == "line" else ""))
    title = chart.get("title") or sheet.get("title") or "图表"
    title_xml = (
        '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>'
        '<a:pPr><a:defRPr sz="1300" b="1"/></a:pPr><a:r>'
        '<a:rPr lang="zh-CN"/><a:t>%s</a:t></a:r></a:p></c:rich>'
        '</c:tx><c:overlay val="0"/></c:title>' % _esc(title))
    if kind == "pie":
        body = ('<c:pieChart><c:varyColors val="1"/>%s'
                '<c:firstSliceAng val="0"/></c:pieChart>' % series)
        axes = ""
        legend = ('<c:legend><c:legendPos val="r"/>'
                  '<c:overlay val="0"/></c:legend>')
    else:
        tag = "lineChart" if kind == "line" else "barChart"
        extra = ('<c:grouping val="standard"/>'
                 if kind == "line" else
                 '<c:barDir val="col"/><c:grouping val="clustered"/>'
                 '<c:gapWidth val="80"/>')
        marker = ""
        body = ('<c:%s>%s<c:varyColors val="0"/>%s'
                '<c:axId val="100"/><c:axId val="200"/></c:%s>'
                % (tag, extra, series, tag))
        axes = ('<c:catAx><c:axId val="100"/><c:scaling>'
                '<c:orientation val="minMax"/></c:scaling>'
                '<c:delete val="0"/><c:axPos val="b"/>'
                '<c:crossAx val="200"/></c:catAx>'
                '<c:valAx><c:axId val="200"/><c:scaling>'
                '<c:orientation val="minMax"/></c:scaling>'
                '<c:delete val="0"/><c:axPos val="l"/>'
                '<c:majorGridlines/><c:crossAx val="100"/></c:valAx>')
        legend = ('<c:legend><c:legendPos val="b"/>'
                  '<c:overlay val="0"/></c:legend>'
                  if len(val_idxs) > 1 else "")
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/'
            'drawingml/2006/chart" xmlns:a="http://schemas.'
            'openxmlformats.org/drawingml/2006/main" xmlns:r="http://'
            'schemas.openxmlformats.org/officeDocument/2006/'
            'relationships"><c:chart>%s<c:autoTitleDeleted val="0"/>'
            '<c:plotArea><c:layout/>%s%s</c:plotArea>%s'
            '<c:plotVisOnly val="1"/></c:chart></c:chartSpace>'
            % (title_xml, body, axes, legend))


def _drawing_xml(anchor_col, anchor_row=24):
    letter_col = max(0, anchor_col)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/'
            'drawingml/2006/spreadsheetDrawing" xmlns:a="http://'
            'schemas.openxmlformats.org/drawingml/2006/main">'
            '<xdr:twoCellAnchor><xdr:from><xdr:col>%d</xdr:col>'
            '<xdr:colOff>0</xdr:colOff><xdr:row>%d</xdr:row>'
            '<xdr:rowOff>0</xdr:rowOff></xdr:from>'
            '<xdr:to><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff>'
            '<xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
            '<xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/>'
            '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/>'
            '<a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.openxmlformats.org/'
            'drawingml/2006/chart"><c:chart xmlns:c="http://schemas.'
            'openxmlformats.org/drawingml/2006/chart" xmlns:r="http://'
            'schemas.openxmlformats.org/officeDocument/2006/'
            'relationships" r:id="rId1"/></a:graphicData></a:graphic>'
            '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'
            '</xdr:wsDr>' % (letter_col, anchor_row, letter_col + 9, anchor_row + 20))


def build_xlsx(spec):
    """spec -> bytes of a valid .xlsx file."""
    theme = THEMES.get(spec.get("theme", "blue"), THEMES["blue"])
    sheets = spec["sheets"]
    styles = _Styles(theme)
    # pre-register every style so ids are stable before serialising
    sheet_xmls = []
    chart_xmls = {}
    for i, sheet in enumerate(sheets):
        chart = sheet.get("chart")
        has_chart = bool(chart and chart.get("values")
                         and sheet.get("rows"))
        xml, layout = _sheet_xml(sheet, styles, theme, has_chart)
        sheet_xmls.append(xml)
        if has_chart:
            chart_xmls[i] = _chart_xml(sheet, layout)

    overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/'
        'vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    for i in range(len(sheets)):
        overrides.append(
            '<Override PartName="/xl/worksheets/sheet%d.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.worksheet+xml"/>' % (i + 1))
    for i in chart_xmls:
        overrides.append(
            '<Override PartName="/xl/drawings/drawing%d.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.'
            'drawing+xml"/>' % (i + 1))
        overrides.append(
            '<Override PartName="/xl/charts/chart%d.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.'
            'drawingml.chart+xml"/>' % (i + 1))
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
        'content-types"><Default Extension="rels" ContentType="applicat'
        'ion/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(overrides) + "</Types>")
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.'
        'org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.'
        'org/package/2006/relationships/metadata/core-properties" '
        'Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.'
        'org/officeDocument/2006/relationships/extended-properties" '
        'Target="docProps/app.xml"/></Relationships>')
    wb_sheets = "".join(
        '<sheet name="%s" sheetId="%d" r:id="rId%d"/>'
        % (_a(s["name"][:31]), i + 1, i + 1)
        for i, s in enumerate(sheets))
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main" xmlns:r="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships">'
        '<workbookPr/><bookViews><workbookView xWindow="0" yWindow="0" '
        'windowWidth="18000" windowHeight="10000"/></bookViews>'
        '<sheets>%s</sheets><calcPr calcId="124519" fullCalcOnLoad="1"/>'
        '</workbook>' % wb_sheets)
    wb_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<Relationships xmlns="http://schemas.openxmlformats.org/'
               'package/2006/relationships">']
    for i in range(len(sheets)):
        wb_rels.append(
            '<Relationship Id="rId%d" Type="http://schemas.'
            'openxmlformats.org/officeDocument/2006/relationships/'
            'worksheet" Target="worksheets/sheet%d.xml"/>'
            % (i + 1, i + 1))
    wb_rels.append(
        '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.'
        'org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/></Relationships>' % (len(sheets) + 1))
    now = datetime.datetime.now(datetime.timezone.utc).strftime(
        "%Y-%m-%dT%H:%M:%SZ")
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.'
        'org/package/2006/metadata/core-properties" xmlns:dc="http://'
        'purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/'
        'terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>%s</dc:title><dc:creator>AI Sheet Maker '
        '(MUSE-WM-b8eecdfe-e5e27a19)</dc:creator>'
        '<cp:lastModifiedBy>离雨 / Muse</cp:lastModifiedBy>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
        '</cp:coreProperties>'
        % (_esc(spec.get("title", "表格")), now, now))
    app = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<Properties xmlns="http://schemas.openxmlformats.org/'
           'officeDocument/2006/extended-properties">'
           '<Application>AI Sheet Maker</Application></Properties>')

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("docProps/core.xml", core)
        z.writestr("docProps/app.xml", app)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
        z.writestr("xl/styles.xml", styles.xml())
        for i, xml in enumerate(sheet_xmls):
            z.writestr("xl/worksheets/sheet%d.xml" % (i + 1), xml)
            if i in chart_xmls:
                z.writestr(
                    "xl/worksheets/_rels/sheet%d.xml.rels" % (i + 1),
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.'
                    'org/package/2006/relationships"><Relationship '
                    'Id="rId1" Type="http://schemas.openxmlformats.org/'
                    'officeDocument/2006/relationships/drawing" '
                    'Target="../drawings/drawing%d.xml"/></Relationships>'
                    % (i + 1))
                anchor_row = 3 + len(sheets[i].get("rows") or []) + 4
                z.writestr("xl/drawings/drawing%d.xml" % (i + 1),
                           _drawing_xml(0, anchor_row))
                z.writestr(
                    "xl/drawings/_rels/drawing%d.xml.rels" % (i + 1),
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.'
                    'org/package/2006/relationships"><Relationship '
                    'Id="rId1" Type="http://schemas.openxmlformats.org/'
                    'officeDocument/2006/relationships/chart" '
                    'Target="../charts/chart%d.xml"/></Relationships>'
                    % (i + 1))
                z.writestr("xl/charts/chart%d.xml" % (i + 1),
                           chart_xmls[i])
    return buf.getvalue()
