"""Рендерер DocModel -> Office HTML и парсер HTML -> XLSX (openpyxl).

Используется в режиме «DOCX -> HTML -> Excel»:
  - на Windows с MS Office Word/Excel выполняют нативную цепочку;
  - без MS Office (Linux/macOS или Windows без Office) этот модуль
    выполняет полностью автономную конвертацию DocModel -> HTML -> .xlsx
    без новых зависимостей (только стандартный html.parser + openpyxl).
"""

from __future__ import annotations

import html
import re
from html.parser import HTMLParser
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .model import (
    BorderSide,
    CellBorders,
    DocModel,
    Paragraph,
    Run,
    Table,
    TableCell,
)
from .xlsx_writer import (
    _DEFAULT_COL_WIDTH_PT,
    _DEFAULT_FONT_NAME,
    _DEFAULT_FONT_SIZE,
    _FORMULA_PREFIXES,
    _MAX_ROW_HEIGHT_PT,
    _MIN_ROW_HEIGHT_PT,
    _SAFE_LINK_PREFIXES,
    _clean_hex,
    _dominant_run,
    _eff_font_name,
    _estimate_row_height_pt,
    _extract_runs,
    _flatten_paragraphs,
    _parse_numeric,
    _pt_to_xl_width,
    _sanitize_sheet_title,
    _split_paragraph_cells,
    _table_grid_info,
)

# --------------------------------------------------------------------------
# 1. DocModel -> Office HTML (совместимый с Microsoft Excel)
# --------------------------------------------------------------------------

_CSS_BORDER_STYLE = {
    "single": "solid",
    "thin": "solid",
    "medium": "solid",
    "thick": "solid",
    "hairline": "solid",
    "double": "double",
    "dashed": "dashed",
    "dotted": "dotted",
    "dashdot": "dashed",
    "dashdotdot": "dotted",
    "none": "none",
    "nil": "none",
}

_NAMED_COLORS = {
    "black": "000000",
    "white": "FFFFFF",
    "red": "FF0000",
    "green": "008000",
    "blue": "0000FF",
    "yellow": "FFFF00",
    "gray": "808080",
    "grey": "808080",
    "silver": "C0C0C0",
    "maroon": "800000",
    "navy": "000080",
    "teal": "008080",
    "purple": "800080",
    "aqua": "00FFFF",
    "fuchsia": "FF00FF",
    "lime": "00FF00",
    "olive": "808000",
    "orange": "FFA500",
    "windowtext": "000000",
}

_RGB_RE = re.compile(r"rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", re.IGNORECASE)
_NUM_UNIT_RE = re.compile(r"([\d.]+)\s*(pt|px|in|cm|mm|em|%|)", re.IGNORECASE)


def _css_border(side: BorderSide | None, prop: str) -> str | None:
    if side is None:
        return None
    st = _CSS_BORDER_STYLE.get((side.style or "").lower(), "solid")
    if st == "none":
        return f"{prop}:none"
    sz = max(0.5, side.size_pt or 0.5)
    color = _clean_hex(side.color_hex) or "000000"
    return f"{prop}:{sz:.1f}pt {st} #{color}"


def _resolve_html_borders_css(
    table: Table,
    cell: TableCell,
    r_idx: int,
    c_start: int,
    c_end: int,
    row_count: int,
    col_count: int,
) -> list[str]:
    tb: CellBorders | None = table.borders
    cb: CellBorders | None = cell.borders
    top = cb.top if (cb and cb.top is not None) else (
        tb.top if (tb and r_idx == 0) else table.inside_h
    )
    bottom = cb.bottom if (cb and cb.bottom is not None) else (
        tb.bottom if (tb and r_idx == row_count - 1) else table.inside_h
    )
    left = cb.left if (cb and cb.left is not None) else (
        tb.left if (tb and c_start == 0) else table.inside_v
    )
    right = cb.right if (cb and cb.right is not None) else (
        tb.right if (tb and c_end == col_count - 1) else table.inside_v
    )
    out: list[str] = []
    for side, prop in (
        (top, "border-top"),
        (bottom, "border-bottom"),
        (left, "border-left"),
        (right, "border-right"),
    ):
        decl = _css_border(side, prop)
        if decl:
            out.append(decl)
    return out


def _format_run_html(r: Run) -> str:
    txt = html.escape(r.text).replace("\n", "<br/>").replace("\t", "&#160;&#160;&#160;&#160;")
    if not txt:
        return ""
    styles: list[str] = []
    fname = _eff_font_name(r).replace("'", "")
    if fname:
        styles.append(f"font-family:'{html.escape(fname)}',sans-serif")
    if r.font_size_pt:
        styles.append(f"font-size:{r.font_size_pt:.1f}pt")
    color = _clean_hex(r.color_hex)
    if color:
        styles.append(f"color:#{color}")
    hl = _clean_hex(r.highlight_hex)
    if hl:
        styles.append(f"background-color:#{hl}")
    if r.bold:
        styles.append("font-weight:bold")
    if r.italic:
        styles.append("font-style:italic")
    decos: list[str] = []
    if r.underline:
        decos.append("underline")
    if r.strike:
        decos.append("line-through")
    if decos:
        styles.append(f"text-decoration:{' '.join(decos)}")
    span = f'<span style="{";".join(styles)}">{txt}</span>' if styles else txt
    if r.hyperlink_url and r.hyperlink_url.strip().lower().startswith(_SAFE_LINK_PREFIXES):
        href = html.escape(r.hyperlink_url.strip(), quote=True)
        return f'<a href="{href}">{span}</a>'
    return span


def _render_table_html(table: Table) -> str:
    if not table.rows:
        return ""
    col_count, widths = _table_grid_info(table)
    row_count = len(table.rows)
    total_w = sum(widths)

    parts = [
        f'<table style="border-collapse:collapse;table-layout:fixed;width:{total_w:.1f}pt;">',
        "<colgroup>",
    ]
    for w in widths:
        parts.append(f'<col style="width:{max(12.0, w):.1f}pt;"/>')
    parts.append("</colgroup>")

    # Подсчёт rowspan для вертикальных объединений
    owner_at: dict[tuple[int, int], tuple[int, int]] = {}
    rowspans: dict[tuple[int, int], int] = {}
    for r_idx, row in enumerate(table.rows):
        c_idx = max(0, row.grid_before)
        for cell in row.cells:
            span = max(1, cell.col_span)
            if cell.is_merge_continuation:
                owner = owner_at.get((r_idx - 1, c_idx))
                if owner is not None:
                    rowspans[owner] = max(rowspans.get(owner, 1), r_idx - owner[0] + 1)
                    for cc in range(c_idx, c_idx + span):
                        owner_at[(r_idx, cc)] = owner
                    c_idx += span
                    continue
            owner = (r_idx, c_idx)
            rowspans[owner] = 1
            for cc in range(c_idx, c_idx + span):
                owner_at[(r_idx, cc)] = owner
            c_idx += span

    for r_idx, row in enumerate(table.rows):
        tr_style = f' style="height:{row.height_pt:.1f}pt;"' if (row.height_pt or 0) > 0 else ""
        parts.append(f"<tr{tr_style}>")
        if row.grid_before > 0:
            parts.append(f'<td colspan="{row.grid_before}" style="border:none;"></td>')
        c_idx = max(0, row.grid_before)
        for cell in row.cells:
            span = max(1, cell.col_span)
            if cell.is_merge_continuation and owner_at.get((r_idx - 1, c_idx)) is not None:
                c_idx += span
                continue
            rs = rowspans.get((r_idx, c_idx), 1)
            paras = _flatten_paragraphs(cell.blocks)
            text, runs, _ = _extract_runs(paras)
            dom = _dominant_run(runs)

            styles: list[str] = []
            w_span = sum(widths[c_idx : c_idx + span])
            styles.append(f"width:{max(12.0, w_span):.1f}pt")
            fill = _clean_hex(cell.shading_hex) or _clean_hex(table.default_shading_hex)
            if fill:
                styles.append(f"background-color:#{fill}")
            fname = _eff_font_name(dom).replace("'", "")
            styles.append(f"font-family:'{html.escape(fname)}',sans-serif")
            styles.append(f"font-size:{(dom.font_size_pt or _DEFAULT_FONT_SIZE):.1f}pt")
            if dom.bold:
                styles.append("font-weight:bold")
            if dom.italic:
                styles.append("font-style:italic")
            color = _clean_hex(dom.color_hex)
            if color:
                styles.append(f"color:#{color}")
            first_p = next(
                (p for p in paras if p.items), paras[0] if paras else None
            )
            h_align = first_p.alignment if first_p else "left"
            v_align = cell.v_align or "middle"
            if v_align == "center":
                v_align = "middle"
            styles.append(f"text-align:{h_align}")
            styles.append(f"vertical-align:{v_align}")
            styles.append("white-space:normal")
            styles.extend(
                _resolve_html_borders_css(
                    table, cell, r_idx, c_idx, c_idx + span - 1, row_count, col_count
                )
            )
            # Явно помечаем коды/ведущие нули как текст для Excel
            if text.strip() and text.strip()[0] in _FORMULA_PREFIXES:
                styles.append("mso-number-format:'\\@'")
            elif (
                len(text.strip()) > 1
                and text.strip().isdigit()
                and text.strip().startswith("0")
            ):
                styles.append("mso-number-format:'\\@'")

            attrs = []
            if span > 1:
                attrs.append(f'colspan="{span}"')
            if rs > 1:
                attrs.append(f'rowspan="{rs}"')
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            inner = "".join(_format_run_html(r) for r in runs)
            parts.append(f'<td{attr_str} style="{";".join(styles)};">{inner}</td>')
            c_idx += span
        if row.grid_after > 0:
            parts.append(f'<td colspan="{row.grid_after}" style="border:none;"></td>')
        parts.append("</tr>")
    parts.append("</table>")
    return "\n".join(parts)


def _render_paragraph_html(para: Paragraph) -> str:
    segs, was_split = _split_paragraph_cells(para)
    if was_split and len(segs) >= 2:
        cells = []
        for seg_runs in segs:
            inner = "".join(_format_run_html(r) for r in seg_runs)
            cells.append(f'<td style="border:none;vertical-align:middle;">{inner}</td>')
        return (
            '<table style="border-collapse:collapse;width:100%;"><tr>'
            + "".join(cells)
            + "</tr></table>"
        )
    _, runs, _ = _extract_runs([para])
    inner = "".join(_format_run_html(r) for r in runs)
    if not inner.strip():
        return ""
    styles = [f"text-align:{para.alignment}"]
    if para.indent_left_pt > 0:
        styles.append(f"margin-left:{para.indent_left_pt:.1f}pt")
    return f'<p style="{";".join(styles)};">{inner}</p>'


def render(model: DocModel, dst: Path) -> None:
    """Сохраняет `DocModel` в Office-совместимый HTML-файл `dst`."""
    title = html.escape(model.title or "Документ")
    body_parts: list[str] = []
    for sec in model.sections:
        for block in sec.blocks:
            if isinstance(block, Table):
                h = _render_table_html(block)
                if h:
                    body_parts.append(h)
            elif isinstance(block, Paragraph):
                h = _render_paragraph_html(block)
                if h:
                    body_parts.append(h)

    doc_html = (
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel" '
        'xmlns="http://www.w3.org/TR/REC-html40">\n'
        "<head>\n"
        '<meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>\n'
        f"<title>{title}</title>\n"
        "<!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets>"
        f"<x:ExcelWorksheet><x:Name>{title[:31]}</x:Name>"
        "<x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions>"
        "</x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook></xml><![endif]-->\n"
        "</head>\n"
        "<body>\n"
        + "\n".join(body_parts)
        + "\n</body>\n</html>\n"
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(doc_html, encoding="utf-8")


# --------------------------------------------------------------------------
# 2. HTML -> XLSX (stdlib html.parser + openpyxl, автономный fallback)
# --------------------------------------------------------------------------


def _parse_css_decls(style: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for chunk in (style or "").split(";"):
        if ":" not in chunk:
            continue
        k, v = chunk.split(":", 1)
        key = k.strip().lower()
        if key:
            out[key] = v.strip()
    return out


def _css_len_to_pt(raw: str | None) -> float | None:
    if not raw:
        return None
    m = _NUM_UNIT_RE.search(raw.strip())
    if not m:
        return None
    try:
        val = float(m.group(1))
    except ValueError:
        return None
    unit = (m.group(2) or "px").lower()
    if unit == "pt":
        return val
    if unit == "px" or unit == "":
        return val * 0.75
    if unit == "in":
        return val * 72.0
    if unit == "cm":
        return val * 28.346
    if unit == "mm":
        return val * 2.8346
    if unit == "em":
        return val * 11.0
    return None


def _css_color_to_hex(raw: str | None) -> str | None:
    if not raw:
        return None
    val = raw.strip().lower()
    if val in ("none", "transparent", "inherit", "initial", "auto", ""):
        return None
    if val in _NAMED_COLORS:
        return _NAMED_COLORS[val]
    if val.startswith("#"):
        h = val[1:]
        if len(h) == 3:
            h = "".join(ch * 2 for ch in h)
        return _clean_hex(h)
    m = _RGB_RE.match(val)
    if m:
        r, g, b = (max(0, min(255, int(m.group(i)))) for i in (1, 2, 3))
        return f"{r:02X}{g:02X}{b:02X}"
    return _clean_hex(val)


def _css_border_to_side(raw: str | None) -> Side:
    if not raw:
        return Side()
    low = raw.strip().lower()
    if "none" in low or "hidden" in low:
        return Side()
    parts = low.split()
    size_pt = 0.5
    style = "thin"
    color_hex = "000000"
    for p in parts:
        if p == "double":
            style = "double"
        elif p == "dashed":
            style = "dashed"
        elif p == "dotted":
            style = "dotted"
        elif _NUM_UNIT_RE.fullmatch(p):
            parsed = _css_len_to_pt(p)
            if parsed is not None:
                size_pt = parsed
        else:
            c = _css_color_to_hex(p)
            if c:
                color_hex = c
    if style == "thin":
        if size_pt >= 2.25:
            style = "thick"
        elif size_pt >= 1.25:
            style = "medium"
    return Side(style=style, color=Color(rgb=f"FF{color_hex}"))


def _parse_font_family(raw: str | None) -> str:
    if not raw:
        return _DEFAULT_FONT_NAME
    first = raw.split(",", 1)[0].strip().strip("'\"")
    return first or _DEFAULT_FONT_NAME


class _HtmlTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.blocks: list[tuple[str, object]] = []
        self._in_table = 0
        self._cur_table: dict | None = None
        self._cur_row: dict | None = None
        self._cur_cell: dict | None = None
        self._cur_para: dict | None = None
        self._style_stack: list[dict[str, str]] = []
        self._in_style_or_head = 0

    def _merged_style(self) -> dict[str, str]:
        out: dict[str, str] = {}
        for d in self._style_stack:
            out.update(d)
        return out

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        ad = {k.lower(): (v or "") for k, v in attrs}
        css = _parse_css_decls(ad.get("style", ""))
        if t in ("head", "style", "script", "title"):
            self._in_style_or_head += 1
            return
        if self._in_style_or_head:
            return

        if t in ("b", "strong"):
            css.setdefault("font-weight", "bold")
        elif t in ("i", "em"):
            css.setdefault("font-style", "italic")
        elif t == "u":
            css.setdefault("text-decoration", "underline")
        elif t in ("s", "strike", "del"):
            css.setdefault("text-decoration", "line-through")
        self._style_stack.append(css)

        if t == "table":
            self._in_table += 1
            if self._in_table == 1:
                self._cur_table = {"col_widths": [], "rows": []}
            return
        if self._in_table == 1 and self._cur_table is not None:
            if t == "col":
                w = _css_len_to_pt(css.get("width") or ad.get("width"))
                self._cur_table["col_widths"].append(w or _DEFAULT_COL_WIDTH_PT)
            elif t == "tr":
                h = _css_len_to_pt(css.get("height") or ad.get("height"))
                self._cur_row = {"height_pt": h, "cells": []}
            elif t in ("td", "th") and self._cur_row is not None:
                try:
                    cs = max(1, int(ad.get("colspan") or 1))
                except ValueError:
                    cs = 1
                try:
                    rs = max(1, int(ad.get("rowspan") or 1))
                except ValueError:
                    rs = 1
                w = _css_len_to_pt(css.get("width") or ad.get("width"))
                cell_style = dict(css)
                if t == "th":
                    cell_style.setdefault("font-weight", "bold")
                self._cur_cell = {
                    "colspan": cs,
                    "rowspan": rs,
                    "width_pt": w,
                    "style": cell_style,
                    "text_parts": [],
                    "text_styles": [],
                }
            elif t == "br" and self._cur_cell is not None:
                self._cur_cell["text_parts"].append("\n")
                self._cur_cell["text_styles"].append(self._merged_style())
            return

        if t in ("p", "h1", "h2", "h3", "h4", "div") and self._in_table == 0:
            p_css = dict(css)
            if t in ("h1", "h2", "h3"):
                p_css.setdefault("font-weight", "bold")
            self._cur_para = {"style": p_css, "parts": [], "styles": []}
        elif t == "br" and self._cur_para is not None:
            self._cur_para["parts"].append("\n")
            self._cur_para["styles"].append(self._merged_style())

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("head", "style", "script", "title"):
            self._in_style_or_head = max(0, self._in_style_or_head - 1)
            return
        if self._in_style_or_head:
            return
        if t == "table":
            if self._in_table == 1 and self._cur_table is not None:
                self.blocks.append(("table", self._cur_table))
                self._cur_table = None
            self._in_table = max(0, self._in_table - 1)
        elif t in ("td", "th") and self._in_table == 1 and self._cur_cell is not None:
            if self._cur_row is not None:
                self._cur_row["cells"].append(self._cur_cell)
            self._cur_cell = None
        elif t == "tr" and self._in_table == 1 and self._cur_row is not None:
            if self._cur_table is not None and self._cur_row["cells"]:
                self._cur_table["rows"].append(self._cur_row)
            self._cur_row = None
        elif t in ("p", "h1", "h2", "h3", "h4", "div") and self._cur_para is not None:
            txt = "".join(self._cur_para["parts"]).strip()
            if txt:
                self.blocks.append(("para", self._cur_para))
            self._cur_para = None
        if self._style_stack:
            self._style_stack.pop()

    def handle_data(self, data: str) -> None:
        if self._in_style_or_head:
            return
        st = self._merged_style()
        if self._cur_cell is not None:
            self._cur_cell["text_parts"].append(data)
            self._cur_cell["text_styles"].append(st)
        elif self._cur_para is not None:
            self._cur_para["parts"].append(data)
            self._cur_para["styles"].append(st)


def _html_style_to_font(css: dict[str, str]) -> Font:
    name = _parse_font_family(css.get("font-family"))
    size = _css_len_to_pt(css.get("font-size")) or _DEFAULT_FONT_SIZE
    fw = (css.get("font-weight") or "").lower()
    bold = fw in ("bold", "bolder", "600", "700", "800", "900")
    italic = (css.get("font-style") or "").lower() in ("italic", "oblique")
    td = (css.get("text-decoration") or "").lower()
    underline = "single" if "underline" in td else None
    strike = "line-through" in td
    color_hex = _css_color_to_hex(css.get("color"))
    return Font(
        name=name,
        size=round(size, 1),
        bold=bold,
        italic=italic,
        underline=underline,
        strike=strike,
        color=Color(rgb=f"FF{color_hex}") if color_hex else None,
    )


def _html_style_to_border(css: dict[str, str]) -> Border:
    all_b = _css_border_to_side(css.get("border"))
    top = _css_border_to_side(css.get("border-top")) if "border-top" in css else all_b
    bottom = _css_border_to_side(css.get("border-bottom")) if "border-bottom" in css else all_b
    left = _css_border_to_side(css.get("border-left")) if "border-left" in css else all_b
    right = _css_border_to_side(css.get("border-right")) if "border-right" in css else all_b
    return Border(top=top, bottom=bottom, left=left, right=right)


def html_to_xlsx(
    html_path: Path,
    dst_xlsx: Path,
    *,
    sheet_title: str = "Документ",
) -> None:
    """Преобразует HTML (от Word или html_writer) в стилизованный .xlsx через openpyxl."""
    raw = html_path.read_text(encoding="utf-8", errors="replace")
    parser = _HtmlTableParser()
    parser.feed(raw)

    wb = Workbook()
    ws = wb.active
    ws.title = _sanitize_sheet_title(sheet_title, set(), fallback="Документ")
    ws.sheet_format.defaultRowHeight = _MIN_ROW_HEIGHT_PT

    row_cursor = 1
    col_widths_pt: dict[int, float] = {}
    max_cols = 1

    for kind, data in parser.blocks:
        if kind == "table":
            tbl = data
            occupied: set[tuple[int, int]] = set()
            if row_cursor > 1:
                row_cursor += 1
            for r_off, row in enumerate(tbl["rows"]):
                xl_r = row_cursor + r_off
                xl_c = 1
                est_h = row["height_pt"] or _MIN_ROW_HEIGHT_PT
                for cell in row["cells"]:
                    while (xl_r, xl_c) in occupied:
                        xl_c += 1
                    cs = cell["colspan"]
                    rs = cell["rowspan"]
                    max_cols = max(max_cols, xl_c + cs - 1)
                    for rr in range(xl_r, xl_r + rs):
                        for cc in range(xl_c, xl_c + cs):
                            occupied.add((rr, cc))
                    if cell["width_pt"] and cs == 1:
                        col_widths_pt[xl_c] = max(col_widths_pt.get(xl_c, 0.0), cell["width_pt"])

                    css = dict(cell["style"])
                    for st in cell["text_styles"]:
                        for k in ("font-family", "font-size", "font-weight", "font-style", "color"):
                            if k in st and k not in css:
                                css[k] = st[k]

                    text = "".join(cell["text_parts"]).replace("\t", "    ").strip()
                    xl_cell = ws.cell(row=xl_r, column=xl_c)
                    num_val, num_fmt = _parse_numeric(text)
                    if num_val is not None:
                        xl_cell.value = num_val
                        if num_fmt:
                            xl_cell.number_format = num_fmt
                    elif text and text[0] in _FORMULA_PREFIXES:
                        xl_cell.value = text
                        xl_cell.data_type = "s"
                        xl_cell.number_format = "@"
                    else:
                        xl_cell.value = text

                    font = _html_style_to_font(css)
                    xl_cell.font = font
                    h_align = (css.get("text-align") or "left").lower()
                    if h_align not in ("left", "center", "right", "justify"):
                        h_align = "left"
                    v_raw = (css.get("vertical-align") or "middle").lower()
                    v_align = "center" if v_raw in ("middle", "center") else (
                        "top" if v_raw == "top" else "bottom"
                    )
                    xl_cell.alignment = Alignment(
                        horizontal=h_align, vertical=v_align, wrap_text=True
                    )

                    bg = _css_color_to_hex(css.get("background-color") or css.get("background"))
                    fill = PatternFill("solid", start_color=bg, end_color=bg) if bg else None
                    border = _html_style_to_border(css)
                    for rr in range(xl_r, xl_r + rs):
                        for cc in range(xl_c, xl_c + cs):
                            target = ws.cell(row=rr, column=cc)
                            if fill is not None:
                                target.fill = fill
                            target.border = border
                    if cs > 1 or rs > 1:
                        ws.merge_cells(
                            start_row=xl_r,
                            start_column=xl_c,
                            end_row=xl_r + rs - 1,
                            end_column=xl_c + cs - 1,
                        )
                    w_pt = cell["width_pt"] or col_widths_pt.get(xl_c, _DEFAULT_COL_WIDTH_PT)
                    est_h = max(
                        est_h,
                        _estimate_row_height_pt(text, w_pt, float(font.size or 11.0)) / rs,
                    )
                    xl_c += cs
                dim = ws.row_dimensions[xl_r]
                dim.height = round(min(_MAX_ROW_HEIGHT_PT, est_h), 1)

            for idx, w in enumerate(tbl["col_widths"], start=1):
                col_widths_pt[idx] = max(col_widths_pt.get(idx, 0.0), w)
            row_cursor += len(tbl["rows"])

        elif kind == "para":
            p = data
            txt = "".join(p["parts"]).replace("\t", "    ").strip()
            if not txt:
                continue
            css = dict(p["style"])
            for st in p["styles"]:
                for k in ("font-family", "font-size", "font-weight", "font-style", "color"):
                    if k in st and k not in css:
                        css[k] = st[k]
            xl_cell = ws.cell(row=row_cursor, column=1)
            xl_cell.value = txt
            font = _html_style_to_font(css)
            xl_cell.font = font
            h_align = (css.get("text-align") or "left").lower()
            if h_align not in ("left", "center", "right", "justify"):
                h_align = "left"
            xl_cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
            dim = ws.row_dimensions[row_cursor]
            dim.height = _estimate_row_height_pt(txt, 480.0, float(font.size or 11.0))
            row_cursor += 1

    for c_idx in range(1, max_cols + 1):
        w_pt = col_widths_pt.get(c_idx, _DEFAULT_COL_WIDTH_PT)
        dim = ws.column_dimensions[get_column_letter(c_idx)]
        dim.width = _pt_to_xl_width(w_pt)

    dst_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dst_xlsx))
