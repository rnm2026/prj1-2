"""Рендерер внутреннего DocModel в настоящий файл Excel (.xlsx) на openpyxl.

Потребляет ту же модель (model.py), что и pdf_writer.py, но сохраняет
исходные имена шрифтов OOXML (original_font_name), строит единую X-сетку
столбцов (в пунктах) для всех таблиц и не допускает слипания ячеек без границ:
  - уважает gridBefore / gridAfter и tblInd;
  - разбивает абзацы и широкие ячейки с табуляцией / 3+ пробелами по столбцам;
  - сохраняет точные ширины столбцов и высоты строк (
    режимы exact / atLeast);
  - сохраняет горизонтальные и вертикальные объединения, границы, заливки,
    шрифты, цвета, выравнивание, гиперссылки, числа и защиту от формул.
"""

from __future__ import annotations

import math
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.worksheet import Worksheet

from .model import (
    Block,
    BorderSide,
    CellBorders,
    DocModel,
    LineBreak,
    PageBreakInline,
    Paragraph,
    Run,
    Table,
    TableCell,
)

# --------------------------------------------------------------------------
# Константы и отображения стилей
# --------------------------------------------------------------------------

_DEFAULT_FONT_NAME = "Calibri"
_DEFAULT_FONT_SIZE = 11.0
_DEFAULT_COL_WIDTH_PT = 72.0
_MIN_COL_WIDTH_XL = 3.0
_MAX_COL_WIDTH_XL = 150.0
_MIN_ROW_HEIGHT_PT = 15.0
_MAX_ROW_HEIGHT_PT = 409.0  # жёсткий предел Excel
_EDGE_SNAP_PT = 4.0

_SAFE_LINK_PREFIXES = ("http://", "https://", "mailto:", "#")
_SHEET_BAD_CHARS = re.compile(r"[\\/*?:\[\]]")
_MULTISPACE_SPLIT_RE = re.compile(r"[ \u00a0]{3,}")

_DOUBLE_STYLES = {"double"}
_DASHED_STYLES = {"dashed", "dashSmallGap", "dashDotStroked"}
_DOTTED_STYLES = {"dotted"}
_DASHDOT_STYLES = {"dashDot", "dotDash"}
_DASHDOTDOT_STYLES = {"dashDotDot", "dotDotDash"}
_NONE_STYLES = {"none", "nil", ""}

_ALIGN_MAP = {
    "left": "left",
    "center": "center",
    "right": "right",
    "justify": "justify",
}
_VALIGN_MAP = {
    "top": "top",
    "center": "center",
    "bottom": "bottom",
}

_NUMBER_RE = re.compile(
    r"^([+-])?(\d+(?:[\s\u00a0\u202f]\d{3})*)(?:([.,])(\d+))?\s*(%)?$"
)
_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")
_HEX6_CHARS = frozenset("0123456789abcdefABCDEF")


# --------------------------------------------------------------------------
# Вспомогательные преобразователи
# --------------------------------------------------------------------------


def _clean_hex(color: str | None) -> str | None:
    if not color:
        return None
    val = color.strip().lstrip("#")
    if len(val) == 6 and all(ch in _HEX6_CHARS for ch in val):
        return val.upper()
    return None


def _eff_font_name(r: Run) -> str:
    """Возвращает исходное имя шрифта OOXML (не подстановку для ReportLab)."""
    return (r.original_font_name or r.font_name or _DEFAULT_FONT_NAME).strip()


def _pt_to_xl_width(width_pt: float) -> float:
    """Переводит ширину столбца из пунктов (pt) в единицы ширины Excel."""
    if width_pt <= 0:
        return _MIN_COL_WIDTH_XL
    # При Calibri 11pt (96 DPI): 1 pt = 4/3 px, 1 символ Excel ≈ 7 px + ~5 px отступ
    px = width_pt * (96.0 / 72.0)
    est = (px + 5.0) / 7.0
    return round(max(_MIN_COL_WIDTH_XL, min(_MAX_COL_WIDTH_XL, est)), 2)


def _sanitize_sheet_title(raw: str, used: set[str], fallback: str = "Лист") -> str:
    cleaned = _SHEET_BAD_CHARS.sub(" ", (raw or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" '")
    if not cleaned:
        cleaned = fallback
    base = cleaned[:31]
    candidate = base
    idx = 2
    while candidate.lower() in used:
        suffix = f" ({idx})"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        idx += 1
    used.add(candidate.lower())
    return candidate


def _map_border_side(side: BorderSide | None) -> Side:
    if side is None:
        return Side()
    st = (side.style or "").lower()
    if st in _NONE_STYLES:
        return Side()
    size_pt = side.size_pt or 0.5
    if st in _DOUBLE_STYLES:
        xl_style = "double"
    elif st in _DOTTED_STYLES:
        xl_style = "dotted"
    elif st in _DASHDOTDOT_STYLES:
        xl_style = "dashDotDot"
    elif st in _DASHDOT_STYLES:
        xl_style = "dashDot"
    elif st in _DASHED_STYLES:
        xl_style = "mediumDashed" if size_pt >= 1.5 else "dashed"
    elif st == "thick" or size_pt >= 2.25:
        xl_style = "thick"
    elif size_pt >= 1.25:
        xl_style = "medium"
    elif size_pt <= 0.25 and st == "hairline":
        xl_style = "hair"
    else:
        xl_style = "thin"
    hex_color = _clean_hex(side.color_hex) or "000000"
    return Side(style=xl_style, color=Color(rgb=f"FF{hex_color}"))


def _resolve_cell_borders(
    table: Table,
    cell: TableCell,
    r_idx: int,
    c_start: int,
    c_end: int,
    row_count: int,
    col_count: int,
) -> Border:
    tb: CellBorders | None = table.borders
    cb: CellBorders | None = cell.borders

    default_top = tb.top if (tb and r_idx == 0) else table.inside_h
    default_bottom = tb.bottom if (tb and r_idx == row_count - 1) else table.inside_h
    default_left = tb.left if (tb and c_start == 0) else table.inside_v
    default_right = tb.right if (tb and c_end == col_count - 1) else table.inside_v

    top = cb.top if (cb and cb.top is not None) else default_top
    bottom = cb.bottom if (cb and cb.bottom is not None) else default_bottom
    left = cb.left if (cb and cb.left is not None) else default_left
    right = cb.right if (cb and cb.right is not None) else default_right

    return Border(
        top=_map_border_side(top),
        bottom=_map_border_side(bottom),
        left=_map_border_side(left),
        right=_map_border_side(right),
    )


def _flatten_paragraphs(blocks: list[Block]) -> list[Paragraph]:
    paras: list[Paragraph] = []
    for block in blocks:
        if isinstance(block, Paragraph):
            paras.append(block)
        elif isinstance(block, Table):
            for row in block.rows:
                row_texts: list[str] = []
                for sub_cell in row.cells:
                    if sub_cell.is_merge_continuation:
                        continue
                    sub_lines = [
                        _paragraph_plain_text(p) for p in _flatten_paragraphs(sub_cell.blocks)
                    ]
                    joined = " ".join(s for s in sub_lines if s.strip())
                    if joined:
                        row_texts.append(joined)
                if row_texts:
                    paras.append(Paragraph(items=[Run(text=" | ".join(row_texts))]))
    return paras


def _paragraph_plain_text(para: Paragraph) -> str:
    parts: list[str] = []
    if para.list_info is not None:
        parts.append(f"{para.list_info.marker_text} ")
    for item in para.items:
        if isinstance(item, Run):
            parts.append(item.text)
        elif isinstance(item, (LineBreak, PageBreakInline)):
            parts.append("\n")
    return "".join(parts)


def _extract_runs(paras: list[Paragraph]) -> tuple[str, list[Run], str | None]:
    flat_runs: list[Run] = []
    first_link: str | None = None
    for p_idx, para in enumerate(paras):
        if p_idx > 0:
            flat_runs.append(Run(text="\n"))
        if para.list_info is not None:
            tpl = next((it for it in para.items if isinstance(it, Run)), None)
            flat_runs.append(
                Run(
                    text=f"{para.list_info.marker_text} ",
                    font_name=tpl.font_name if tpl else _DEFAULT_FONT_NAME,
                    original_font_name=_eff_font_name(tpl) if tpl else _DEFAULT_FONT_NAME,
                    font_size_pt=tpl.font_size_pt if tpl else _DEFAULT_FONT_SIZE,
                    color_hex=tpl.color_hex if tpl else None,
                )
            )
        for item in para.items:
            if isinstance(item, Run):
                if item.text:
                    flat_runs.append(item)
                if first_link is None and item.hyperlink_url:
                    low = item.hyperlink_url.strip().lower()
                    if low.startswith(_SAFE_LINK_PREFIXES):
                        first_link = item.hyperlink_url.strip()
            elif isinstance(item, (LineBreak, PageBreakInline)):
                flat_runs.append(Run(text="\n"))
    text = "".join(r.text for r in flat_runs)
    return text, flat_runs, first_link


def _run_style_key(r: Run) -> tuple:
    return (
        _eff_font_name(r),
        round(r.font_size_pt or _DEFAULT_FONT_SIZE, 1),
        bool(r.bold),
        bool(r.italic),
        bool(r.underline),
        bool(r.strike),
        _clean_hex(r.color_hex) or "",
    )


def _dominant_run(runs: list[Run]) -> Run:
    weights: dict[tuple, tuple[int, Run]] = {}
    for r in runs:
        if not r.text.strip():
            continue
        key = _run_style_key(r)
        prev_w, prev_r = weights.get(key, (0, r))
        weights[key] = (prev_w + len(r.text), prev_r)
    if not weights:
        return runs[0] if runs else Run(text="")
    return max(weights.values(), key=lambda pair: pair[0])[1]


def _make_font(r: Run) -> Font:
    color_hex = _clean_hex(r.color_hex)
    return Font(
        name=_eff_font_name(r),
        size=round(r.font_size_pt or _DEFAULT_FONT_SIZE, 1),
        bold=bool(r.bold),
        italic=bool(r.italic),
        underline="single" if r.underline else None,
        strike=bool(r.strike),
        color=Color(rgb=f"FF{color_hex}") if color_hex else None,
    )


def _make_rich_text(runs: list[Run]) -> CellRichText | None:
    non_empty = [r for r in runs if r.text]
    if len(non_empty) <= 1:
        return None
    visible = [r for r in non_empty if r.text.strip()]
    if len({_run_style_key(r) for r in visible}) <= 1:
        return None
    rt = CellRichText()
    for r in non_empty:
        color_hex = _clean_hex(r.color_hex)
        txt = r.text.replace("\t", "    ")
        inl = InlineFont(
            rFont=_eff_font_name(r),
            sz=round(r.font_size_pt or _DEFAULT_FONT_SIZE, 1),
            b=bool(r.bold),
            i=bool(r.italic),
            u="single" if r.underline else None,
            strike=bool(r.strike),
            color=Color(rgb=f"FF{color_hex}") if color_hex else None,
        )
        rt.append(TextBlock(inl, txt))
    return rt


def _parse_numeric(text: str) -> tuple[int | float | None, str | None]:
    stripped = text.strip()
    if not stripped or "\n" in stripped:
        return None, None
    match = _NUMBER_RE.match(stripped)
    if not match:
        return None, None
    sign, int_part, _sep, frac_part, pct = match.groups()
    has_sep = any(ch in int_part for ch in (" ", "\u00a0", "\u202f"))
    digits_int = re.sub(r"[\s\u00a0\u202f]", "", int_part)
    if len(digits_int) > 1 and digits_int.startswith("0"):
        return None, None
    if len(digits_int) + len(frac_part or "") > 15:
        return None, None
    if sign == "+" and not has_sep and not frac_part and not pct:
        return None, None

    num_str = f"{sign or ''}{digits_int}" + (f".{frac_part}" if frac_part is not None else "")
    try:
        val: int | float = float(num_str) if frac_part is not None else int(num_str)
    except ValueError:
        return None, None

    if pct:
        val = val / 100.0
        if frac_part:
            zeros = "0" * min(len(frac_part), 4)
            return val, f"0.{zeros}%"
        return val, "0%"

    if frac_part is not None:
        zeros = "0" * min(len(frac_part), 6)
        fmt = f"#,##0.{zeros}" if (has_sep or abs(val) >= 1000) else f"0.{zeros}"
        return val, fmt

    fmt = "#,##0" if has_sep else "0"
    return val, fmt


def _estimate_row_height_pt(text: str, col_width_pt: float, font_size_pt: float) -> float:
    if not text:
        return _MIN_ROW_HEIGHT_PT
    usable_width = max(18.0, col_width_pt - 6.0)
    chars_per_line = max(4, int(usable_width / max(4.0, font_size_pt * 0.54)))
    total_lines = 0
    for line in text.split("\n"):
        total_lines += 1 if not line else max(1, math.ceil(len(line) / chars_per_line))
    height = total_lines * (font_size_pt * 1.42) + 5.0
    return round(max(_MIN_ROW_HEIGHT_PT, min(_MAX_ROW_HEIGHT_PT, height)), 1)


def _apply_page_setup(ws: Worksheet, model: DocModel) -> None:
    if not model.sections:
        return
    sec = model.sections[0]
    ws.page_setup.orientation = (
        ws.ORIENTATION_LANDSCAPE
        if sec.page_width_pt > sec.page_height_pt
        else ws.ORIENTATION_PORTRAIT
    )
    max_side = max(sec.page_width_pt, sec.page_height_pt)
    if 820 <= max_side <= 860:
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
    else:
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(
        left=max(0.2, sec.margin_left_pt / 72.0),
        right=max(0.2, sec.margin_right_pt / 72.0),
        top=max(0.25, sec.margin_top_pt / 72.0),
        bottom=max(0.25, sec.margin_bottom_pt / 72.0),
        header=max(0.15, sec.header_distance_pt / 72.0),
        footer=max(0.15, sec.footer_distance_pt / 72.0),
    )


def _write_cell_value(xl_cell, text: str, runs: list[Run], link: str | None) -> None:
    clean_text = text.replace("\t", "    ")
    num_val, num_fmt = _parse_numeric(clean_text)
    if num_val is not None:
        xl_cell.value = num_val
        if num_fmt:
            xl_cell.number_format = num_fmt
    elif clean_text and clean_text[0] in _FORMULA_PREFIXES:
        xl_cell.value = clean_text
        xl_cell.data_type = "s"
        xl_cell.number_format = "@"
    else:
        rich = _make_rich_text(runs)
        xl_cell.value = rich if rich is not None else clean_text

    if link and clean_text.strip():
        xl_cell.hyperlink = link


# --------------------------------------------------------------------------
# Единая X-сетка столбцов (предотвращает сжатие и слипание)
# --------------------------------------------------------------------------


def _table_grid_info(table: Table) -> tuple[int, list[float]]:
    max_cols = max(
        (r.grid_before + sum(c.col_span for c in r.cells) + r.grid_after for r in table.rows),
        default=0,
    )
    col_count = max(max_cols, len(table.col_widths_pt), 1)
    widths = list(table.col_widths_pt)
    if len(widths) < col_count:
        widths.extend([_DEFAULT_COL_WIDTH_PT] * (col_count - len(widths)))
    return col_count, widths[:col_count]


def _table_edges_pt(table: Table) -> list[float]:
    _, widths = _table_grid_info(table)
    x = max(0.0, table.indent_left_pt or 0.0)
    edges = [x]
    for w in widths:
        x += max(12.0, w)
        edges.append(x)
    return edges


def _snap_edge_list(raw_edges: list[float], tol: float = _EDGE_SNAP_PT) -> list[float]:
    if not raw_edges:
        return [0.0, 480.0]
    ordered = sorted(raw_edges)
    snapped = [ordered[0]]
    for val in ordered[1:]:
        if val - snapped[-1] > tol:
            snapped.append(val)
    if len(snapped) < 2:
        snapped.append(snapped[0] + 480.0)
    return snapped


def _build_unified_edges(tables: list[Table], paragraphs: list[Paragraph]) -> list[float]:
    if len(tables) == 1:
        return _table_edges_pt(tables[0])
    raw: list[float] = [0.0]
    for tbl in tables:
        raw.extend(_table_edges_pt(tbl))
    for p in paragraphs:
        if p.tab_stops_pt and "\t" in _paragraph_plain_text(p):
            raw.extend(p.tab_stops_pt)
    if len(raw) == 1:
        raw.append(480.0)
    return _snap_edge_list(raw)


def _edge_to_col_idx(edges: list[float], x_pt: float) -> int:
    """Возвращает 0-индекс ближайшей вертикальной границы к X."""
    best = 0
    best_dist = abs(edges[0] - x_pt)
    for idx, edge in enumerate(edges[1:], start=1):
        dist = abs(edge - x_pt)
        if dist < best_dist:
            best_dist = dist
            best = idx
    return best


def _map_span_to_xl_cols(
    edges: list[float],
    x_start: float,
    x_end: float,
) -> tuple[int, int]:
    """Превращает диапазон [x_start, x_end] в 1-индексированные колонки Excel."""
    c1 = min(_edge_to_col_idx(edges, x_start), len(edges) - 2)
    c2 = _edge_to_col_idx(edges, x_end) - 1
    if c2 < c1:
        c2 = c1
    c2 = min(c2, len(edges) - 2)
    return c1 + 1, c2 + 1


def _split_runs_by_delimiter(runs: list[Run], mode: str = "tab") -> list[list[Run]]:
    """Разбивает поток Run по '\\t' или по 3+ пробелам, сохраняя стили."""
    segments: list[list[Run]] = [[]]
    for r in runs:
        if not r.text:
            continue
        parts = (
            r.text.split("\t")
            if mode == "tab"
            else _MULTISPACE_SPLIT_RE.split(r.text)
        )
        for idx, part in enumerate(parts):
            if idx > 0:
                segments.append([])
            if part:
                segments[-1].append(
                    Run(
                        text=part,
                        bold=r.bold,
                        italic=r.italic,
                        underline=r.underline,
                        strike=r.strike,
                        superscript=r.superscript,
                        subscript=r.subscript,
                        font_name=r.font_name,
                        original_font_name=r.original_font_name,
                        font_size_pt=r.font_size_pt,
                        color_hex=r.color_hex,
                        highlight_hex=r.highlight_hex,
                        hyperlink_url=r.hyperlink_url,
                    )
                )
    return segments


def _split_paragraph_cells(para: Paragraph) -> tuple[list[list[Run]], bool]:
    """Возвращает (сегменты_ячеек, было_разбиение) для абзаца вне таблицы."""
    text, runs, _ = _extract_runs([para])
    if "\n" in text:
        return [runs], False
    if "\t" in text:
        segs = _split_runs_by_delimiter(runs, mode="tab")
        if len(segs) >= 2:
            return segs, True
    if _MULTISPACE_SPLIT_RE.search(text):
        segs = _split_runs_by_delimiter(runs, mode="spaces")
        if len([s for s in segs if any(r.text.strip() for r in s)]) >= 2:
            return segs, True
    return [runs], False


# --------------------------------------------------------------------------
# Запись таблиц и абзацев
# --------------------------------------------------------------------------


def _write_table_at(
    ws: Worksheet,
    table: Table,
    start_row: int,
    edges: list[float],
) -> int:
    if not table.rows:
        return start_row

    col_count, widths = _table_grid_info(table)
    local_edges = _table_edges_pt(table)
    row_count = len(table.rows)

    grid_owner: dict[tuple[int, int], tuple[int, int]] = {}
    placed_spans: dict[tuple[int, int], tuple[TableCell, int, int]] = {}

    for r_idx, row in enumerate(table.rows):
        c_idx = max(0, row.grid_before)
        for cell in row.cells:
            span = max(1, cell.col_span)
            if cell.is_merge_continuation:
                owner = grid_owner.get((r_idx - 1, c_idx))
                if owner is not None:
                    o_r, _ = owner
                    o_cell, o_cs, o_rs = placed_spans[owner]
                    placed_spans[owner] = (o_cell, o_cs, max(o_rs, r_idx - o_r + 1))
                    for cc in range(c_idx, c_idx + span):
                        grid_owner[(r_idx, cc)] = owner
                    c_idx += span
                    continue
            owner = (r_idx, c_idx)
            placed_spans[owner] = (cell, span, 1)
            for cc in range(c_idx, c_idx + span):
                grid_owner[(r_idx, cc)] = owner
            c_idx += span

    row_est_heights: dict[int, float] = {}
    for (r_idx, c_idx), (cell, c_span, r_span) in placed_spans.items():
        xl_r1 = start_row + r_idx
        xl_r2 = xl_r1 + r_span - 1

        x_start = local_edges[min(c_idx, len(local_edges) - 1)]
        x_end = local_edges[min(c_idx + c_span, len(local_edges) - 1)]
        xl_c1, xl_c2 = _map_span_to_xl_cols(edges, x_start, x_end)

        paras = _flatten_paragraphs(cell.blocks)
        text, runs, link = _extract_runs(paras)
        dom_run = _dominant_run(runs)

        # Если широкая ячейка без границ содержит табуляции — распределяем по подколонкам
        sub_cols = xl_c2 - xl_c1 + 1
        if sub_cols >= 2 and r_span == 1 and "\t" in text and "\n" not in text:
            tab_segs = _split_runs_by_delimiter(runs, mode="tab")
            if len(tab_segs) >= 2:
                fill_hex = _clean_hex(cell.shading_hex) or _clean_hex(table.default_shading_hex)
                fill = (
                    PatternFill("solid", start_color=fill_hex, end_color=fill_hex)
                    if fill_hex
                    else None
                )
                for offset, seg_runs in enumerate(tab_segs):
                    target_c = min(xl_c1 + offset, xl_c2)
                    seg_txt = "".join(r.text for r in seg_runs)
                    seg_dom = _dominant_run(seg_runs) if seg_runs else dom_run
                    tcell = ws.cell(row=xl_r1, column=target_c)
                    _write_cell_value(tcell, seg_txt, seg_runs, link if offset == 0 else None)
                    tcell.font = _make_font(seg_dom)
                    tcell.alignment = Alignment(
                        horizontal="left",
                        vertical=_VALIGN_MAP.get(cell.v_align or "", "center"),
                        wrap_text=True,
                    )
                    if fill is not None:
                        tcell.fill = fill
                for cc in range(xl_c1, xl_c2 + 1):
                    ws.cell(row=xl_r1, column=cc).border = _resolve_cell_borders(
                        table, cell, r_idx, c_idx, c_idx + c_span - 1, row_count, col_count
                    )
                est_h = _estimate_row_height_pt(text, x_end - x_start, dom_run.font_size_pt or 11.0)
                row_est_heights[r_idx] = max(row_est_heights.get(r_idx, _MIN_ROW_HEIGHT_PT), est_h)
                continue

        fill_hex = _clean_hex(cell.shading_hex) or _clean_hex(table.default_shading_hex)
        if not fill_hex:
            hl = _clean_hex(dom_run.highlight_hex)
            if hl:
                fill_hex = hl
        fill = PatternFill("solid", start_color=fill_hex, end_color=fill_hex) if fill_hex else None

        first_non_empty = next(
            (p for p in paras if _paragraph_plain_text(p).strip()), paras[0] if paras else None
        )
        h_align = _ALIGN_MAP.get(first_non_empty.alignment, "left") if first_non_empty else "left"
        v_align = _VALIGN_MAP.get(cell.v_align or "", "center")
        indent_lvl = 0
        if first_non_empty and first_non_empty.indent_left_pt > 6.0 and h_align == "left":
            indent_lvl = min(15, max(0, int(round(first_non_empty.indent_left_pt / 14.0))))

        alignment = Alignment(
            horizontal=h_align,
            vertical=v_align,
            wrap_text=True,
            indent=indent_lvl,
        )

        font = _make_font(dom_run)
        if link:
            font = Font(
                name=font.name,
                size=font.size,
                bold=font.bold,
                italic=font.italic,
                underline="single",
                strike=font.strike,
                color=font.color if dom_run.color_hex else Color(rgb="FF0563C1"),
            )

        top_left = ws.cell(row=xl_r1, column=xl_c1)
        _write_cell_value(top_left, text, runs, link)
        top_left.font = font
        top_left.alignment = alignment
        if fill is not None:
            top_left.fill = fill

        for rr in range(xl_r1, xl_r2 + 1):
            for cc in range(xl_c1, xl_c2 + 1):
                target = ws.cell(row=rr, column=cc)
                if fill is not None:
                    target.fill = fill
                target.border = _resolve_cell_borders(
                    table,
                    cell,
                    rr - start_row,
                    c_idx if cc == xl_c1 else min(c_idx + 1, col_count - 1),
                    c_idx + c_span - 1 if cc == xl_c2 else max(c_idx, c_idx + c_span - 2),
                    row_count,
                    col_count,
                )

        if xl_r2 > xl_r1 or xl_c2 > xl_c1:
            ws.merge_cells(
                start_row=xl_r1,
                start_column=xl_c1,
                end_row=xl_r2,
                end_column=xl_c2,
            )

        span_width_pt = max(18.0, sum(widths[c_idx : c_idx + c_span]))
        est_h = _estimate_row_height_pt(text, span_width_pt, dom_run.font_size_pt or 11.0)
        per_row = est_h / r_span
        for rr in range(r_idx, r_idx + r_span):
            row_est_heights[rr] = max(row_est_heights.get(rr, _MIN_ROW_HEIGHT_PT), per_row)

    for r_idx, row in enumerate(table.rows):
        xl_r = start_row + r_idx
        est = row_est_heights.get(r_idx, _MIN_ROW_HEIGHT_PT)
        dim = ws.row_dimensions[xl_r]
        if row.height_pt and row.height_pt > 0:
            if (row.height_rule or "").lower() == "exact":
                dim.height = round(
                    min(_MAX_ROW_HEIGHT_PT, max(_MIN_ROW_HEIGHT_PT, row.height_pt)), 1
                )
            else:
                dim.height = round(min(_MAX_ROW_HEIGHT_PT, max(row.height_pt, est)), 1)
        else:
            dim.height = est

    return start_row + row_count


def _write_paragraph_row(
    ws: Worksheet,
    para: Paragraph,
    row_num: int,
    edges: list[float],
) -> bool:
    full_text, _, link = _extract_runs([para])
    if not full_text.strip():
        return False

    num_cols = max(1, len(edges) - 1)
    total_w = max(120.0, edges[-1] - edges[0]) if len(edges) >= 2 else 480.0
    segments, was_split = _split_paragraph_cells(para)

    if was_split and len(segments) >= 2:
        max_h = _MIN_ROW_HEIGHT_PT
        used_cols: set[int] = set()
        for seg_idx, seg_runs in enumerate(segments):
            seg_txt = "".join(r.text for r in seg_runs).strip()
            if not seg_txt:
                continue
            # Если есть табуляции с позициями — ставим в ближайшую колонку по X
            if seg_idx > 0 and para.tab_stops_pt and seg_idx - 1 < len(para.tab_stops_pt):
                col = _edge_to_col_idx(edges, para.tab_stops_pt[seg_idx - 1]) + 1
                col = min(max(1, col), num_cols)
            else:
                col = min(seg_idx + 1, num_cols)
            while col in used_cols and col < num_cols:
                col += 1
            used_cols.add(col)

            dom = _dominant_run(seg_runs)
            cell = ws.cell(row=row_num, column=col)
            _write_cell_value(cell, seg_txt, seg_runs, link if seg_idx == 0 else None)
            cell.font = _make_font(dom)
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            hl = _clean_hex(dom.highlight_hex)
            if hl:
                cell.fill = PatternFill("solid", start_color=hl, end_color=hl)
            col_w = (
                edges[col] - edges[col - 1]
                if col < len(edges)
                else _DEFAULT_COL_WIDTH_PT
            )
            max_h = max(max_h, _estimate_row_height_pt(seg_txt, col_w, dom.font_size_pt or 11.0))

        dim = ws.row_dimensions[row_num]
        dim.height = max_h
        return True

    runs = segments[0]
    dom_run = _dominant_run(runs)
    # Уважение отступа слева: сдвигаем в колонку, если задан большой отступ
    start_col = 1
    indent_lvl = 0
    if para.indent_left_pt > 24.0 and num_cols > 1 and para.alignment == "left":
        candidate_col = _edge_to_col_idx(edges, para.indent_left_pt) + 1
        start_col = min(max(1, candidate_col), num_cols)
    elif para.indent_left_pt > 6.0 and para.alignment == "left":
        indent_lvl = min(15, max(0, int(round(para.indent_left_pt / 14.0))))

    cell = ws.cell(row=row_num, column=start_col)
    _write_cell_value(cell, full_text, runs, link)
    cell.font = _make_font(dom_run)
    cell.alignment = Alignment(
        horizontal=_ALIGN_MAP.get(para.alignment, "left"),
        vertical="center",
        wrap_text=True,
        indent=indent_lvl,
    )
    hl = _clean_hex(dom_run.highlight_hex)
    if hl:
        cell.fill = PatternFill("solid", start_color=hl, end_color=hl)
    if num_cols > start_col:
        ws.merge_cells(
            start_row=row_num,
            start_column=start_col,
            end_row=row_num,
            end_column=num_cols,
        )
    dim = ws.row_dimensions[row_num]
    dim.height = _estimate_row_height_pt(full_text, total_w, dom_run.font_size_pt or 11.0)
    return True


def _apply_column_widths_from_edges(ws: Worksheet, edges: list[float]) -> None:
    if len(edges) < 2:
        return
    for idx in range(len(edges) - 1):
        width_pt = max(14.0, edges[idx + 1] - edges[idx])
        dim = ws.column_dimensions[get_column_letter(idx + 1)]
        dim.width = _pt_to_xl_width(width_pt)


def _collect_tables_and_paras(model: DocModel) -> tuple[list[Table], list[Paragraph]]:
    tables: list[Table] = []
    paras: list[Paragraph] = []
    for sec in model.sections:
        for block in sec.blocks:
            if isinstance(block, Table) and block.rows:
                tables.append(block)
            elif isinstance(block, Paragraph):
                paras.append(block)
    return tables, paras


def _max_split_cols(paras: list[Paragraph]) -> int:
    best = 1
    for p in paras:
        segs, was_split = _split_paragraph_cells(p)
        if was_split:
            best = max(best, len(segs))
    return best


def _ensure_min_edges(edges: list[float], min_cols: int) -> list[float]:
    if len(edges) - 1 >= min_cols:
        return edges
    total = max(480.0, edges[-1] - edges[0]) if len(edges) >= 2 else 480.0
    step = total / min_cols
    return [edges[0] + step * i for i in range(min_cols + 1)]


# --------------------------------------------------------------------------
# Публичная точка входа
# --------------------------------------------------------------------------


def render(
    model: DocModel,
    dst: Path,
    *,
    sheet_per_table: bool = False,
) -> None:
    """Сохраняет `DocModel` в файл `.xlsx` по пути `dst`."""
    wb = Workbook()
    if model.title:
        wb.properties.title = model.title
    used_names: set[str] = set()
    all_tables, all_paras = _collect_tables_and_paras(model)

    if sheet_per_table and all_tables:
        first_sheet = True
        t_idx = 0
        leading_paras: list[Paragraph] = []
        for sec in model.sections:
            for block in sec.blocks:
                if isinstance(block, Paragraph):
                    if _paragraph_plain_text(block).strip():
                        leading_paras.append(block)
                elif isinstance(block, Table) and block.rows:
                    t_idx += 1
                    title = _sanitize_sheet_title(f"Таблица {t_idx}", used_names)
                    if first_sheet:
                        ws = wb.active
                        ws.title = title
                        first_sheet = False
                    else:
                        ws = wb.create_sheet(title=title)
                    ws.sheet_format.defaultRowHeight = _MIN_ROW_HEIGHT_PT
                    _apply_page_setup(ws, model)
                    edges = _build_unified_edges([block], leading_paras)
                    edges = _ensure_min_edges(edges, _max_split_cols(leading_paras))
                    row_cursor = 1
                    for p in leading_paras:
                        if _write_paragraph_row(ws, p, row_cursor, edges):
                            row_cursor += 1
                    leading_paras.clear()
                    _write_table_at(ws, block, row_cursor, edges)
                    _apply_column_widths_from_edges(ws, edges)
                    if block.rows and block.rows[0].is_header:
                        ws.freeze_panes = ws.cell(row=row_cursor + 1, column=1)
        if leading_paras and not first_sheet:
            ws = wb.create_sheet(title=_sanitize_sheet_title("Текст", used_names))
            ws.sheet_format.defaultRowHeight = _MIN_ROW_HEIGHT_PT
            _apply_page_setup(ws, model)
            edges = _ensure_min_edges([0.0, 480.0], _max_split_cols(leading_paras))
            row_cursor = 1
            for p in leading_paras:
                if _write_paragraph_row(ws, p, row_cursor, edges):
                    row_cursor += 1
            _apply_column_widths_from_edges(ws, edges)
    else:
        ws = wb.active
        ws.title = _sanitize_sheet_title(model.title or "Документ", used_names, fallback="Документ")
        ws.sheet_format.defaultRowHeight = _MIN_ROW_HEIGHT_PT
        _apply_page_setup(ws, model)
        edges = _build_unified_edges(all_tables, all_paras)
        edges = _ensure_min_edges(edges, _max_split_cols(all_paras))

        row_cursor = 1
        wrote_any = False
        for sec in model.sections:
            for block in sec.blocks:
                if isinstance(block, Paragraph):
                    if _write_paragraph_row(ws, block, row_cursor, edges):
                        row_cursor += 1
                        wrote_any = True
                elif isinstance(block, Table) and block.rows:
                    if wrote_any and row_cursor > 1:
                        row_cursor += 1
                    row_cursor = _write_table_at(ws, block, row_cursor, edges)
                    wrote_any = True

        _apply_column_widths_from_edges(ws, edges)

    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dst))
