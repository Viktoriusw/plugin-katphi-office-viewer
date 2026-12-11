"""
Hojas de cálculo → modelo JSON del visor.

Modelo: {"kind": "sheets", "sheets": [{"name", "rows": [[celda]], "merges":
[[r1, c1, r2, c2]], "colWidths": [px], "truncated": bool}], "warnings": []}
Celda: None o {"v": texto, "t": "n|s|b|d|e", "s": {estilo}} (las fórmulas se
muestran con su último valor calculado, "f" lleva la fórmula).
"""
from __future__ import annotations

from office_viewer_i18n import tr
import csv
import datetime as _dt
import io
import re

from .safety import check_zip, parse_xml

MAX_ROWS = 20000
MAX_COLS = 256
MAX_CELLS = 2_000_000


def _fmt_number(value, number_format: str = "") -> str:
    nf = (number_format or "").lower()
    if isinstance(value, bool):
        return tr("VERDADERO") if value else tr("FALSO")
    if "%" in nf:
        decimals = len(nf.split(".")[1].split("%")[0]) if "." in nf else 0
        return f"{value * 100:.{decimals}f}%"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        m = re.search(r"0\.(0+)", nf)
        if m:
            return f"{value:.{len(m.group(1))}f}"
        return f"{value:.10g}"
    return str(value)


def _fmt_value(value, number_format: str = ""):
    """(texto, tipo) para mostrar una celda."""
    if value is None:
        return "", "s"
    if isinstance(value, bool):
        return _fmt_number(value), "b"
    if isinstance(value, (int, float)):
        return _fmt_number(value, number_format), "n"
    if isinstance(value, _dt.datetime):
        if value.time() == _dt.time(0, 0):
            return value.strftime("%d/%m/%Y"), "d"
        return value.strftime("%d/%m/%Y %H:%M"), "d"
    if isinstance(value, _dt.date):
        return value.strftime("%d/%m/%Y"), "d"
    if isinstance(value, _dt.time):
        return value.strftime("%H:%M:%S"), "d"
    text = str(value)
    if text.startswith("#") and text.endswith(("!", "?", "A")) and len(text) < 10:
        return text, "e"
    return text, "s"


def _rgb(color) -> str:
    """openpyxl Color → #rrggbb (solo RGB explícito; los de tema se ignoran)."""
    try:
        if color is not None and color.type == "rgb" and isinstance(color.rgb, str):
            rgb = color.rgb[-6:]
            if re.fullmatch(r"[0-9A-Fa-f]{6}", rgb) and color.rgb not in ("00000000",):
                return "#" + rgb.lower()
    except Exception:
        pass
    return ""


def _cell_style(cell) -> dict:
    st = {}
    try:
        f = cell.font
        if f is not None:
            if f.b:
                st["b"] = 1
            if f.i:
                st["i"] = 1
            if f.u:
                st["u"] = 1
            c = _rgb(f.color)
            if c and c != "#000000":
                st["c"] = c
        fill = cell.fill
        if fill is not None and getattr(fill, "fill_type", None) == "solid":
            bg = _rgb(fill.fgColor)
            if bg and bg != "#ffffff":
                st["bg"] = bg
        al = cell.alignment
        if al is not None and al.horizontal in ("center", "right", "left", "centerContinuous"):
            st["a"] = "center" if al.horizontal == "centerContinuous" else al.horizontal
        if al is not None and al.wrap_text:
            st["w"] = 1
    except Exception:
        pass
    return st


def load_xlsx(path: str) -> dict:
    check_zip(path).close()
    import openpyxl
    from openpyxl.utils import get_column_letter
    warnings = []
    wb_vals = openpyxl.load_workbook(path, data_only=True, read_only=False)
    try:
        wb_forms = openpyxl.load_workbook(path, data_only=False, read_only=True)
    except Exception:
        wb_forms = None
    sheets, cells_total = [], 0
    for ws in wb_vals.worksheets:
        max_r = min(ws.max_row or 0, MAX_ROWS)
        max_c = min(ws.max_column or 0, MAX_COLS)
        truncated = (ws.max_row or 0) > MAX_ROWS or (ws.max_column or 0) > MAX_COLS
        if cells_total + max_r * max_c > MAX_CELLS:
            max_r = max(0, (MAX_CELLS - cells_total) // max(1, max_c))
            truncated = True
        cells_total += max_r * max_c
        formulas = {}
        if wb_forms is not None and ws.title in wb_forms.sheetnames:
            try:
                for r_i, row in enumerate(wb_forms[ws.title].iter_rows(
                        max_row=max_r, max_col=max_c, values_only=True)):
                    for c_i, v in enumerate(row):
                        if isinstance(v, str) and v.startswith("="):
                            formulas[(r_i, c_i)] = v
            except Exception:
                pass
        rows = []
        for r_i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c)):
            out = []
            for c_i, cell in enumerate(row):
                text, typ = _fmt_value(cell.value, cell.number_format)
                st = _cell_style(cell)
                f = formulas.get((r_i, c_i))
                if not text and not st and not f:
                    out.append(None)
                    continue
                item = {"v": text, "t": typ}
                if st:
                    item["s"] = st
                if f:
                    item["f"] = f
                out.append(item)
            while out and out[-1] is None:
                out.pop()
            rows.append(out)
        while rows and not rows[-1]:
            rows.pop()
        merges = []
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= max_r and rng.min_col <= max_c:
                merges.append([rng.min_row - 1, rng.min_col - 1,
                               min(rng.max_row, max_r) - 1, min(rng.max_col, max_c) - 1])
        widths = []
        for c in range(1, max_c + 1):
            dim = ws.column_dimensions.get(get_column_letter(c))
            w = dim.width if dim is not None and dim.width else None
            widths.append(int(w * 7 + 5) if w else 0)
        sheets.append({"name": ws.title, "rows": rows, "merges": merges,
                       "colWidths": widths, "truncated": truncated,
                       "hidden": ws.sheet_state != "visible"})
        if truncated:
            warnings.append(tr("La hoja «{title}» se muestra hasta {max_r} filas y {max_c} columnas", title=ws.title, max_r=max_r, max_c=max_c))
    wb_vals.close()
    if wb_forms is not None:
        wb_forms.close()
    return {"kind": "sheets", "sheets": sheets, "warnings": warnings}


_ODF_NS = {
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}


def _q(prefix, tag):
    return "{%s}%s" % (_ODF_NS[prefix], tag)


def _odf_text(el) -> str:
    parts = []
    for p in el.iter(_q("text", "p")):
        parts.append("".join(p.itertext()))
    return "\n".join(parts)


def load_ods(path: str) -> dict:
    with check_zip(path) as zf:
        root = parse_xml(zf.read("content.xml"))
    sheets, warnings = [], []
    for table in root.iter(_q("table", "table")):
        rows, truncated = [], False
        merges = []
        for row in table.iter(_q("table", "table-row")):
            rep = int(row.get(_q("table", "number-rows-repeated"), "1") or 1)
            cells = []
            for cell in row:
                if cell.tag not in (_q("table", "table-cell"), _q("table", "covered-table-cell")):
                    continue
                crep = int(cell.get(_q("table", "number-columns-repeated"), "1") or 1)
                vtype = cell.get(_q("office", "value-type"))
                text = _odf_text(cell)
                if vtype in ("float", "percentage", "currency") and not text:
                    text = cell.get(_q("office", "value"), "")
                item = None
                if text:
                    item = {"v": text, "t": "n" if vtype in ("float", "percentage", "currency") else "s"}
                span_c = int(cell.get(_q("table", "number-columns-spanned"), "1") or 1)
                span_r = int(cell.get(_q("table", "number-rows-spanned"), "1") or 1)
                if (span_c > 1 or span_r > 1) and len(rows) < MAX_ROWS:
                    merges.append([len(rows), len(cells), len(rows) + span_r - 1,
                                   len(cells) + span_c - 1])
                # Las repeticiones enormes son el "resto de la hoja" vacío
                for _ in range(min(crep, MAX_COLS - len(cells)) if item else min(crep, 64)):
                    if len(cells) >= MAX_COLS:
                        truncated = True
                        break
                    cells.append(item)
            while cells and cells[-1] is None:
                cells.pop()
            for _ in range(rep if cells else min(rep, 1)):
                if len(rows) >= MAX_ROWS:
                    truncated = True
                    break
                rows.append(list(cells))
            if len(rows) >= MAX_ROWS:
                truncated = True
                break
        while rows and not rows[-1]:
            rows.pop()
        name = table.get(_q("table", "name"), f"Hoja{len(sheets) + 1}")
        sheets.append({"name": name, "rows": rows, "merges": merges, "colWidths": [],
                       "truncated": truncated, "hidden": False})
        if truncated:
            warnings.append(tr("La hoja «{name}» se muestra recortada", name=name))
    return {"kind": "sheets", "sheets": sheets, "warnings": warnings}


def _decode_text(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")


def load_csv(path: str, delimiter: str = None) -> dict:
    with open(path, "rb") as f:
        text = _decode_text(f.read())
    if delimiter is None:
        try:
            delimiter = csv.Sniffer().sniff(text[:20000], delimiters=",;\t|").delimiter
        except csv.Error:
            delimiter = ","
    rows, truncated = [], False
    for row in csv.reader(io.StringIO(text), delimiter=delimiter):
        if len(rows) >= MAX_ROWS:
            truncated = True
            break
        rows.append([{"v": v, "t": "s"} if v else None for v in row[:MAX_COLS]])
    warnings = [tr("Se muestran las primeras {MAX_ROWS} filas", MAX_ROWS=MAX_ROWS)] if truncated else []
    return {"kind": "sheets", "warnings": warnings,
            "sheets": [{"name": tr("Hoja1"), "rows": rows, "merges": [], "colWidths": [],
                        "truncated": truncated, "hidden": False}]}


def load(path: str, fmt: str) -> dict:
    if fmt in ("xlsx", "xlsm"):
        return load_xlsx(path)
    if fmt == "ods":
        return load_ods(path)
    if fmt == "tsv":
        return load_csv(path, "\t")
    if fmt == "csv":
        return load_csv(path)
    raise ValueError(tr("Formato de hoja no soportado: {fmt}", fmt=fmt))
