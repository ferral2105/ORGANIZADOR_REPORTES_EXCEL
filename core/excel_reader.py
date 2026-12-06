"""Lectura y análisis inteligente de archivos Excel (.xlsx, .xls) y XML de Excel (.xml).

Detecta automáticamente:
- El formato real del archivo (.xlsx, .xls binario, SpreadsheetML XML, XML tabular o tabla HTML).
- Encabezados simples (1 fila) y encabezados agrupados (2 filas con celdas combinadas).
- Títulos institucionales superiores.
- Rango exacto de registros de datos (evitando mezclar filas de TOTAL o notas al pie).
- Tipos de datos (código con ceros a la izquierda, moneda, entero, fecha, texto) sin alterar los valores originales.
"""

from __future__ import annotations

import datetime
import os
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from typing import Any

import openpyxl

from core.xml_reader import detect_file_format, read_xml_or_html_file


FORMAT_LABELS: dict[str, str] = {
    "xlsx": "Excel (.xlsx)",
    "xls_binary": "Excel 97-2003 (.xls)",
    "spreadsheetml": "XML de Excel (SpreadsheetML)",
    "xml_tabular": "XML Tabular (.xml)",
    "html_table": "Tabla HTML / Excel",
}


def normalize_header_key(text: Any) -> str:
    """Normaliza un encabezado para comparar equivalencias sin sensibilidad a saltos/tildes."""
    if text is None:
        return ""
    s = str(text).replace("\r", " ").replace("\n", " ").strip()
    s = re.sub(r"\s+", " ", s)
    s_nfkd = unicodedata.normalize("NFKD", s)
    s_ascii = "".join(ch for ch in s_nfkd if not unicodedata.combining(ch))
    return s_ascii.upper().strip()


def clean_header_display(text: Any) -> str:
    """Limpia saltos de línea excesivos para mostrar un encabezado legible."""
    if text is None:
        return ""
    s = str(text).replace("\r\n", "\n").replace("\r", "\n").strip()
    s = re.sub(r"[ \t]+", " ", s)
    return s


def _parse_cell_ref(ref: str) -> tuple[int, int]:
    """Convierte una referencia Excel como 'D4' en (row=4, col=4)."""
    m = re.match(r"^([A-Z]+)(\d+)$", ref.upper())
    if not m:
        return (0, 0)
    col_str, row_str = m.groups()
    col = 0
    for ch in col_str:
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return (int(row_str), col)


def _extract_merged_ranges_fast(xlsx_path: str, sheet_index: int = 0) -> list[tuple[int, int, int, int]]:
    """Extrae rangos combinados (min_row, min_col, max_row, max_col) directamente del XML del .xlsx."""
    ranges: list[tuple[int, int, int, int]] = []
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rel_map = {}
            for rel in rels_xml:
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "")
                if rid:
                    rel_map[rid] = target

            ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            sheets = wb_xml.findall(".//m:sheets/m:sheet", ns_main)
            if not sheets or sheet_index >= len(sheets):
                return ranges

            sheet_el = sheets[sheet_index]
            rid = None
            for k, v in sheet_el.attrib.items():
                if k.endswith("}id") or k == "r:id":
                    rid = v
                    break
            if not rid or rid not in rel_map:
                return ranges

            target = rel_map[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target

            if target not in zf.namelist():
                return ranges

            sheet_xml = ET.fromstring(zf.read(target))
            for mc in sheet_xml.findall(".//m:mergeCells/m:mergeCell", ns_main):
                ref = mc.attrib.get("ref", "")
                if ":" in ref:
                    a, b = ref.split(":", 1)
                    r1, c1 = _parse_cell_ref(a)
                    r2, c2 = _parse_cell_ref(b)
                    if r1 and c1 and r2 and c2:
                        ranges.append((r1, c1, r2, c2))
    except Exception:
        return []
    return ranges


def _is_total_row(row_values: list[Any], max_check_cols: int = 4) -> bool:
    """Detecta si una fila corresponde a una fila de totales al pie de la tabla."""
    non_empty = [(i, v) for i, v in enumerate(row_values) if v is not None and str(v).strip() != ""]
    if not non_empty:
        return False
    first_idx, first_val = non_empty[0]
    if first_idx < max_check_cols and isinstance(first_val, str):
        norm = normalize_header_key(first_val)
        if norm in {"TOTAL", "TOTALES", "TOTAL GENERAL", "SUBTOTAL", "SUB TOTAL"} or norm.startswith("TOTAL "):
            return True
    return False


def _is_row_empty(row_values: list[Any]) -> bool:
    for v in row_values:
        if v is not None and str(v).strip() != "":
            return False
    return True


def _infer_column_format(header_name: str, sample_values: list[Any]) -> str:
    """Infiere el formato visual más apropiado sin alterar los datos originales."""
    h_norm = normalize_header_key(header_name)

    # Códigos e identificadores (siempre texto para preservar ceros a la izquierda)
    code_keywords = ("UBIGEO", "COD_", "CODIGO", "SNIP", "CUI", "CONVENIO", "SINPAD", "LOCAL", "DNI", "RUC")
    if any(k in h_norm for k in code_keywords) and "COSTO" not in h_norm:
        return "code"

    non_empty = [v for v in sample_values if v is not None and str(v).strip() != ""]
    if not non_empty:
        return "auto"

    # Fechas reales
    if any(isinstance(v, (datetime.datetime, datetime.date)) for v in non_empty):
        return "date"
    if "FECHA" in h_norm:
        return "date"

    # Cadenas numéricas con ceros a la izquierda -> código texto
    for v in non_empty:
        if isinstance(v, str):
            s = v.strip()
            if len(s) >= 2 and s.isdigit() and s.startswith("0"):
                return "code"

    # Valores numéricos
    numeric_vals = [v for v in non_empty if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if len(numeric_vals) >= max(1, int(len(non_empty) * 0.8)):
        money_keywords = (
            "APORTE", "COFINAN", "COSTO", "MONTO", "PRESUPUESTO",
            "TOTAL", "GASTO", "S/", "SOLES", "IMPORTE", "MONC", "BIENES", "SERVICIO", "PERSONAL"
        )
        int_keywords = ("EMPLEO", "PARTICIPANTE", "DIAS", "PLAZO", "N°", "NRO", "CANTIDAD", "VERSION", "ORDEN")
        if any(k in h_norm for k in money_keywords) and not any(k in h_norm for k in ("EMPLEO", "PARTICIPANTE", "DIAS")):
            return "currency"
        if any(k in h_norm for k in int_keywords):
            return "integer"
        if any(isinstance(v, float) and not float(v).is_integer() for v in numeric_vals):
            return "currency"
        return "integer"

    return "text"


def serialize_cell_value(val: Any) -> Any:
    """Convierte un valor de celda a una representación JSON limpia para la vista previa."""
    if val is None:
        return ""
    if isinstance(val, datetime.datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%d/%m/%Y")
        return val.strftime("%d/%m/%Y %H:%M")
    if isinstance(val, datetime.date):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, bool):
        return "SÍ" if val else "NO"
    return val


def _detect_header_and_title(
    top_rows: list[list[Any]],
    merged_ranges: list[tuple[int, int, int, int]],
) -> dict[str, Any]:
    """Detecta fila(s) de encabezado, encabezados agrupados y posible título superior."""
    if not top_rows:
        return {
            "header_rows": [1],
            "data_start_row": 2,
            "detected_title": "",
            "columns": [],
        }

    max_col = max((len(r) for r in top_rows), default=0)

    header_top_row = 1
    detected_title = ""

    title_candidates: list[tuple[int, str]] = []
    for idx, row in enumerate(top_rows, start=1):
        non_empty = [v for v in row if v is not None and str(v).strip() != ""]
        str_cells = [v for v in non_empty if isinstance(v, str)]

        if len(non_empty) == 1 and isinstance(non_empty[0], str) and len(non_empty[0].strip()) >= 15:
            title_candidates.append((idx, non_empty[0].strip()))
            continue

        if len(str_cells) >= 2:
            header_top_row = idx
            break

    for r_idx, text in title_candidates:
        if r_idx < header_top_row:
            detected_title = text
            break

    horiz_merges_in_top = [
        (r1, c1, r2, c2)
        for (r1, c1, r2, c2) in merged_ranges
        if r1 == header_top_row and r2 == header_top_row and c2 > c1
    ]
    vert_merges_in_top = [
        (r1, c1, r2, c2)
        for (r1, c1, r2, c2) in merged_ranges
        if r1 == header_top_row and r2 == header_top_row + 1
    ]

    has_two_row_header = False
    if (horiz_merges_in_top or vert_merges_in_top) and header_top_row < len(top_rows):
        sub_row = top_rows[header_top_row]
        sub_non_empty = [v for v in sub_row if v is not None and str(v).strip() != ""]
        if sub_non_empty and all(isinstance(v, str) for v in sub_non_empty):
            has_two_row_header = True

    top_row_vals = top_rows[header_top_row - 1] if header_top_row - 1 < len(top_rows) else []
    sub_row_vals = top_rows[header_top_row] if (has_two_row_header and header_top_row < len(top_rows)) else []

    col_group_map: dict[int, str] = {}
    for (r1, c1, r2, c2) in horiz_merges_in_top:
        grp_val = top_row_vals[c1 - 1] if c1 - 1 < len(top_row_vals) else None
        grp_text = clean_header_display(grp_val).replace("\n", " ")
        if grp_text:
            for c in range(c1, c2 + 1):
                col_group_map[c] = grp_text

    columns = []
    for c in range(1, max_col + 1):
        top_v = top_row_vals[c - 1] if c - 1 < len(top_row_vals) else None
        sub_v = sub_row_vals[c - 1] if c - 1 < len(sub_row_vals) else None

        top_str = clean_header_display(top_v)
        sub_str = clean_header_display(sub_v)
        group_str = col_group_map.get(c, "")

        if has_two_row_header:
            if group_str:
                orig_header = sub_str or top_str
            elif sub_str and not top_str:
                orig_header = sub_str
            elif top_str and sub_str:
                group_str = top_str.replace("\n", " ")
                orig_header = sub_str
            else:
                orig_header = top_str
        else:
            orig_header = top_str

        columns.append({
            "col_index": c,
            "original_header_raw": orig_header,
            "original_header": re.sub(r"\s+", " ", orig_header).strip(),
            "detected_group": group_str,
        })

    header_rows = [header_top_row, header_top_row + 1] if has_two_row_header else [header_top_row]
    data_start_row = header_rows[-1] + 1

    return {
        "header_rows": header_rows,
        "data_start_row": data_start_row,
        "detected_title": detected_title,
        "columns": columns,
    }


def _xlrd_color_hex(book: Any, color_idx: int) -> str | None:
    try:
        rgb = book.colour_map.get(color_idx)
        if rgb and len(rgb) == 3:
            return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"
    except Exception:
        pass
    return None


def _read_xls_binary_sheet_rows(xls_path: str, sheet_name: str | None = None) -> dict[str, Any]:
    """Lee un archivo binario legacy .xls usando xlrd preservando estilos, anchos, alturas y combinaciones."""
    import xlrd
    from openpyxl.utils import get_column_letter

    try:
        book = xlrd.open_workbook(xls_path, formatting_info=True)
    except NotImplementedError:
        book = xlrd.open_workbook(xls_path, formatting_info=False)

    sheet_names = book.sheet_names()
    target_name = sheet_name if (sheet_name and sheet_name in sheet_names) else sheet_names[0]
    sh = book.sheet_by_name(target_name)

    has_fmt = bool(getattr(book, "formatting_info", False))
    styles_map: dict[str, dict[str, Any]] = {}
    cell_styles: dict[tuple[int, int], str] = {}
    col_widths: dict[int, float] = {}
    hidden_cols: set[int] = set()
    row_heights: dict[int, float] = {}
    hidden_rows: set[int] = set()
    merged_ranges: list[tuple[int, int, int, int]] = []
    freeze_panes: str | None = None

    if has_fmt:
        for (r1, r2, c1, c2) in getattr(sh, "merged_cells", []):
            merged_ranges.append((r1 + 1, c1 + 1, r2, c2))
        for c_idx, cinfo in getattr(sh, "colinfo_map", {}).items():
            if getattr(cinfo, "width", 0) > 0:
                col_widths[c_idx + 1] = max(4.0, cinfo.width / 256.0)
            if getattr(cinfo, "hidden", 0):
                hidden_cols.add(c_idx + 1)
        for r_idx, rinfo in getattr(sh, "rowinfo_map", {}).items():
            if getattr(rinfo, "height", 0) > 0:
                row_heights[r_idx + 1] = rinfo.height / 20.0
            if getattr(rinfo, "hidden", 0):
                hidden_rows.add(r_idx + 1)
        if getattr(sh, "has_pane_record", False):
            v_split = getattr(sh, "vert_split_pos", 0) or 0
            h_split = getattr(sh, "horz_split_pos", 0) or 0
            if v_split > 0 or h_split > 0:
                freeze_panes = f"{get_column_letter(v_split + 1)}{h_split + 1}"

        horiz_map = {1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify"}
        vert_map = {0: "top", 1: "center", 2: "bottom"}
        for xf_idx, xf in enumerate(getattr(book, "xf_list", [])):
            s_dict: dict[str, Any] = {}
            try:
                fnt = book.font_list[xf.font_index]
                f_info: dict[str, Any] = {
                    "name": fnt.name,
                    "size": max(6.0, fnt.height / 20.0),
                    "bold": bool(fnt.bold),
                    "italic": bool(fnt.italic),
                }
                fc = _xlrd_color_hex(book, fnt.colour_index)
                if fc:
                    f_info["color"] = fc
                s_dict["font"] = f_info
            except Exception:
                pass
            try:
                if xf.background.fill_pattern > 0:
                    bg = _xlrd_color_hex(book, xf.background.pattern_colour_index)
                    if bg:
                        s_dict["fill"] = {"color": bg}
            except Exception:
                pass
            try:
                al = xf.alignment
                a_info: dict[str, Any] = {}
                if al.hor_align in horiz_map:
                    a_info["horizontal"] = horiz_map[al.hor_align]
                if al.vert_align in vert_map:
                    a_info["vertical"] = vert_map[al.vert_align]
                if al.text_wrapped:
                    a_info["wrap_text"] = True
                if a_info:
                    s_dict["alignment"] = a_info
            except Exception:
                pass
            try:
                fmt_obj = book.format_map.get(xf.format_key)
                if fmt_obj and fmt_obj.format_str and fmt_obj.format_str != "General":
                    s_dict["number_format"] = fmt_obj.format_str
            except Exception:
                pass
            styles_map[f"xf_{xf_idx}"] = s_dict

    all_rows: list[list[Any]] = []
    for r in range(sh.nrows):
        row_vals = []
        for c in range(sh.ncols):
            cell = sh.cell(r, c)
            val = cell.value
            if cell.ctype == xlrd.XL_CELL_DATE:
                try:
                    dt_tuple = xlrd.xldate_as_tuple(val, book.datemode)
                    val = datetime.datetime(*dt_tuple)
                except Exception:
                    pass
            elif cell.ctype == xlrd.XL_CELL_EMPTY:
                val = None
            elif cell.ctype == xlrd.XL_CELL_NUMBER and float(val).is_integer():
                val = int(val)
            row_vals.append(val)
            if has_fmt:
                xf_idx = sh.cell_xf_index(r, c)
                if xf_idx is not None:
                    cell_styles[(r + 1, c + 1)] = f"xf_{xf_idx}"
        all_rows.append(row_vals)

    return {
        "source_format": "xls_binary",
        "sheet_names": sheet_names,
        "sheet_name": target_name,
        "all_rows": all_rows,
        "merged_ranges": merged_ranges,
        "styles_map": styles_map,
        "cell_styles": cell_styles,
        "col_widths": col_widths,
        "hidden_cols": hidden_cols,
        "row_heights": row_heights,
        "hidden_rows": hidden_rows,
        "freeze_panes": freeze_panes,
    }


def load_full_raw_sheet(
    file_path: str,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    """Carga todas las filas crudas (incluidos encabezados y pie) para formatos .xls y XML/HTML."""
    fmt = detect_file_format(file_path)
    if fmt == "xls_binary":
        return _read_xls_binary_sheet_rows(file_path, sheet_name=sheet_name)
    if fmt in ("spreadsheetml", "xml_tabular", "html_table"):
        return read_xml_or_html_file(file_path, sheet_name=sheet_name)
    raise ValueError(f"load_full_raw_sheet solo aplica a .xls o XML/HTML (detectado: {fmt})")


def inspect_excel_file(
    file_path: str,
    sheet_name: str | None = None,
    preview_limit: int = 50,
) -> dict[str, Any]:
    """Analiza un archivo Excel (.xlsx, .xls) o XML de Excel (.xml) y retorna metadatos, todas las columnas y vista previa."""
    source_format = detect_file_format(file_path)

    if source_format == "xlsx":
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            sheet_names = list(wb.sheetnames)
            if sheet_name and sheet_name in sheet_names:
                active_sheet_name = sheet_name
            else:
                active_sheet_name = wb.active.title
            sheet_index = sheet_names.index(active_sheet_name)
            ws = wb[active_sheet_name]

            merged_ranges = _extract_merged_ranges_fast(file_path, sheet_index)

            top_rows: list[list[Any]] = []
            raw_data_rows: list[list[Any]] = []
            header_info = None
            data_start_row = 2
            total_sheet_rows = 0

            for r_idx, row_tuple in enumerate(ws.iter_rows(values_only=True), start=1):
                total_sheet_rows = r_idx
                row_list = list(row_tuple)
                if r_idx <= 20:
                    top_rows.append(row_list)
                if r_idx == 20:
                    header_info = _detect_header_and_title(top_rows, merged_ranges)
                    data_start_row = header_info["data_start_row"]
                    raw_data_rows = [r for r in top_rows[data_start_row - 1 :]]
                elif r_idx > 20:
                    raw_data_rows.append(row_list)

            if header_info is None:
                header_info = _detect_header_and_title(top_rows, merged_ranges)
                data_start_row = header_info["data_start_row"]
                raw_data_rows = [r for r in top_rows[data_start_row - 1 :]]
        finally:
            wb.close()
    else:
        raw_sheet = load_full_raw_sheet(file_path, sheet_name=sheet_name)
        sheet_names = raw_sheet["sheet_names"]
        active_sheet_name = raw_sheet["sheet_name"]
        merged_ranges = raw_sheet["merged_ranges"]
        all_rows = raw_sheet["all_rows"]
        total_sheet_rows = len(all_rows)
        top_rows = all_rows[:20]
        header_info = _detect_header_and_title(top_rows, merged_ranges)
        data_start_row = header_info["data_start_row"]
        raw_data_rows = all_rows[data_start_row - 1 :]

    # Filtrar filas de datos: detener en fila TOTAL y saltar filas completamente vacías
    data_rows: list[list[Any]] = []
    data_row_excel_indices: list[int] = []
    has_total_row = False

    for offset, r_vals in enumerate(raw_data_rows):
        excel_row_num = data_start_row + offset
        if _is_total_row(r_vals):
            has_total_row = True
            break
        if _is_row_empty(r_vals):
            continue
        data_rows.append(r_vals)
        data_row_excel_indices.append(excel_row_num)

    # Conservar TODOS los encabezados detectados (solo descartar columnas sin encabezado Y sin ningún dato)
    raw_cols = header_info["columns"]
    sample_check_rows = data_rows[:250]
    valid_columns = []
    for col in raw_cols:
        c_idx = col["col_index"]
        has_header = bool(col["original_header"])
        sample_vals = []
        has_any_data = False
        for r in sample_check_rows:
            v = r[c_idx - 1] if c_idx - 1 < len(r) else None
            if v is not None and str(v).strip() != "":
                has_any_data = True
                if len(sample_vals) < 10:
                    sample_vals.append(v)

        if not has_header and not has_any_data:
            continue

        header_label = col["original_header"] or f"COLUMNA_{c_idx}"
        inferred_fmt = _infer_column_format(header_label, sample_vals)
        valid_columns.append({
            "col_index": c_idx,
            "original_header": header_label,
            "original_header_raw": col["original_header_raw"] or header_label,
            "detected_group": col["detected_group"],
            "inferred_format": inferred_fmt,
            "sample_values": [serialize_cell_value(v) for v in sample_vals[:3]],
        })

    preview_rows: list[dict[str, Any]] = []
    for r_vals in data_rows[:preview_limit]:
        row_obj: dict[str, Any] = {}
        for col in valid_columns:
            c_idx = col["col_index"]
            v = r_vals[c_idx - 1] if c_idx - 1 < len(r_vals) else None
            row_obj[str(c_idx)] = serialize_cell_value(v)
        preview_rows.append(row_obj)

    # Calcular sumas exactas por columna numérica sobre el 100% de registros para KPIs precisos en vista previa
    column_sums: dict[str, float] = {}
    for col in valid_columns:
        if col["inferred_format"] in ("currency", "integer"):
            c_idx = col["col_index"]
            s_val = 0.0
            for r_vals in data_rows:
                v = r_vals[c_idx - 1] if c_idx - 1 < len(r_vals) else None
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    s_val += float(v)
            column_sums[str(c_idx)] = round(s_val, 2)

    return {
        "file_name": os.path.basename(file_path),
        "source_format": source_format,
        "source_format_label": FORMAT_LABELS.get(source_format, source_format),
        "sheet_names": sheet_names,
        "sheet_name": active_sheet_name,
        "total_sheet_rows": total_sheet_rows,
        "header_rows": header_info["header_rows"],
        "data_start_row": data_start_row,
        "data_end_row": data_row_excel_indices[-1] if data_row_excel_indices else data_start_row - 1,
        "total_records": len(data_rows),
        "has_total_row": has_total_row,
        "detected_title": header_info["detected_title"],
        "total_columns": len(valid_columns),
        "columns": valid_columns,
        "preview_rows": preview_rows,
        "column_sums": column_sums,
    }


def load_source_data_rows(
    file_path: str,
    sheet_name: str | None = None,
) -> tuple[dict[str, Any], list[list[Any]], dict[str, Any] | None]:
    """Carga metadatos completos y TODAS las filas de datos para exportación.

    Retorna (meta, data_rows, raw_sheet_or_none).
    Para archivos .xls/XML/HTML retorna también raw_sheet para construir la Hoja 1 ORIGINAL sin doble lectura.
    """
    source_format = detect_file_format(file_path)
    raw_sheet: dict[str, Any] | None = None

    if source_format == "xlsx":
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            sheet_names = list(wb.sheetnames)
            active_sheet_name = sheet_name if (sheet_name and sheet_name in sheet_names) else wb.active.title
            sheet_index = sheet_names.index(active_sheet_name)
            ws = wb[active_sheet_name]
            merged_ranges = _extract_merged_ranges_fast(file_path, sheet_index)

            top_rows: list[list[Any]] = []
            raw_data_rows: list[list[Any]] = []
            header_info = None
            data_start_row = 2

            for r_idx, row_tuple in enumerate(ws.iter_rows(values_only=True), start=1):
                row_list = list(row_tuple)
                if r_idx <= 20:
                    top_rows.append(row_list)
                if r_idx == 20:
                    header_info = _detect_header_and_title(top_rows, merged_ranges)
                    data_start_row = header_info["data_start_row"]
                    raw_data_rows = [r for r in top_rows[data_start_row - 1 :]]
                elif r_idx > 20:
                    raw_data_rows.append(row_list)

            if header_info is None:
                header_info = _detect_header_and_title(top_rows, merged_ranges)
                data_start_row = header_info["data_start_row"]
                raw_data_rows = [r for r in top_rows[data_start_row - 1 :]]
        finally:
            wb.close()
    else:
        raw_sheet = load_full_raw_sheet(file_path, sheet_name=sheet_name)
        all_rows = raw_sheet["all_rows"]
        header_info = _detect_header_and_title(all_rows[:20], raw_sheet["merged_ranges"])
        data_start_row = header_info["data_start_row"]
        raw_data_rows = all_rows[data_start_row - 1 :]
        active_sheet_name = raw_sheet["sheet_name"]

    data_rows: list[list[Any]] = []
    for r_vals in raw_data_rows:
        if _is_total_row(r_vals):
            break
        if _is_row_empty(r_vals):
            continue
        data_rows.append(r_vals)

    meta = {
        "source_format": source_format,
        "sheet_name": active_sheet_name,
        "header_rows": header_info["header_rows"],
        "data_start_row": data_start_row,
        "detected_title": header_info["detected_title"],
        "total_records": len(data_rows),
    }
    return meta, data_rows, raw_sheet
