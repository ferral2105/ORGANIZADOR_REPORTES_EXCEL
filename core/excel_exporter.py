"""Generador de archivo Excel REPORTE_ORGANIZADO.xlsx con estructura obligatoria de 2 hojas:

- HOJA 1: ORIGINAL       (copia íntegra e intacta del archivo cargado por el usuario)
- HOJA 2: REPORTE FINAL  (presentación institucional Programa Llamkasun Perú con
                          encabezados individuales de una sola fila sin celdas combinadas,
                          fondo azul oscuro, texto blanco negrita centrado, filtros Excel
                          directos, resumen opcional de KPIs, formatos S/, alturas automáticas
                          y configuración completa de impresión)
"""

from __future__ import annotations

import datetime
import math
import os
from typing import Any

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

from core.excel_reader import load_source_data_rows, normalize_header_key


FONT_FAMILY = "Calibri"

DEFAULT_GROUP_HEADERS: dict[str, str] = {
    "DEPARTAMENTO": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
    "PROVINCIA": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
    "DISTRITO": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
}

GROUP_DISPLAY_ALIASES: dict[str, str] = {
    "UBICACION": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
    "UBICACIÓN": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
    "UBICACION GEOGRAFICA DEL PROYECTO": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
}


def _resolve_default_group(original_header: str, final_header: str, raw_group: str = "") -> str:
    g_str = str(raw_group or "").strip()
    if g_str:
        norm_g = normalize_header_key(g_str)
        return GROUP_DISPLAY_ALIASES.get(norm_g, g_str)
    for candidate in (final_header, original_header):
        norm = normalize_header_key(candidate)
        if norm in DEFAULT_GROUP_HEADERS:
            return DEFAULT_GROUP_HEADERS[norm]
    return ""

THEMES: dict[str, dict[str, str]] = {
    "llamkasun": {
        "name": "Institucional Llamkasun Perú (Azul Oficial)",
        "banner_fill": "1B365D",
        "banner_font": "FFFFFF",
        "subtitle_fill": "EDF2F7",
        "subtitle_font": "1E293B",
        "group_header_fill": "1B365D",
        "group_header_font": "FFFFFF",
        "sub_header_fill": "1B365D",
        "sub_header_font": "FFFFFF",
        "single_header_fill": "1B365D",
        "single_header_font": "FFFFFF",
        "header_border": "94A3B8",
        "accent_border": "1B365D",
        "data_border": "D8E1EB",
        "zebra_fill": "F5F8FC",
        "kpi_label_fill": "E8EFF7",
        "kpi_label_font": "1B365D",
        "kpi_value_fill": "FFFFFF",
        "kpi_value_font": "0F2C59",
        "total_fill": "E2ECF7",
        "total_font": "0F2C59",
    },
    "azul": {
        "name": "Azul Ejecutivo Profundo",
        "banner_fill": "0F2C59",
        "banner_font": "FFFFFF",
        "subtitle_fill": "EBF1F8",
        "subtitle_font": "0F2C59",
        "group_header_fill": "0F2C59",
        "group_header_font": "FFFFFF",
        "sub_header_fill": "0F2C59",
        "sub_header_font": "FFFFFF",
        "single_header_fill": "0F2C59",
        "single_header_font": "FFFFFF",
        "header_border": "7B93B2",
        "accent_border": "0F2C59",
        "data_border": "D5DEE8",
        "zebra_fill": "F4F7FB",
        "kpi_label_fill": "E3ECF7",
        "kpi_label_font": "0F2C59",
        "kpi_value_fill": "FFFFFF",
        "kpi_value_font": "0F2C59",
        "total_fill": "D9E5F2",
        "total_font": "0F2C59",
    },
    "gris": {
        "name": "Gris Corporativo Sobrio",
        "banner_fill": "1E293B",
        "banner_font": "FFFFFF",
        "subtitle_fill": "F1F5F9",
        "subtitle_font": "334155",
        "group_header_fill": "334155",
        "group_header_font": "FFFFFF",
        "sub_header_fill": "334155",
        "sub_header_font": "FFFFFF",
        "single_header_fill": "334155",
        "single_header_font": "FFFFFF",
        "header_border": "94A3B8",
        "accent_border": "1E293B",
        "data_border": "DCE3EC",
        "zebra_fill": "F8FAFC",
        "kpi_label_fill": "EDF2F7",
        "kpi_label_font": "334155",
        "kpi_value_fill": "FFFFFF",
        "kpi_value_font": "0F172A",
        "total_fill": "E2E8F0",
        "total_font": "0F172A",
    },
    "verde_claro": {
        "name": "Verde Claro",
        "banner_fill": "B7E4C7",
        "banner_font": "1B4332",
        "subtitle_fill": "EDF7F0",
        "subtitle_font": "1B4332",
        "group_header_fill": "A8D5BA",
        "group_header_font": "1B4332",
        "sub_header_fill": "A8D5BA",
        "sub_header_font": "1B4332",
        "single_header_fill": "A8D5BA",
        "single_header_font": "1B4332",
        "header_border": "A3B8AB",
        "accent_border": "52B788",
        "data_border": "DCE4DF",
        "zebra_fill": "F2FAF4",
        "kpi_label_fill": "D8F3DC",
        "kpi_label_font": "1B4332",
        "kpi_value_fill": "FFFFFF",
        "kpi_value_font": "1B4332",
        "total_fill": "CBEAD6",
        "total_font": "1B4332",
    },
    "plomo_claro": {
        "name": "Plomo Claro",
        "banner_fill": "CFD6DF",
        "banner_font": "1E293B",
        "subtitle_fill": "EEF1F5",
        "subtitle_font": "1E293B",
        "group_header_fill": "C5CDD8",
        "group_header_font": "1E293B",
        "sub_header_fill": "C5CDD8",
        "sub_header_font": "1E293B",
        "single_header_fill": "C5CDD8",
        "single_header_font": "1E293B",
        "header_border": "AEB7C2",
        "accent_border": "64748B",
        "data_border": "DDE2E8",
        "zebra_fill": "F5F7FA",
        "kpi_label_fill": "E5E9F0",
        "kpi_label_font": "1E293B",
        "kpi_value_fill": "FFFFFF",
        "kpi_value_font": "1E293B",
        "total_fill": "D8DFE8",
        "total_font": "1E293B",
    },
}


def _make_border(color: str, style: str = "thin") -> Border:
    side = Side(border_style=style, color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def _create_original_workbook_from_raw_rows(raw_sheet: dict[str, Any]) -> openpyxl.Workbook:
    """Reconstruye fielmente la hoja ORIGINAL conservando valores, estilos, anchos, alturas, combinaciones y filtros."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ORIGINAL"

    all_rows: list[list[Any]] = raw_sheet.get("all_rows") or []
    merged_ranges: list[tuple[int, int, int, int]] = raw_sheet.get("merged_ranges") or []
    styles_map: dict[str, dict[str, Any]] = raw_sheet.get("styles_map") or {}
    cell_styles: dict[tuple[int, int], str] = raw_sheet.get("cell_styles") or {}
    col_widths: dict[int, float] = raw_sheet.get("col_widths") or {}
    hidden_cols: set[int] = set(raw_sheet.get("hidden_cols") or ())
    row_heights: dict[int, float] = raw_sheet.get("row_heights") or {}
    hidden_rows: set[int] = set(raw_sheet.get("hidden_rows") or ())
    auto_filter_ref: str | None = raw_sheet.get("auto_filter")
    freeze_panes_ref: str | None = raw_sheet.get("freeze_panes")
    orientation_opt: str | None = raw_sheet.get("orientation")

    # Precompilar objetos de estilo openpyxl por StyleID para alto rendimiento
    compiled_styles: dict[str, dict[str, Any]] = {}
    for sid, sdef in styles_map.items():
        c_entry: dict[str, Any] = {}
        if "font" in sdef:
            f = sdef["font"]
            c_entry["font"] = Font(
                name=f.get("name") or FONT_FAMILY,
                size=f.get("size") or 11,
                bold=bool(f.get("bold", False)),
                italic=bool(f.get("italic", False)),
                color=f.get("color"),
            )
        if "fill" in sdef and sdef["fill"].get("color"):
            fc = sdef["fill"]["color"]
            c_entry["fill"] = PatternFill(start_color=fc, end_color=fc, fill_type="solid")
        if "alignment" in sdef:
            a = sdef["alignment"]
            h_val = a.get("horizontal")
            v_val = a.get("vertical")
            valid_h = h_val if h_val in ("general", "left", "center", "right", "fill", "justify") else None
            valid_v = v_val if v_val in ("top", "center", "bottom", "justify") else None
            c_entry["alignment"] = Alignment(
                horizontal=valid_h,
                vertical=valid_v,
                wrap_text=bool(a.get("wrap_text", False)),
            )
        if "borders" in sdef:
            b_sides: dict[str, Side] = {}
            for pos, binfo in sdef["borders"].items():
                b_sides[pos] = Side(border_style=binfo.get("style", "thin"), color=binfo.get("color", "000000"))
            c_entry["border"] = Border(**b_sides)
        if "number_format" in sdef:
            c_entry["number_format"] = sdef["number_format"]
        compiled_styles[sid] = c_entry

    max_cols = 0
    for r_idx, row_vals in enumerate(all_rows, start=1):
        ws.append(row_vals)
        if len(row_vals) > max_cols:
            max_cols = len(row_vals)
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            sid = cell_styles.get((r_idx, c_idx))
            if sid and sid in compiled_styles:
                cs = compiled_styles[sid]
                if "font" in cs:
                    cell.font = cs["font"]
                if "fill" in cs:
                    cell.fill = cs["fill"]
                if "alignment" in cs:
                    cell.alignment = cs["alignment"]
                if "border" in cs:
                    cell.border = cs["border"]
                if "number_format" in cs:
                    cell.number_format = cs["number_format"]

            if isinstance(val, (datetime.datetime, datetime.date)):
                if cell.number_format == "General":
                    cell.number_format = "dd/mm/yyyy"
            elif isinstance(val, str):
                s = val.strip()
                if len(s) >= 2 and s[0] == "0" and s.isdigit():
                    cell.number_format = "@"

    # Anchos de columna originales (y ajuste legible si el XML/HTML origen no especificó <Column ss:Width>)
    for c_idx in range(1, max_cols + 1):
        col_letter = get_column_letter(c_idx)
        dim = ws.column_dimensions[col_letter]
        if c_idx in col_widths:
            dim.width = col_widths[c_idx]
        else:
            sample_max = 10
            for r_sample in all_rows[:50]:
                if c_idx - 1 < len(r_sample) and r_sample[c_idx - 1] is not None:
                    txt = str(r_sample[c_idx - 1])
                    sample_max = max(sample_max, min(44, len(txt)))
            dim.width = min(48.0, max(12.0, float(sample_max) + 4.0))
        if c_idx in hidden_cols:
            dim.hidden = True

    for r_idx, r_h in row_heights.items():
        ws.row_dimensions[r_idx].height = r_h
    for r_idx in hidden_rows:
        ws.row_dimensions[r_idx].hidden = True

    for (r1, c1, r2, c2) in merged_ranges:
        try:
            ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        except Exception:
            pass

    if auto_filter_ref:
        try:
            ws.auto_filter.ref = auto_filter_ref
        except Exception:
            pass
    if freeze_panes_ref:
        try:
            ws.freeze_panes = freeze_panes_ref
        except Exception:
            pass
    if orientation_opt in ("landscape", "portrait"):
        ws.page_setup.orientation = (
            ws.ORIENTATION_LANDSCAPE if orientation_opt == "landscape" else ws.ORIENTATION_PORTRAIT
        )

    return wb


def _should_preserve_as_text_code(value: Any, fmt: str) -> bool:
    if fmt == "code":
        return True
    if isinstance(value, str):
        s = value.strip()
        if len(s) >= 2 and s.isdigit() and s.startswith("0"):
            return True
    return False


def _is_empty_cell(val: Any) -> bool:
    return val is None or (isinstance(val, str) and val == "")


def _infer_institutional_title(source_path: str, detected_title: str, data_rows: list[list[Any]]) -> str:
    """Sugiere el título institucional cuando el encabezado superior está activo y el usuario no ingresó uno personalizado."""
    if detected_title and detected_title.strip():
        return detected_title.strip()

    fname_norm = normalize_header_key(os.path.basename(source_path))
    if "PIR" in fname_norm or "PI)" in fname_norm or "INVERSION" in fname_norm:
        return "REPORTE DE PROYECTOS DE INVERSIÓN"
    if "AII" in fname_norm:
        return "REPORTE DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA"

    # Inspeccionar primeras filas para detectar si corresponde a AII (limpieza/mantenimiento) o PI
    sample_text = " ".join(
        str(cell)
        for row in data_rows[:10]
        for cell in row[:15]
        if isinstance(cell, str) and len(cell) > 25
    )
    sample_norm = normalize_header_key(sample_text)
    if "LIMPIEZA, MANTENIMIENTO" in sample_norm or "ACTIVIDAD DE INTERVENCION" in sample_norm:
        return "REPORTE DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA"
    if "MEJORAMIENTO DEL SERVICIO" in sample_norm or "CREACION DEL SERVICIO" in sample_norm:
        return "REPORTE DE PROYECTOS DE INVERSIÓN"

    return "REPORTE DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA / PROYECTOS DE INVERSIÓN"


def _estimate_col_width(
    header_text: str,
    group_text: str,
    sample_values: list[Any],
    fmt: str,
    configured_width: int | float | None,
) -> float:
    """Calcula un ancho equilibrado contemplando espacio para la flecha de AutoFilter y legibilidad."""
    h_norm = normalize_header_key(header_text)

    if "NOMBRE DEL PROYECTO" in h_norm or "AT_TXTNOMPRO" in h_norm:
        return 54.0
    if "ORGANISMO PROPONENTE" in h_norm or "OP_NOMBRE" in h_norm:
        return 30.0
    if h_norm in {"N°", "N", "NRO"}:
        return 7.5

    if configured_width and isinstance(configured_width, (int, float)) and configured_width > 0:
        # Garantizar margen adicional para flecha de filtro y formato S/
        base_w = float(configured_width)
        if fmt == "currency":
            return max(base_w, 21.0)
        if fmt == "code":
            return max(base_w, 15.0)
        return max(base_w, 13.0)

    lines = [line.strip() for line in str(header_text or "").split("\n") if line.strip()]
    max_header_len = max((len(line) for line in lines), default=10)

    max_data_len = 0
    for v in sample_values[:80]:
        if _is_empty_cell(v):
            continue
        if isinstance(v, (int, float)) and fmt == "currency":
            s = f"S/ {v:,.2f}"
        elif isinstance(v, (datetime.datetime, datetime.date)):
            s = "00/00/0000"
        else:
            s = str(v).strip()
        if len(s) > max_data_len:
            max_data_len = len(s)

    if max_data_len > 70:
        return 52.0
    if max_data_len > 42:
        return 34.0

    # Margen +5 para que los encabezados + botón de AutoFilter nunca queden cortados
    header_need = min(max_header_len + 5, 28)
    data_need = min(max_data_len + 4, 40)
    desired = max(header_need, data_need)

    if fmt == "currency":
        desired = max(desired, 21)
    elif fmt == "code":
        desired = max(desired, 15)
    elif fmt == "integer":
        desired = max(desired, 15)
    elif fmt == "date":
        desired = max(desired, 15)

    return float(max(12, min(desired, 54)))


def _estimate_wrapped_lines(text: str, col_width: float) -> int:
    if not text:
        return 1
    usable_chars = max(int(col_width - 3.2), 8)
    total_lines = 0
    for paragraph in str(text).split("\n"):
        p = paragraph.strip()
        if not p:
            total_lines += 1
        else:
            total_lines += max(1, math.ceil(len(p) / usable_chars))
    return total_lines


def _detect_kpi_columns(
    output_cols: list[dict[str, Any]],
    data_rows: list[list[Any]],
) -> list[dict[str, Any]]:
    """Identifica las columnas exportadas aplicables al resumen de indicadores KPI encima de la tabla."""
    # Determinar una columna 100% poblada para SUBTOTAL(3, ...) en Total de registros
    best_count_col_idx: int | None = None
    if data_rows:
        for idx, col_cfg in enumerate(output_cols):
            if col_cfg["is_correlativo"]:
                best_count_col_idx = idx + 1
                break
            src_idx = col_cfg["col_index"] - 1
            if all(
                0 <= src_idx < len(r) and not _is_empty_cell(r[src_idx])
                for r in data_rows
            ):
                best_count_col_idx = idx + 1
                break

    kpis: list[dict[str, Any]] = [
        {
            "key": "total_registros",
            "label": "TOTAL DE REGISTROS",
            "col_pos": best_count_col_idx,
            "kind": "count",
            "number_format": "#,##0",
            "value_preview": len(data_rows),
        }
    ]

    def _find_metric_col(matcher) -> tuple[int, float] | None:
        for idx, col_cfg in enumerate(output_cols):
            if col_cfg["is_correlativo"]:
                continue
            orig_norm = normalize_header_key(col_cfg["original_header"])
            fin_norm = normalize_header_key(col_cfg["final_header"])
            if matcher(orig_norm, fin_norm, col_cfg["format"]):
                src_idx = col_cfg["col_index"] - 1
                total_sum = 0.0
                for r in data_rows:
                    v = r[src_idx] if 0 <= src_idx < len(r) else None
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        total_sum += float(v)
                return (idx + 1, total_sum)
        return None

    # Total aporte del Programa
    aporte = _find_metric_col(
        lambda o, f, fmt: (
            o in {"TOTALAPORTEPROGRAMA", "APORTEDELPROGRAMA"}
            or ("APORTE" in f and "PROGRAMA" in f)
        )
    )
    if aporte is not None:
        kpis.append({
            "key": "total_aporte",
            "label": "TOTAL APORTE DEL PROGRAMA",
            "col_pos": aporte[0],
            "kind": "sum_currency",
            "number_format": '"S/ "#,##0.00',
            "value_preview": round(aporte[1], 2),
        })

    # Total cofinanciamiento
    cofin = _find_metric_col(
        lambda o, f, fmt: (
            o in {"TOTALCOFINANCIADO", "COFINANCIAMIENTO"}
            or "COFINANCIAMIENTO" in f
            or "COFINANCIADO" in f
        )
    )
    if cofin is not None:
        kpis.append({
            "key": "total_cofinanciamiento",
            "label": "TOTAL COFINANCIAMIENTO",
            "col_pos": cofin[0],
            "kind": "sum_currency",
            "number_format": '"S/ "#,##0.00',
            "value_preview": round(cofin[1], 2),
        })

    # Total empleos programados
    empleos = _find_metric_col(
        lambda o, f, fmt: (
            o == "NUME_EMPLEOS_PROGRAMADOS"
            or "EMPLEO" in f
        )
    )
    if empleos is not None:
        kpis.append({
            "key": "total_empleos",
            "label": "TOTAL EMPLEOS PROGRAMADOS",
            "col_pos": empleos[0],
            "kind": "sum_integer",
            "number_format": "#,##0",
            "value_preview": int(round(empleos[1])),
        })

    return kpis


def _distribute_column_spans(total_cols: int, num_cards: int) -> list[tuple[int, int]]:
    """Distribuye equitativamente las columnas disponibles entre N tarjetas KPI (1-based inclusivo)."""
    base = total_cols // num_cards
    rem = total_cols % num_cards
    spans: list[tuple[int, int]] = []
    cur = 1
    for i in range(num_cards):
        width = base + (1 if i < rem else 0)
        spans.append((cur, cur + width - 1))
        cur += width
    return spans


def generate_organized_excel(
    source_path: str,
    output_path: str,
    selected_columns: list[dict[str, Any]],
    sheet_name: str | None = None,
    options: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Genera REPORTE_ORGANIZADO.xlsx con exactamente dos hojas: ORIGINAL y REPORTE FINAL."""
    if not selected_columns:
        raise ValueError("Debe seleccionar al menos una columna para generar el REPORTE FINAL.")

    opts = options or {}
    tema_key = str(opts.get("tema") or "llamkasun").strip().lower()
    theme = THEMES.get(tema_key, THEMES["llamkasun"])
    incluir_encabezado_superior = bool(opts.get("incluir_encabezado_superior", True))
    incluir_resumen_indicadores = bool(opts.get("incluir_resumen_indicadores", True))
    incluir_correlativo = bool(opts.get("incluir_correlativo", False))
    incluir_totales = bool(opts.get("incluir_totales", False))
    zebra_striping = bool(opts.get("zebra_striping", True))
    titulo_configurado = str(opts.get("titulo_reporte") or "").strip()

    # 1. Leer filas exactas de datos (valores evaluados de fórmulas si existen)
    meta, data_rows, raw_sheet = load_source_data_rows(source_path, sheet_name=sheet_name)
    source_sheet_name = meta["sheet_name"]
    source_format = meta["source_format"]

    # 2. Construir libro de salida conservando HOJA 1: ORIGINAL completamente intacta
    if source_format == "xlsx":
        wb = openpyxl.load_workbook(source_path, data_only=False)
        if source_sheet_name not in wb.sheetnames:
            source_sheet_name = wb.active.title

        for sname in list(wb.sheetnames):
            if sname != source_sheet_name:
                del wb[sname]

        ws_orig = wb[source_sheet_name]
        ws_orig.title = "ORIGINAL"
    else:
        assert raw_sheet is not None
        wb = _create_original_workbook_from_raw_rows(raw_sheet)

    # 3. Crear HOJA 2: REPORTE FINAL
    ws_final = wb.create_sheet(title="REPORTE FINAL")
    ws_final.views.sheetView[0].showGridLines = True

    output_cols: list[dict[str, Any]] = []
    if incluir_correlativo:
        output_cols.append({
            "is_correlativo": True,
            "col_index": None,
            "original_header": "N°",
            "final_header": "N°",
            "group": "",
            "format": "integer",
            "width": 7.5,
        })

    for col in selected_columns:
        orig_h = str(col.get("original_header") or "")
        final_h = str(col.get("final_header") or orig_h).strip()
        raw_group = str(col.get("group_header") or col.get("group") or "").strip()
        group_h = _resolve_default_group(orig_h, final_h, raw_group)
        output_cols.append({
            "is_correlativo": False,
            "col_index": int(col["col_index"]),
            "original_header": orig_h,
            "final_header": final_h,
            "group": group_h,
            "format": str(col.get("format") or "auto").strip().lower(),
            "width": col.get("width"),
        })

    total_out_cols = len(output_cols)
    last_col_letter = get_column_letter(total_out_cols)
    orientacion_opt = str(opts.get("orientacion") or "landscape").strip().lower()
    ajustar_una_pagina_ancho = bool(opts.get("ajustar_una_pagina_ancho", True))
    repetir_encabezados = bool(opts.get("repetir_encabezados", True))

    # Precalcular muestras por columna para anchos exactos antes de calcular alturas de fila
    col_samples: list[list[Any]] = [[] for _ in range(total_out_cols)]
    for rec_idx, src_row in enumerate(data_rows[:120], start=1):
        for out_idx, col_cfg in enumerate(output_cols):
            if col_cfg["is_correlativo"]:
                v = rec_idx
            else:
                s_idx = col_cfg["col_index"] - 1
                v = src_row[s_idx] if 0 <= s_idx < len(src_row) else None
            if not _is_empty_cell(v):
                col_samples[out_idx].append(v)

    col_widths: list[float] = []
    for out_idx, col_cfg in enumerate(output_cols):
        w = _estimate_col_width(
            col_cfg["final_header"],
            col_cfg["group"],
            col_samples[out_idx],
            col_cfg["format"],
            col_cfg.get("width"),
        )
        col_widths.append(w)
        ws_final.column_dimensions[get_column_letter(out_idx + 1)].width = w

    # Estilos sobrios e institucionales (Calibri uniforme)
    font_banner = Font(name=FONT_FAMILY, size=12, bold=True, color=theme["banner_font"])
    font_subtitle = Font(name=FONT_FAMILY, size=9.5, bold=False, color=theme["subtitle_font"])
    font_group_hdr = Font(name=FONT_FAMILY, size=9.5, bold=True, color=theme["group_header_font"])
    font_sub_hdr = Font(name=FONT_FAMILY, size=9.5, bold=True, color=theme["sub_header_font"])
    font_single_hdr = Font(name=FONT_FAMILY, size=9.5, bold=True, color=theme["single_header_font"])
    font_data = Font(name=FONT_FAMILY, size=9.5, bold=False, color="1E293B")
    font_total = Font(name=FONT_FAMILY, size=9.5, bold=True, color=theme["total_font"])
    font_kpi_label = Font(name=FONT_FAMILY, size=8.5, bold=True, color=theme["kpi_label_font"])
    font_kpi_val = Font(name=FONT_FAMILY, size=12, bold=True, color=theme["kpi_value_font"])

    fill_banner = PatternFill(start_color=theme["banner_fill"], end_color=theme["banner_fill"], fill_type="solid")
    fill_subtitle = PatternFill(start_color=theme["subtitle_fill"], end_color=theme["subtitle_fill"], fill_type="solid")
    fill_group_hdr = PatternFill(start_color=theme["group_header_fill"], end_color=theme["group_header_fill"], fill_type="solid")
    fill_sub_hdr = PatternFill(start_color=theme["sub_header_fill"], end_color=theme["sub_header_fill"], fill_type="solid")
    fill_single_hdr = PatternFill(start_color=theme["single_header_fill"], end_color=theme["single_header_fill"], fill_type="solid")
    fill_zebra = PatternFill(start_color=theme["zebra_fill"], end_color=theme["zebra_fill"], fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_kpi_label = PatternFill(start_color=theme["kpi_label_fill"], end_color=theme["kpi_label_fill"], fill_type="solid")
    fill_kpi_val = PatternFill(start_color=theme["kpi_value_fill"], end_color=theme["kpi_value_fill"], fill_type="solid")
    fill_total = PatternFill(start_color=theme["total_fill"], end_color=theme["total_fill"], fill_type="solid")

    border_hdr = _make_border(theme["header_border"], "thin")
    border_data = _make_border(theme["data_border"], "thin")
    border_subtitle = Border(
        bottom=Side(border_style="medium", color=theme["accent_border"]),
    )
    border_kpi_top = Border(
        top=Side(border_style="medium", color=theme["accent_border"]),
        left=Side(border_style="thin", color=theme["header_border"]),
        right=Side(border_style="thin", color=theme["header_border"]),
        bottom=Side(border_style="thin", color=theme["data_border"]),
    )
    border_kpi_bottom = Border(
        top=Side(border_style="thin", color=theme["data_border"]),
        left=Side(border_style="thin", color=theme["header_border"]),
        right=Side(border_style="thin", color=theme["header_border"]),
        bottom=Side(border_style="thin", color=theme["header_border"]),
    )
    border_total = Border(
        left=Side(border_style="thin", color=theme["header_border"]),
        right=Side(border_style="thin", color=theme["header_border"]),
        top=Side(border_style="medium", color=theme["accent_border"]),
        bottom=Side(border_style="double", color=theme["accent_border"]),
    )

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    current_row = 1

    # 4. Encabezado superior institucional (OPCIONAL — si se desactiva, no se inserta ninguna fila adicional)
    titulo_final = ""
    if incluir_encabezado_superior:
        titulo_base = "ORGANIZADOR DE REPORTES DE EXCEL"
        titulo_extra = titulo_configurado or _infer_institutional_title(
            source_path, meta.get("detected_title", ""), data_rows
        )
        titulo_final = (
            f"{titulo_base} — {titulo_extra}"
            if titulo_extra and titulo_extra.strip().upper() != titulo_base
            else titulo_base
        )
        profile_name = str(opts.get("profile_name") or "FORMATO RD").strip()
        fecha_gen = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")

        # Fila de logotipos oficiales (Llamkasun Perú + MTPE) manteniendo proporción original
        project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        logo_llamkasun_path = os.path.join(project_root, "assets", "logos", "logo_llamkasun.png")
        logo_mtpe_path = os.path.join(project_root, "assets", "logos", "logo_mtpe.png")
        has_any_logo = os.path.isfile(logo_llamkasun_path) or os.path.isfile(logo_mtpe_path)

        if has_any_logo:
            for c_pos in range(1, total_out_cols + 1):
                c_logo = ws_final.cell(row=current_row, column=c_pos)
                c_logo.fill = fill_white
                c_logo.border = border_subtitle
            if total_out_cols > 1:
                ws_final.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=total_out_cols)
            ws_final.row_dimensions[current_row].height = 56

            target_h_px = 46
            if os.path.isfile(logo_llamkasun_path):
                with PILImage.open(logo_llamkasun_path) as pil_im:
                    orig_w, orig_h = pil_im.size
                xl_llam = XLImage(logo_llamkasun_path)
                xl_llam.height = target_h_px
                xl_llam.width = max(1, round(target_h_px * orig_w / max(orig_h, 1)))
                ws_final.add_image(xl_llam, f"A{current_row}")

            if os.path.isfile(logo_mtpe_path):
                with PILImage.open(logo_mtpe_path) as pil_im:
                    orig_w, orig_h = pil_im.size
                xl_mtpe = XLImage(logo_mtpe_path)
                xl_mtpe.height = target_h_px
                xl_mtpe.width = max(1, round(target_h_px * orig_w / max(orig_h, 1)))
                mtpe_col = max(1, total_out_cols - 1) if total_out_cols >= 4 else total_out_cols
                ws_final.add_image(xl_mtpe, f"{get_column_letter(mtpe_col)}{current_row}")

            current_row += 1

        # Fila de título principal
        for c_pos in range(1, total_out_cols + 1):
            c_b = ws_final.cell(row=current_row, column=c_pos)
            c_b.fill = fill_banner
        c_title = ws_final.cell(row=current_row, column=1, value=titulo_final)
        c_title.font = font_banner
        c_title.alignment = align_left if total_out_cols >= 4 else align_center
        if total_out_cols > 1:
            ws_final.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=total_out_cols)
        total_table_width = sum(col_widths)
        title_lines = _estimate_wrapped_lines(titulo_final, max(total_table_width * 0.85, 45))
        ws_final.row_dimensions[current_row].height = max(30, title_lines * 18 + 10)
        current_row += 1

        # Fila de Formato seleccionado y Fecha de generación
        sub_text = f"Formato: {profile_name}   |   Programa: Llamkasun Perú · MTPE   |   Fecha de generación: {fecha_gen}"
        for c_pos in range(1, total_out_cols + 1):
            c_s = ws_final.cell(row=current_row, column=c_pos)
            c_s.fill = fill_subtitle
            c_s.border = border_subtitle
        c_sub = ws_final.cell(row=current_row, column=1, value=sub_text)
        c_sub.font = font_subtitle
        c_sub.alignment = align_left
        if total_out_cols > 1:
            ws_final.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=total_out_cols)
        ws_final.row_dimensions[current_row].height = 22
        current_row += 1

        # Separador discreto
        ws_final.row_dimensions[current_row].height = 8
        current_row += 1

    # 5. Reservar filas para sección opcional de Resumen e Indicadores KPI encima de la tabla
    kpis_detected = _detect_kpi_columns(output_cols, data_rows) if incluir_resumen_indicadores else []
    kpi_start_row: int | None = None
    kpi_stacked = False
    if incluir_resumen_indicadores and kpis_detected:
        kpi_start_row = current_row
        if total_out_cols >= len(kpis_detected):
            # Tarjetas horizontales en 2 filas (etiqueta + valor) + 1 fila separadora
            current_row += 3
        else:
            # Apilado limpio cuando hay muy pocas columnas seleccionadas
            kpi_stacked = True
            current_row += len(kpis_detected) + 1

    # 6. Encabezados de tabla: agrupados con celdas combinadas cuando existan grupos, o fila única
    has_grouped_headers = any(bool(col_cfg["group"]) for col_cfg in output_cols)
    header_top_row = current_row

    if not has_grouped_headers:
        header_filter_row = header_top_row
        data_start_row = header_filter_row + 1
        max_hdr_lines = 1
        for out_idx, col_cfg in enumerate(output_cols):
            c_pos = out_idx + 1
            hdr_text = col_cfg["final_header"]
            cell_h = ws_final.cell(row=header_filter_row, column=c_pos, value=hdr_text)
            cell_h.fill = fill_single_hdr
            cell_h.font = font_single_hdr
            cell_h.alignment = align_center
            cell_h.border = border_hdr
            max_hdr_lines = max(max_hdr_lines, _estimate_wrapped_lines(hdr_text, max(col_widths[out_idx] - 3, 9)))
        ws_final.row_dimensions[header_filter_row].height = max(30, max_hdr_lines * 14.5 + 10)
    else:
        header_filter_row = header_top_row + 1
        data_start_row = header_filter_row + 1
        max_group_lines = 1
        max_sub_lines = 1

        idx = 0
        while idx < total_out_cols:
            grp_name = output_cols[idx]["group"]
            if grp_name:
                end_idx = idx
                while end_idx + 1 < total_out_cols and output_cols[end_idx + 1]["group"] == grp_name:
                    end_idx += 1

                start_col = idx + 1
                end_col = end_idx + 1
                grp_total_w = sum(col_widths[idx : end_idx + 1])

                for c_pos in range(start_col, end_col + 1):
                    c_g = ws_final.cell(row=header_top_row, column=c_pos)
                    c_g.fill = fill_group_hdr
                    c_g.font = font_group_hdr
                    c_g.alignment = align_center
                    c_g.border = border_hdr

                ws_final.cell(row=header_top_row, column=start_col, value=grp_name)
                if end_col > start_col:
                    ws_final.merge_cells(
                        start_row=header_top_row,
                        start_column=start_col,
                        end_row=header_top_row,
                        end_column=end_col,
                    )
                max_group_lines = max(
                    max_group_lines, _estimate_wrapped_lines(grp_name, max(grp_total_w - 3, 12))
                )

                for sub_i in range(idx, end_idx + 1):
                    c_pos = sub_i + 1
                    sub_text = output_cols[sub_i]["final_header"]
                    c_sub_h = ws_final.cell(row=header_filter_row, column=c_pos, value=sub_text)
                    c_sub_h.fill = fill_sub_hdr
                    c_sub_h.font = font_sub_hdr
                    c_sub_h.alignment = align_center
                    c_sub_h.border = border_hdr
                    max_sub_lines = max(
                        max_sub_lines,
                        _estimate_wrapped_lines(sub_text, max(col_widths[sub_i] - 3, 9)),
                    )

                idx = end_idx + 1
            else:
                c_pos = idx + 1
                hdr_text = output_cols[idx]["final_header"]
                for r_pos in (header_top_row, header_filter_row):
                    c_single = ws_final.cell(row=r_pos, column=c_pos)
                    c_single.fill = fill_single_hdr
                    c_single.font = font_single_hdr
                    c_single.alignment = align_center
                    c_single.border = border_hdr
                ws_final.cell(row=header_top_row, column=c_pos, value=hdr_text)
                ws_final.merge_cells(
                    start_row=header_top_row,
                    start_column=c_pos,
                    end_row=header_filter_row,
                    end_column=c_pos,
                )
                max_sub_lines = max(
                    max_sub_lines,
                    max(1, _estimate_wrapped_lines(hdr_text, max(col_widths[idx] - 3, 9)) - 1),
                )
                idx += 1

        ws_final.row_dimensions[header_top_row].height = max(24, max_group_lines * 14.5 + 8)
        ws_final.row_dimensions[header_filter_row].height = max(28, max_sub_lines * 14.5 + 8)

    # Garantizar alineación centrada y ajuste de texto en todos los encabezados tras las combinaciones
    for h_row in range(header_top_row, header_filter_row + 1):
        for c_pos in range(1, total_out_cols + 1):
            ws_final.cell(row=h_row, column=c_pos).alignment = align_center

    # 7. Volcar TODOS los registros con alineación exacta, formatos S/, sin convertir vacíos en 0 y con altura automática
    col_is_summable: list[bool] = [False] * total_out_cols
    non_summable_headers = {"N°", "N", "NO", "NRO", "NRO.", "ITEM", "ORDEN", "ORDEN PRELACION", "VERSION"}
    for idx_col, col_cfg in enumerate(output_cols):
        norm_fin = normalize_header_key(col_cfg["final_header"])
        norm_orig = normalize_header_key(col_cfg["original_header"])
        if col_cfg["is_correlativo"] or norm_fin in non_summable_headers or norm_orig in non_summable_headers:
            col_is_summable[idx_col] = False
        elif col_cfg["format"] in ("currency", "integer"):
            col_is_summable[idx_col] = True

    row_cursor = data_start_row
    for rec_idx, src_row in enumerate(data_rows, start=1):
        is_zebra = zebra_striping and (rec_idx % 2 == 0)
        row_fill = fill_zebra if is_zebra else fill_white
        max_lines_in_row = 1

        for out_idx, col_cfg in enumerate(output_cols):
            c_pos = out_idx + 1
            fmt = col_cfg["format"]

            if col_cfg["is_correlativo"]:
                val = rec_idx
            else:
                src_col_idx = col_cfg["col_index"] - 1
                val = src_row[src_col_idx] if 0 <= src_col_idx < len(src_row) else None

            cell = ws_final.cell(row=row_cursor, column=c_pos)
            cell.font = font_data
            cell.border = border_data
            cell.fill = row_fill

            # No convertir celdas vacías en cero ni modificar valores originales
            cell.alignment = align_center
            if _is_empty_cell(val):
                cell.value = None
                continue

            if _should_preserve_as_text_code(val, fmt):
                str_val = str(val)
                cell.value = str_val
                cell.number_format = "@"
                max_lines_in_row = max(max_lines_in_row, _estimate_wrapped_lines(str_val, col_widths[out_idx]))
            elif isinstance(val, (datetime.datetime, datetime.date)):
                cell.value = val
                cell.number_format = "dd/mm/yyyy"
            elif fmt == "currency" and isinstance(val, (int, float)) and not isinstance(val, bool):
                cell.value = val
                cell.number_format = '"S/ "#,##0.00'
            elif fmt == "integer" and isinstance(val, (int, float)) and not isinstance(val, bool):
                cell.value = val
                cell.number_format = "#,##0"
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                cell.value = val
                if isinstance(val, float) and not float(val).is_integer():
                    cell.number_format = "#,##0.00"
                else:
                    cell.number_format = "#,##0"
            else:
                str_val = str(val)
                cell.value = val
                max_lines_in_row = max(max_lines_in_row, _estimate_wrapped_lines(str_val, col_widths[out_idx]))

        ws_final.row_dimensions[row_cursor].height = max(20.0, min(180.0, max_lines_in_row * 14.5 + 6.0))
        row_cursor += 1

    data_end_row = row_cursor - 1

    # 8. Rellenar la sección de Resumen e Indicadores KPI encima de la tabla (con fórmulas dinámicas sobre el rango exportado)
    if kpi_start_row is not None and kpis_detected:
        def _kpi_formula(kpi: dict[str, Any]) -> Any:
            if not data_rows:
                return 0
            if kpi["kind"] == "count":
                if kpi["col_pos"]:
                    col_l = get_column_letter(kpi["col_pos"])
                    return f"=SUBTOTAL(3,{col_l}{data_start_row}:{col_l}{data_end_row})"
                return f"=ROWS(A{data_start_row}:A{data_end_row})"
            col_l = get_column_letter(kpi["col_pos"])
            return f"=SUBTOTAL(9,{col_l}{data_start_row}:{col_l}{data_end_row})"

        if not kpi_stacked:
            lbl_row = kpi_start_row
            val_row = kpi_start_row + 1
            spacer_row = kpi_start_row + 2
            ws_final.row_dimensions[lbl_row].height = 19
            ws_final.row_dimensions[val_row].height = 26
            ws_final.row_dimensions[spacer_row].height = 8

            spans = _distribute_column_spans(total_out_cols, len(kpis_detected))
            for kpi, (c1, c2) in zip(kpis_detected, spans):
                for c_p in range(c1, c2 + 1):
                    cl = ws_final.cell(row=lbl_row, column=c_p)
                    cl.fill = fill_kpi_label
                    cl.border = border_kpi_top
                    cv = ws_final.cell(row=val_row, column=c_p)
                    cv.fill = fill_kpi_val
                    cv.border = border_kpi_bottom

                c_lbl = ws_final.cell(row=lbl_row, column=c1, value=kpi["label"])
                c_lbl.font = font_kpi_label
                c_lbl.alignment = align_center

                c_val = ws_final.cell(row=val_row, column=c1, value=_kpi_formula(kpi))
                c_val.font = font_kpi_val
                c_val.number_format = kpi["number_format"]
                c_val.alignment = align_center

                if c2 > c1:
                    ws_final.merge_cells(start_row=lbl_row, start_column=c1, end_row=lbl_row, end_column=c2)
                    ws_final.merge_cells(start_row=val_row, start_column=c1, end_row=val_row, end_column=c2)
        else:
            # Apilado compacto para tablas con 1-3 columnas
            for offset, kpi in enumerate(kpis_detected):
                r_k = kpi_start_row + offset
                ws_final.row_dimensions[r_k].height = 22
                c_lbl = ws_final.cell(row=r_k, column=1, value=kpi["label"])
                c_lbl.font = font_kpi_label
                c_lbl.fill = fill_kpi_label
                c_lbl.border = border_hdr
                c_lbl.alignment = align_left

                val_col = 2 if total_out_cols >= 2 else 1
                if total_out_cols >= 2:
                    c_val = ws_final.cell(row=r_k, column=val_col, value=_kpi_formula(kpi))
                    c_val.font = font_kpi_val
                    c_val.fill = fill_kpi_val
                    c_val.border = border_hdr
                    c_val.number_format = kpi["number_format"]
                    c_val.alignment = align_right
            ws_final.row_dimensions[kpi_start_row + len(kpis_detected)].height = 8

    # 9. Fila opcional de TOTALES al pie de la tabla (usando SUBTOTAL(9,...) para respetar filtros activos)
    total_row_num: int | None = None
    if incluir_totales and data_rows:
        total_row_num = row_cursor
        ws_final.row_dimensions[total_row_num].height = 24

        first_summable_idx = next((i for i, s in enumerate(col_is_summable) if s), None)
        for c_pos in range(1, total_out_cols + 1):
            c_tot = ws_final.cell(row=total_row_num, column=c_pos)
            c_tot.font = font_total
            c_tot.fill = fill_total
            c_tot.border = border_total
            c_tot.alignment = align_center

        ws_final.cell(row=total_row_num, column=1, value="TOTAL")
        if first_summable_idx is not None and first_summable_idx > 1:
            ws_final.merge_cells(
                start_row=total_row_num,
                start_column=1,
                end_row=total_row_num,
                end_column=first_summable_idx,
            )

        for out_idx, is_sum in enumerate(col_is_summable):
            if not is_sum:
                continue
            c_pos = out_idx + 1
            col_l = get_column_letter(c_pos)
            c_tot = ws_final.cell(
                row=total_row_num,
                column=c_pos,
                value=f"=SUBTOTAL(9,{col_l}{data_start_row}:{col_l}{data_end_row})",
            )
            if output_cols[out_idx]["format"] == "currency":
                c_tot.number_format = '"S/ "#,##0.00'
                c_tot.alignment = align_right
            else:
                c_tot.number_format = "#,##0"
                c_tot.alignment = align_center

    last_printed_row = total_row_num if total_row_num else max(data_end_row, header_filter_row)

    # 10. Funcionalidades de Excel: AutoFilter, inmovilizar paneles (filas + primeras columnas) e impresión profesional
    if data_rows:
        ws_final.auto_filter.ref = f"A{header_filter_row}:{last_col_letter}{data_end_row}"
    else:
        ws_final.auto_filter.ref = f"A{header_filter_row}:{last_col_letter}{header_filter_row}"

    # Inmovilizar filas superiores + primeras columnas clave (adaptado al número de columnas)
    if total_out_cols >= 6:
        freeze_col = "C"
    elif total_out_cols >= 3:
        freeze_col = "B"
    else:
        freeze_col = "A"
    ws_final.freeze_panes = f"{freeze_col}{data_start_row}"

    # Configuración de impresión según parámetros del perfil
    ws_final.page_setup.orientation = (
        ws_final.ORIENTATION_PORTRAIT if orientacion_opt == "portrait" else ws_final.ORIENTATION_LANDSCAPE
    )
    ws_final.page_setup.paperSize = ws_final.PAPERSIZE_A4
    ws_final.sheet_properties.pageSetUpPr.fitToPage = ajustar_una_pagina_ancho
    if ajustar_una_pagina_ancho:
        ws_final.page_setup.fitToWidth = 1
        ws_final.page_setup.fitToHeight = 0
    ws_final.page_margins.left = 0.35
    ws_final.page_margins.right = 0.35
    ws_final.page_margins.top = 0.45
    ws_final.page_margins.bottom = 0.45
    ws_final.page_margins.header = 0.25
    ws_final.page_margins.footer = 0.25
    ws_final.print_options.horizontalCentered = True
    if repetir_encabezados:
        ws_final.print_title_rows = f"{header_top_row}:{header_filter_row}"
    ws_final.print_area = f"A1:{last_col_letter}{last_printed_row}"

    # Refuerzo final de estilo uniforme en encabezados y alineación centrada en registros (tras combinaciones y datos)
    for h_row in range(header_top_row, header_filter_row + 1):
        for c_pos in range(1, total_out_cols + 1):
            h_cell = ws_final.cell(row=h_row, column=c_pos)
            h_cell.fill = fill_single_hdr
            h_cell.font = font_single_hdr
            h_cell.alignment = align_center
            h_cell.border = border_hdr

    if data_rows:
        for d_row in range(data_start_row, data_end_row + 1):
            for c_pos in range(1, total_out_cols + 1):
                ws_final.cell(row=d_row, column=c_pos).alignment = align_center

    # Garantizar orden exacto de hojas: [ORIGINAL, REPORTE FINAL]
    assert wb.sheetnames == ["ORIGINAL", "REPORTE FINAL"], f"Hojas inesperadas: {wb.sheetnames}"

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    wb.close()

    return {
        "output_path": output_path,
        "sheets": ["ORIGINAL", "REPORTE FINAL"],
        "total_records": len(data_rows),
        "selected_columns_count": len(output_cols),
        "has_grouped_headers": has_grouped_headers,
        "incluir_encabezado_superior": incluir_encabezado_superior,
        "incluir_resumen_indicadores": bool(kpi_start_row is not None),
        "titulo_final": titulo_final,
        "header_top_row": header_top_row,
        "header_sub_row": header_filter_row,
        "header_filter_row": header_filter_row,
        "data_start_row": data_start_row,
        "data_end_row": data_end_row,
        "total_row": total_row_num,
        "freeze_panes": f"{freeze_col}{data_start_row}",
        "auto_filter_ref": ws_final.auto_filter.ref,
        "print_area": f"A1:{last_col_letter}{last_printed_row}",
        "kpis": [
            {"key": k["key"], "label": k["label"], "value": k["value_preview"]}
            for k in kpis_detected
        ],
    }
