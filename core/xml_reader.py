"""Módulo de detección de formato y lectura de archivos XML generados/exportados desde Excel.

Soporta:
- SpreadsheetML (Excel 2003 XML, con extensión .xml o .xls).
- XML tabular estándar exportado desde Excel (registros repetitivos con subelementos o atributos).
- Tablas HTML exportadas desde sistemas con extensión .xls/.xml.

Características clave:
- Detecta el formato real inspeccionando el contenido binario (no depende solo de la extensión).
- Sanea caracteres no escapados frecuentes en exportaciones del sistema (ej. '<<' o '&' dentro de <Data>)
  sin perder registros ni truncar textos.
- Conserva códigos, UBIGEO e identificadores con ceros iniciales estrictamente como texto.
- Reconoce valores numéricos y fechas ISO-8601.
- Rechaza XML no tabulares o incompatibles con un mensaje descriptivo claro.
"""

from __future__ import annotations

import datetime
import io
import os
import re
from typing import Any

import lxml.etree as ET
import lxml.html as LH


NS_SS = "urn:schemas-microsoft-com:office:spreadsheet"
TAG_SS_WORKSHEET = f"{{{NS_SS}}}Worksheet"
TAG_SS_TABLE = f"{{{NS_SS}}}Table"
TAG_SS_ROW = f"{{{NS_SS}}}Row"
TAG_SS_CELL = f"{{{NS_SS}}}Cell"
TAG_SS_DATA = f"{{{NS_SS}}}Data"
ATTR_SS_NAME = f"{{{NS_SS}}}Name"
ATTR_SS_INDEX = f"{{{NS_SS}}}Index"
ATTR_SS_TYPE = f"{{{NS_SS}}}Type"
ATTR_SS_MERGE_ACROSS = f"{{{NS_SS}}}MergeAcross"
ATTR_SS_MERGE_DOWN = f"{{{NS_SS}}}MergeDown"
ATTR_SS_ID = f"{{{NS_SS}}}ID"
ATTR_SS_STYLE_ID = f"{{{NS_SS}}}StyleID"
ATTR_SS_WIDTH = f"{{{NS_SS}}}Width"
ATTR_SS_HEIGHT = f"{{{NS_SS}}}Height"
ATTR_SS_SPAN = f"{{{NS_SS}}}Span"
ATTR_SS_HIDDEN = f"{{{NS_SS}}}Hidden"


def _ss_attr(elem: Any, namespaced: str, plain: str) -> str | None:
    val = elem.get(namespaced)
    if val is None:
        val = elem.get(plain)
    return val


def _parse_ss_style_element(style_elem: Any) -> dict[str, Any]:
    """Extrae fuente, relleno, bordes, alineación y formato numérico de un <Style> SpreadsheetML."""
    style: dict[str, Any] = {}
    for child in style_elem:
        if not isinstance(child.tag, str):
            continue
        lname = ET.QName(child.tag).localname
        if lname == "Font":
            font_info: dict[str, Any] = {}
            fname = _ss_attr(child, f"{{{NS_SS}}}FontName", "FontName")
            fsize = _ss_attr(child, f"{{{NS_SS}}}Size", "Size")
            fcolor = _ss_attr(child, f"{{{NS_SS}}}Color", "Color")
            fbold = _ss_attr(child, f"{{{NS_SS}}}Bold", "Bold")
            fitalic = _ss_attr(child, f"{{{NS_SS}}}Italic", "Italic")
            if fname:
                font_info["name"] = fname
            if fsize:
                try:
                    font_info["size"] = float(fsize)
                except ValueError:
                    pass
            if fcolor and fcolor.startswith("#") and len(fcolor) == 7:
                font_info["color"] = fcolor[1:].upper()
            if fbold == "1":
                font_info["bold"] = True
            if fitalic == "1":
                font_info["italic"] = True
            if font_info:
                style["font"] = font_info
        elif lname == "Interior":
            icolor = _ss_attr(child, f"{{{NS_SS}}}Color", "Color")
            ipattern = _ss_attr(child, f"{{{NS_SS}}}Pattern", "Pattern")
            if icolor and icolor.startswith("#") and len(icolor) == 7 and (not ipattern or ipattern.lower() != "none"):
                style["fill"] = {"color": icolor[1:].upper()}
        elif lname == "Alignment":
            align_info: dict[str, Any] = {}
            h = _ss_attr(child, f"{{{NS_SS}}}Horizontal", "Horizontal")
            v = _ss_attr(child, f"{{{NS_SS}}}Vertical", "Vertical")
            w = _ss_attr(child, f"{{{NS_SS}}}WrapText", "WrapText")
            if h:
                align_info["horizontal"] = h.lower()
            if v:
                align_info["vertical"] = v.lower()
            if w == "1":
                align_info["wrap_text"] = True
            if align_info:
                style["alignment"] = align_info
        elif lname == "Borders":
            borders_info: dict[str, dict[str, str]] = {}
            for b in child:
                if not isinstance(b.tag, str) or ET.QName(b.tag).localname != "Border":
                    continue
                pos = (_ss_attr(b, f"{{{NS_SS}}}Position", "Position") or "").lower()
                lst = (_ss_attr(b, f"{{{NS_SS}}}LineStyle", "LineStyle") or "").lower()
                wt = _ss_attr(b, f"{{{NS_SS}}}Weight", "Weight")
                bc = _ss_attr(b, f"{{{NS_SS}}}Color", "Color")
                if pos in ("left", "right", "top", "bottom") and lst and lst != "none":
                    b_style = "medium" if wt == "2" else ("thick" if wt == "3" else "thin")
                    b_color = bc[1:].upper() if (bc and bc.startswith("#") and len(bc) == 7) else "000000"
                    borders_info[pos] = {"style": b_style, "color": b_color}
            if borders_info:
                style["borders"] = borders_info
        elif lname == "NumberFormat":
            fmt = _ss_attr(child, f"{{{NS_SS}}}Format", "Format")
            if fmt:
                if fmt.lower() == "short date":
                    style["number_format"] = "dd/mm/yyyy"
                else:
                    style["number_format"] = fmt
    return style


def detect_file_format(file_path: str) -> str:
    """Identifica automáticamente el formato real del archivo a partir de su contenido.

    Retorna uno de:
    - 'xlsx'          (OOXML ZIP)
    - 'xls_binary'    (BIFF8 / OLE2 binario)
    - 'spreadsheetml' (Excel 2003 XML SpreadsheetML)
    - 'html_table'    (HTML con <table> exportado como .xls/.xml)
    - 'xml_tabular'   (XML tabular genérico de Excel)
    """
    if not os.path.isfile(file_path):
        raise FileNotFoundError(f"Archivo no encontrado: {file_path}")

    with open(file_path, "rb") as f:
        head = f.read(4096)

    if not head or not head.strip():
        raise ValueError("El archivo está vacío y no contiene datos procesables.")

    # ZIP / OOXML (.xlsx)
    if head.startswith(b"PK\x03\x04"):
        return "xlsx"

    # OLE2 / BIFF8 (.xls binario)
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "xls_binary"

    # Decodificar cabecera textual (manejando BOM UTF-8 / UTF-16)
    if head.startswith(b"\xff\xfe") or head.startswith(b"\xfe\xff"):
        head_text = head.decode("utf-16", errors="ignore")
    else:
        head_text = head.decode("utf-8-sig", errors="ignore")

    head_stripped = head_text.lstrip()
    head_lower = head_stripped.lower()

    if head_stripped.startswith("<"):
        # Excel 2003 SpreadsheetML
        if (
            "urn:schemas-microsoft-com:office:spreadsheet" in head_lower
            or "progid=\"excel.sheet\"" in head_lower
            or "progid='excel.sheet'" in head_lower
            or "<workbook" in head_lower
            or "<ss:workbook" in head_lower
        ):
            return "spreadsheetml"

        # Tabla HTML exportada desde sistemas web como .xls
        if "<html" in head_lower or "<!doctype html" in head_lower or "<table" in head_lower:
            return "html_table"

        # XML genérico (puede ser XML Data de Excel)
        if head_lower.startswith("<?xml") or re.match(r"^<[a-zA-Z_][\w:.-]*", head_stripped):
            return "xml_tabular"

    ext = os.path.splitext(file_path)[1].lower()
    raise ValueError(
        f"Formato de archivo no compatible ({ext or 'sin extensión'}). "
        "El archivo no corresponde a un libro Excel (.xlsx/.xls) ni a un documento XML tabular válido."
    )


def _decode_raw_bytes(raw: bytes) -> tuple[bytes, str]:
    """Normaliza la codificación del archivo XML a bytes UTF-8 válidos."""
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        text = raw.decode("utf-16", errors="replace")
        text = re.sub(r'encoding\s*=\s*["\'][^"\']+["\']', 'encoding="UTF-8"', text, count=1)
        return text.encode("utf-8"), "utf-16"

    if raw.startswith(b"\xef\xbb\xbf"):
        raw = raw[3:]

    # Detectar si es UTF-8 válido; si no, decodificar como cp1252/latin-1 y re-codificar a UTF-8
    try:
        raw.decode("utf-8")
        return raw, "utf-8"
    except UnicodeDecodeError:
        text = raw.decode("cp1252", errors="replace")
        text = re.sub(r'encoding\s*=\s*["\'][^"\']+["\']', 'encoding="UTF-8"', text, count=1)
        return text.encode("utf-8"), "cp1252"


def _sanitize_spreadsheetml_bytes(raw: bytes) -> bytes:
    """Sanea caracteres XML inválidos dentro de etiquetas <Data>...</Data> sin alterar los datos reales."""
    data, _ = _decode_raw_bytes(raw)

    # Eliminar caracteres de control ilegales en XML 1.0 (excepto \t, \n, \r)
    data = re.sub(rb"[\x00-\x08\x0b\x0c\x0e-\x1f]", b"", data)

    # Escapar '&', '<', '>' no escapados dentro de los nodos <Data ...>...</Data>
    def _fix_data_node(match: re.Match[bytes]) -> bytes:
        open_tag, content, close_tag = match.group(1), match.group(2), match.group(3)
        if b"&" in content:
            content = re.sub(
                rb"&(?!amp;|lt;|gt;|quot;|apos;|#\d+;|#x[0-9a-fA-F]+;)",
                b"&amp;",
                content,
            )
        if b"<" in content:
            content = content.replace(b"<", b"&lt;")
        if b">" in content:
            content = content.replace(b">", b"&gt;")
        return open_tag + content + close_tag

    data = re.sub(
        rb"(<(?:[A-Za-z_][\w.-]*:)?Data\b[^>]*>)(.*?)(</(?:[A-Za-z_][\w.-]*:)?Data>)",
        _fix_data_node,
        data,
        flags=re.DOTALL,
    )
    return data


def _parse_iso_datetime(text: str) -> datetime.datetime | str:
    s = text.strip()
    for fmt in ("%Y-%m-%dT%H:%M:%S.%f", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(s[:26], fmt)
        except ValueError:
            continue
    return s


def _parse_typed_ss_value(raw_text: str | None, ss_type: str | None) -> Any:
    """Convierte el texto de un nodo <Data ss:Type='...'> preservando códigos y tipos."""
    if raw_text is None:
        return None
    if ss_type == "String":
        # Mantener exactamente como texto (preserva ceros iniciales en UBIGEO, COD_PROYECTO, etc.)
        return raw_text
    if ss_type == "Number":
        s = raw_text.strip()
        if not s:
            return None
        try:
            f = float(s)
            if f.is_integer() and "." not in s and "e" not in s.lower():
                return int(f)
            if f.is_integer():
                return int(f)
            return f
        except ValueError:
            return raw_text
    if ss_type == "DateTime":
        s = raw_text.strip()
        if not s:
            return None
        return _parse_iso_datetime(s)
    if ss_type == "Boolean":
        s = raw_text.strip().lower()
        return s in ("1", "true", "sí", "si")
    if ss_type == "Error":
        return raw_text

    # Sin tipo explícito: conservar texto con ceros iniciales como str
    return raw_text


def _parse_smart_text_value(raw_text: str | None) -> Any:
    """Convierte valores en XML tabular genérico preservando códigos con ceros iniciales como texto."""
    if raw_text is None:
        return None
    s = raw_text.strip()
    if s == "":
        return None

    # Código numérico con cero inicial (ej. '010107', '0200001203') -> SIEMPRE texto
    if len(s) >= 2 and s[0] == "0" and s.isdigit():
        return s

    # Fecha ISO-8601 (ej. 2024-06-21 o 2024-06-21T00:00:00)
    if re.match(r"^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}:\d{2}(\.\d+)?)?$", s):
        return _parse_iso_datetime(s)

    # Número puro (entero o decimal sin ceros iniciales espurios)
    if re.match(r"^-?(?:0|[1-9]\d*)(?:\.\d+)?$", s):
        try:
            if "." in s:
                return float(s)
            # Evitar convertir códigos muy largos (>= 10 dígitos) a entero
            if len(s.lstrip("-")) >= 10:
                return s
            return int(s)
        except ValueError:
            return raw_text

    return raw_text


def read_spreadsheetml_xml(
    file_path: str,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    """Lee un archivo XML SpreadsheetML (Excel 2003) con streaming eficiente en memoria."""
    with open(file_path, "rb") as f:
        raw = f.read()

    clean_bytes = _sanitize_spreadsheetml_bytes(raw)

    # Primer recorrido o recorrido único para listar hojas y extraer la hoja objetivo
    worksheets: dict[str, dict[str, Any]] = {}
    sheet_order: list[str] = []
    styles_map: dict[str, dict[str, Any]] = {}

    current_ws_name: str | None = None
    current_rows: list[list[Any]] = []
    current_merges: list[tuple[int, int, int, int]] = []
    current_col_widths: dict[int, float] = {}
    current_hidden_cols: set[int] = set()
    current_row_heights: dict[int, float] = {}
    current_hidden_rows: set[int] = set()
    current_cell_styles: dict[tuple[int, int], str] = {}
    current_auto_filter: str | None = None
    current_freeze_panes: str | None = None
    current_orientation: str | None = None
    current_col_cursor = 1
    current_row_num = 0
    max_col_seen = 0

    try:
        context = ET.iterparse(
            io.BytesIO(clean_bytes),
            events=("start", "end"),
            recover=False,
        )
        for event, elem in context:
            local = ET.QName(elem.tag).localname if isinstance(elem.tag, str) else ""

            if event == "end" and local == "Style" and current_ws_name is None:
                sid = _ss_attr(elem, ATTR_SS_ID, "ID")
                if sid:
                    styles_map[sid] = _parse_ss_style_element(elem)
                elem.clear()

            elif event == "start" and local == "Worksheet":
                ws_name = elem.get(ATTR_SS_NAME) or elem.get("Name") or f"Hoja{len(sheet_order) + 1}"
                current_ws_name = ws_name
                current_rows = []
                current_merges = []
                current_col_widths = {}
                current_hidden_cols = set()
                current_row_heights = {}
                current_hidden_rows = set()
                current_cell_styles = {}
                current_auto_filter = None
                current_freeze_panes = None
                current_orientation = None
                current_col_cursor = 1
                current_row_num = 0
                max_col_seen = 0
                if ws_name not in sheet_order:
                    sheet_order.append(ws_name)

            elif event == "end" and local == "Column" and current_ws_name is not None:
                if sheet_name and current_ws_name != sheet_name:
                    elem.clear()
                    continue
                c_idx_attr = _ss_attr(elem, ATTR_SS_INDEX, "Index")
                if c_idx_attr:
                    current_col_cursor = int(c_idx_attr)
                span = int(_ss_attr(elem, ATTR_SS_SPAN, "Span") or 0)
                w_attr = _ss_attr(elem, ATTR_SS_WIDTH, "Width")
                h_attr = _ss_attr(elem, ATTR_SS_HIDDEN, "Hidden")
                for c_pos in range(current_col_cursor, current_col_cursor + span + 1):
                    if w_attr:
                        try:
                            # ss:Width está en puntos; 1 carácter Excel ≈ 5.25 pt
                            current_col_widths[c_pos] = max(4.0, float(w_attr) / 5.25)
                        except ValueError:
                            pass
                    if h_attr == "1":
                        current_hidden_cols.add(c_pos)
                current_col_cursor += span + 1
                elem.clear()

            elif event == "end" and local == "Row" and current_ws_name is not None:
                # Respetar ss:Index en <Row>
                r_idx_attr = elem.get(ATTR_SS_INDEX) or elem.get("Index")
                if r_idx_attr:
                    target_r = int(r_idx_attr)
                    while current_row_num + 1 < target_r:
                        current_rows.append([])
                        current_row_num += 1
                    current_row_num = target_r
                else:
                    current_row_num += 1

                # Si el usuario pidió una hoja específica y esta no es la solicitada, solo contarla
                if sheet_name and current_ws_name != sheet_name:
                    elem.clear()
                    continue

                r_height_attr = _ss_attr(elem, ATTR_SS_HEIGHT, "Height")
                if r_height_attr:
                    try:
                        current_row_heights[current_row_num] = float(r_height_attr)
                    except ValueError:
                        pass
                if _ss_attr(elem, ATTR_SS_HIDDEN, "Hidden") == "1":
                    current_hidden_rows.add(current_row_num)
                row_style_id = _ss_attr(elem, ATTR_SS_STYLE_ID, "StyleID")

                row_dict: dict[int, Any] = {}
                col_pos = 1
                for child in elem:
                    if not isinstance(child.tag, str):
                        continue
                    if ET.QName(child.tag).localname != "Cell":
                        continue

                    c_idx_attr = child.get(ATTR_SS_INDEX) or child.get("Index")
                    if c_idx_attr:
                        col_pos = int(c_idx_attr)

                    cell_style_id = _ss_attr(child, ATTR_SS_STYLE_ID, "StyleID") or row_style_id
                    if cell_style_id and cell_style_id in styles_map:
                        current_cell_styles[(current_row_num, col_pos)] = cell_style_id

                    merge_across = int(child.get(ATTR_SS_MERGE_ACROSS) or child.get("MergeAcross") or 0)
                    merge_down = int(child.get(ATTR_SS_MERGE_DOWN) or child.get("MergeDown") or 0)
                    if merge_across > 0 or merge_down > 0:
                        current_merges.append(
                            (current_row_num, col_pos, current_row_num + merge_down, col_pos + merge_across)
                        )

                    # Buscar nodo <Data> (o <ss:Data>)
                    val = None
                    for sub in child:
                        if isinstance(sub.tag, str) and ET.QName(sub.tag).localname == "Data":
                            ss_type = sub.get(ATTR_SS_TYPE) or sub.get("Type")
                            # Recuperar texto completo incluyendo posibles nodos hijos HTML
                            full_txt = "".join(sub.itertext())
                            val = _parse_typed_ss_value(full_txt, ss_type)
                            break

                    row_dict[col_pos] = val
                    end_col = col_pos + merge_across
                    if end_col > max_col_seen:
                        max_col_seen = end_col
                    col_pos = end_col + 1

                if row_dict:
                    row_width = max(row_dict.keys())
                    row_list = [row_dict.get(c) for c in range(1, row_width + 1)]
                else:
                    row_list = []

                current_rows.append(row_list)
                elem.clear()

            elif event == "end" and local == "AutoFilter" and current_ws_name is not None:
                rng = elem.get("{urn:schemas-microsoft-com:office:excel}Range") or elem.get("Range")
                if rng:
                    current_auto_filter = rng
                elem.clear()

            elif event == "end" and local == "WorksheetOptions" and current_ws_name is not None:
                split_h = 0
                split_v = 0
                for opt_child in elem.iter():
                    if not isinstance(opt_child.tag, str):
                        continue
                    oname = ET.QName(opt_child.tag).localname
                    if oname == "SplitHorizontal" and (opt_child.text or "").strip().isdigit():
                        split_h = int(opt_child.text.strip())
                    elif oname == "SplitVertical" and (opt_child.text or "").strip().isdigit():
                        split_v = int(opt_child.text.strip())
                    elif oname == "Layout":
                        orient = opt_child.get("{urn:schemas-microsoft-com:office:excel}Orientation") or opt_child.get("Orientation")
                        if orient and orient.lower() in ("landscape", "portrait"):
                            current_orientation = orient.lower()
                if split_h > 0 or split_v > 0:
                    from openpyxl.utils import get_column_letter
                    current_freeze_panes = f"{get_column_letter(split_v + 1)}{split_h + 1}"
                elem.clear()

            elif event == "end" and local == "Worksheet" and current_ws_name is not None:
                worksheets[current_ws_name] = {
                    "rows": current_rows,
                    "merged_ranges": current_merges,
                    "max_col": max_col_seen,
                    "col_widths": current_col_widths,
                    "hidden_cols": current_hidden_cols,
                    "row_heights": current_row_heights,
                    "hidden_rows": current_hidden_rows,
                    "cell_styles": current_cell_styles,
                    "auto_filter": current_auto_filter,
                    "freeze_panes": current_freeze_panes,
                    "orientation": current_orientation,
                }
                current_ws_name = None
                elem.clear()
    except ET.XMLSyntaxError as exc:
        raise ValueError(
            f"El documento XML SpreadsheetML contiene errores de sintaxis irrecuperables ({exc}). "
            "Verifique que el archivo no esté truncado o dañado."
        ) from exc

    if not sheet_order:
        raise ValueError(
            "El archivo XML no contiene ninguna hoja (<Worksheet>) válida de Excel SpreadsheetML."
        )

    target_sheet = sheet_name if (sheet_name and sheet_name in worksheets) else sheet_order[0]
    ws_data = worksheets[target_sheet]
    rows = ws_data["rows"]
    max_col = ws_data["max_col"]

    if not rows or max_col == 0:
        raise ValueError(
            f"La hoja '{target_sheet}' del archivo XML no contiene filas ni columnas con datos."
        )

    # Normalizar ancho de cada fila para mantener correspondencia posicional exacta
    padded_rows = [
        (r + [None] * (max_col - len(r))) if len(r) < max_col else r
        for r in rows
    ]

    return {
        "source_format": "spreadsheetml",
        "sheet_names": sheet_order,
        "sheet_name": target_sheet,
        "all_rows": padded_rows,
        "merged_ranges": ws_data["merged_ranges"],
        "styles_map": styles_map,
        "cell_styles": ws_data["cell_styles"],
        "col_widths": ws_data["col_widths"],
        "hidden_cols": ws_data["hidden_cols"],
        "row_heights": ws_data["row_heights"],
        "hidden_rows": ws_data["hidden_rows"],
        "auto_filter": ws_data["auto_filter"],
        "freeze_panes": ws_data["freeze_panes"],
        "orientation": ws_data["orientation"],
    }


def read_generic_tabular_xml(file_path: str) -> dict[str, Any]:
    """Lee archivos XML tabulares genéricos exportados desde Excel (ej. <Root><Row><Col>...</Col></Row></Root>)."""
    with open(file_path, "rb") as f:
        raw = f.read()

    clean_bytes, _ = _decode_raw_bytes(raw)
    clean_bytes = re.sub(rb"[\x00-\x08\x0b\x0c\x0e-\x1f]", b"", clean_bytes)

    try:
        parser = ET.XMLParser(resolve_entities=False, no_network=True, recover=False)
        root = ET.fromstring(clean_bytes, parser=parser)
    except ET.XMLSyntaxError as exc:
        raise ValueError(
            f"El archivo XML no es válido o está mal formado ({exc}). "
            "No se procesó el archivo para evitar pérdida silenciosa de información."
        ) from exc

    def _local(tag: Any) -> str:
        return ET.QName(tag).localname if isinstance(tag, str) else ""

    # Buscar el contenedor cuyos hijos directos forman registros tabulares repetidos
    def _find_record_elements(node: ET._Element, depth: int = 0) -> list[ET._Element]:
        if depth > 4:
            return []
        children = [ch for ch in node if isinstance(ch.tag, str)]
        if not children:
            return []

        # Agrupar hijos por nombre de etiqueta
        by_tag: dict[str, list[ET._Element]] = {}
        for ch in children:
            by_tag.setdefault(_local(ch.tag), []).append(ch)

        # Seleccionar el grupo de registros con mayor cantidad de elementos que tengan campos hijos o atributos
        best_group: list[ET._Element] = []
        for tag_name, elems in by_tag.items():
            tabular_elems = [
                el for el in elems
                if any(isinstance(sub.tag, str) for sub in el) or len(el.attrib) >= 2
            ]
            if len(tabular_elems) >= 2 and len(tabular_elems) > len(best_group):
                best_group = tabular_elems

        if best_group:
            # Verificar que los elementos del grupo sean hojas de registro (sus hijos no son a su vez listas)
            sample = best_group[0]
            sub_elements = [sub for sub in sample if isinstance(sub.tag, str)]
            if sub_elements:
                # Comprobar si el primer subelemento contiene a su vez múltiples registros repetidos
                if len(best_group) == 1:
                    deeper = _find_record_elements(sample, depth + 1)
                    if deeper:
                        return deeper
            return best_group

        # Si hay un único nodo contenedor intermedio (ej. <Workbook><Table><Record>...), descender
        for ch in children:
            deeper = _find_record_elements(ch, depth + 1)
            if deeper:
                return deeper

        # Caso borde: 1 único registro con múltiples campos hijos
        for tag_name, elems in by_tag.items():
            if len(elems) == 1:
                sub_fields = [sub for sub in elems[0] if isinstance(sub.tag, str)]
                if len(sub_fields) >= 2 and all(len([x for x in sf if isinstance(x.tag, str)]) == 0 for sf in sub_fields):
                    return elems

        return []

    records = _find_record_elements(root)
    if not records:
        raise ValueError(
            "El archivo XML tiene una estructura no compatible: no se detectaron filas de registros "
            "tabulares (ej. Excel SpreadsheetML o nodos repetitivos con columnas). "
            "Exporte el reporte desde Excel como 'Hoja de cálculo XML 2003 (.xml)' o '.xlsx'."
        )

    # Extraer encabezados preservando el orden exacto de primera aparición
    headers: list[str] = []
    header_set: set[str] = set()
    parsed_records: list[dict[str, Any]] = []

    for rec in records:
        row_map: dict[str, Any] = {}
        sub_elems = [sub for sub in rec if isinstance(sub.tag, str)]
        if sub_elems:
            for sub in sub_elems:
                col_name = _local(sub.tag)
                if not col_name:
                    continue
                if col_name not in header_set:
                    header_set.add(col_name)
                    headers.append(col_name)
                txt = "".join(sub.itertext())
                row_map[col_name] = _parse_smart_text_value(txt)
        else:
            for k, v in rec.attrib.items():
                col_name = _local(k) if "}" in k else k
                if col_name not in header_set:
                    header_set.add(col_name)
                    headers.append(col_name)
                row_map[col_name] = _parse_smart_text_value(v)
        parsed_records.append(row_map)

    if len(headers) < 2:
        raise ValueError(
            "El archivo XML no contiene suficientes columnas tabulares compatibles (se requieren al menos 2 columnas)."
        )

    all_rows: list[list[Any]] = [headers]
    for row_map in parsed_records:
        all_rows.append([row_map.get(h) for h in headers])

    sheet_title = _local(root.tag) or "XML_ORIGINAL"
    return {
        "source_format": "xml_tabular",
        "sheet_names": [sheet_title],
        "sheet_name": sheet_title,
        "all_rows": all_rows,
        "merged_ranges": [],
    }


def read_html_table_excel(file_path: str) -> dict[str, Any]:
    """Lee tablas HTML exportadas desde sistemas web con extensión .xls/.xml."""
    with open(file_path, "rb") as f:
        raw = f.read()

    clean_bytes, _ = _decode_raw_bytes(raw)
    doc = LH.fromstring(clean_bytes)
    tables = doc.xpath("//table")
    if not tables:
        raise ValueError(
            "El archivo parece ser HTML pero no contiene ninguna etiqueta <table> con datos tabulares."
        )

    # Tomar la tabla con más filas
    best_table = max(tables, key=lambda t: len(t.xpath(".//tr")))
    tr_list = best_table.xpath(".//tr")
    if len(tr_list) < 2:
        raise ValueError("La tabla HTML detectada no contiene suficientes filas de encabezados y datos.")

    all_rows: list[list[Any]] = []
    max_cols = 0
    for tr in tr_list:
        cells = tr.xpath("./th|./td")
        row_vals = []
        for cell in cells:
            txt = " ".join(cell.itertext()).strip()
            row_vals.append(_parse_smart_text_value(txt) if txt != "" else None)
            colspan = int(cell.get("colspan") or 1)
            for _ in range(colspan - 1):
                row_vals.append(None)
        if len(row_vals) > max_cols:
            max_cols = len(row_vals)
        all_rows.append(row_vals)

    padded_rows = [
        (r + [None] * (max_cols - len(r))) if len(r) < max_cols else r
        for r in all_rows
    ]
    return {
        "source_format": "html_table",
        "sheet_names": ["TABLA_HTML"],
        "sheet_name": "TABLA_HTML",
        "all_rows": padded_rows,
        "merged_ranges": [],
    }


def read_xml_or_html_file(file_path: str, sheet_name: str | None = None) -> dict[str, Any]:
    """Despacha la lectura según el formato XML/HTML real detectado."""
    fmt = detect_file_format(file_path)
    if fmt == "spreadsheetml":
        return read_spreadsheetml_xml(file_path, sheet_name=sheet_name)
    if fmt == "xml_tabular":
        return read_generic_tabular_xml(file_path)
    if fmt == "html_table":
        return read_html_table_excel(file_path)
    raise ValueError(f"Formato inesperado para lectura XML: {fmt}")
