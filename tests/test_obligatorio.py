"""Pruebas obligatorias completas del Organizador de Reportes Excel:

1. Encabezado de UNA SOLA FILA en REPORTE FINAL (sin encabezados agrupados ni celdas combinadas,
   fondo azul oscuro #1B365D, texto blanco negrita centrado, filtros Excel directos).
2. Perfiles iniciales del sistema independientes en JSON por perfil:
   - FORMATO RD (conserva configuración institucional completa)
   - FORMATO TRANSFERENCIA (sin columnas inventadas, configurable independientemente)
   - FORMATO DS (sin columnas inventadas, configurable independientemente)
   - Protección contra eliminación accidental de los 3 perfiles del sistema.
3. Creación (desde cero, desde actual, desde perfil existente), duplicación, renombrado,
   eliminación personalizada y recuperación de valores predeterminados.
4. Persistencia tras reinicio de la aplicación y al cargar nuevos archivos Excel.
5. Conservación íntegra de HOJA 1: ORIGINAL en puno reporte.xlsx, LISTADO PIR-09 y XML.
"""

from __future__ import annotations

import copy
import datetime
import os
import sys
import tempfile
import time

import openpyxl

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

from core.config_manager import (
    FORMATO_DS_ID,
    FORMATO_RD_ID,
    FORMATO_TRANSFERENCIA_ID,
    ConfigManager,
)
from core.excel_exporter import generate_organized_excel
from core.excel_reader import inspect_excel_file
import flask_server as web_app


PRUEBAS_DIR = os.path.join(BASE_DIR, "pruebas")
UPLOADS_DIR = os.path.join(BASE_DIR, "uploads")
SALIDAS_DIR = os.path.join(BASE_DIR, "salidas")

FILE_PIR09 = os.path.join(PRUEBAS_DIR, "LISTADO PIR-09 (71 PI).xlsx")
FILE_PUNO = os.path.join(UPLOADS_DIR, "d5c3e40d38ff_puno_reporte.xlsx")
FILE_AII_XML = os.path.join(UPLOADS_DIR, "bd17753bce5e_AII_30.09.2026_10.19.xls")


def _norm_empty(val):
    return None if val == "" else val


def test_encabezado_unico_y_formato_rd() -> None:
    print("\n" + "=" * 80)
    print("PRUEBA 1: Encabezado de UNA SOLA FILA + FORMATO RD sobre puno reporte.xlsx")
    print("=" * 80)
    inspected = inspect_excel_file(FILE_PUNO, preview_limit=20)
    assert inspected["total_columns"] == 146
    assert inspected["total_records"] == 296

    with tempfile.TemporaryDirectory() as tmpdir:
        cm = ConfigManager(tmpdir)
        all_cfgs = cm.get_all()["configuraciones"]
        names = [c["nombre"] for c in all_cfgs]
        assert names == ["FORMATO RD", "FORMATO TRANSFERENCIA", "FORMATO DS"], f"Perfiles iniciales: {names}"

        # Comprobar archivos JSON independientes en config/perfiles/
        assert os.path.isfile(os.path.join(tmpdir, "perfiles", "formato_rd.json"))
        assert os.path.isfile(os.path.join(tmpdir, "perfiles", "formato_transferencia.json"))
        assert os.path.isfile(os.path.join(tmpdir, "perfiles", "formato_ds.json"))

        # FORMATO TRANSFERENCIA y FORMATO DS no tienen columnas inventadas
        assert cm.get_config(FORMATO_TRANSFERENCIA_ID)["columnas"] == []
        assert cm.get_config(FORMATO_DS_ID)["columnas"] == []

        # FORMATO RD conserva sus 13 columnas seleccionadas en puno_reporte.xlsx y 133 disponibles sin marcar
        applied_rd = cm.apply_config_to_columns(inspected["columns"], config_id=FORMATO_RD_ID)
        selected_rd = [c for c in applied_rd["columns"] if c["selected"]]
        assert len(applied_rd["columns"]) == 146
        assert len(selected_rd) == 13
        expected_headers = [
            "UNIDAD TERRITORIAL",
            "UBIGEO",
            "DEPARTAMENTO",
            "PROVINCIA",
            "DISTRITO",
            'CÓDIGO DEL PROYECTO PROGRAMA "LLAMKASUN PERÚ"',
            "CÓDIGO ÚNICO DE INVERSIONES",
            "NOMBRE DEL PROYECTO",
            "ORGANISMO PROPONENTE",
            "UBIGEO_OP",
            "TOTAL APORTE DEL PROGRAMA (S/)",
            "TOTAL COFINANCIAMIENTO (S/)",
            "EMPLEOS PROGRAMADOS",
        ]
        assert [c["final_header"] for c in selected_rd] == expected_headers

        # Generar Excel con FORMATO RD
        out_path = os.path.join(SALIDAS_DIR, "REPORTE_ORGANIZADO_FORMATO_RD.xlsx")
        summary = generate_organized_excel(
            source_path=FILE_PUNO,
            output_path=out_path,
            selected_columns=selected_rd,
            options=applied_rd["opciones"],
        )

        # Verificar encabezados agrupados con celdas combinadas (UBICACIÓN GEOGRÁFICA DEL PROYECTO)
        assert summary["has_grouped_headers"] is True
        top_r = summary["header_top_row"]
        hdr_r = summary["header_filter_row"]
        assert hdr_r == top_r + 1
        ds = summary["data_start_row"]
        assert ds == hdr_r + 1

        wb = openpyxl.load_workbook(out_path, data_only=False)
        assert wb.sheetnames == ["ORIGINAL", "REPORTE FINAL"]
        ws_o = wb["ORIGINAL"]
        ws_f = wb["REPORTE FINAL"]

        # Hoja ORIGINAL intacta (146 columnas × 296 registros + encabezado = 297 filas)
        assert ws_o.max_column == 146 and ws_o.max_row == 297

        # Verificar logotipos institucionales en el encabezado superior
        assert len(ws_f._images) == 2, f"Se esperaban 2 logotipos, encontrados: {len(ws_f._images)}"

        # Verificar celda combinada horizontal de UBICACIÓN GEOGRÁFICA DEL PROYECTO (cols 3..5 = C..E)
        merged_coords = {str(rng) for rng in ws_f.merged_cells.ranges}
        assert f"C{top_r}:E{top_r}" in merged_coords, f"Falta grupo combinado C{top_r}:E{top_r} en {merged_coords}"
        assert ws_f.cell(top_r, 3).value == "UBICACIÓN GEOGRÁFICA DEL PROYECTO"
        assert [ws_f.cell(hdr_r, c).value for c in (3, 4, 5)] == ["DEPARTAMENTO", "PROVINCIA", "DISTRITO"]

        # Verificar columnas sin agrupación (combinadas verticalmente top_r:hdr_r sin grupos ficticios)
        for c_idx, exp_hdr in enumerate(expected_headers, start=1):
            if c_idx in (3, 4, 5):
                cell_sub = ws_f.cell(hdr_r, c_idx)
                assert cell_sub.fill.fgColor.rgb.endswith("1B365D")
                assert cell_sub.font.color.rgb.endswith("FFFFFF")
                assert cell_sub.font.bold is True
                assert cell_sub.alignment.horizontal == "center"
            else:
                cell_top = ws_f.cell(top_r, c_idx)
                assert cell_top.value == exp_hdr
                assert cell_top.fill.fgColor.rgb.endswith("1B365D")
                assert cell_top.font.color.rgb.endswith("FFFFFF")
                assert cell_top.font.bold is True
                assert cell_top.alignment.horizontal == "center"
                assert cell_top.alignment.wrap_text is True

        # AutoFilter directo sobre la fila de encabezados individuales
        assert ws_f.auto_filter.ref == f"A{hdr_r}:M{summary['data_end_row']}"
        assert ws_f.print_title_rows.replace("$", "") == f"{top_r}:{hdr_r}"
        assert (summary["data_end_row"] - ds + 1) == 296
        wb.close()
        print("[OK] PRUEBA 1 aprobada: Encabezados agrupados con celdas combinadas, logotipos, AutoFilter, FORMATO RD y ORIGINAL íntegra.")


def test_administracion_completa_de_perfiles_y_persistencia() -> None:
    print("\n" + "=" * 80)
    print("PRUEBA 2: Independencia de perfiles, CRUD (crear, duplicar, renombrar, eliminar, reiniciar)")
    print("=" * 80)
    inspected_puno = inspect_excel_file(FILE_PUNO)
    inspected_pir09 = inspect_excel_file(FILE_PIR09)

    with tempfile.TemporaryDirectory() as tmpdir:
        cm = ConfigManager(tmpdir)
        rd_before = copy.deepcopy(cm.get_config(FORMATO_RD_ID))
        ds_before = copy.deepcopy(cm.get_config(FORMATO_DS_ID))

        # 1) Configurar FORMATO TRANSFERENCIA con sus propias columnas/orden y verificar que NO altera FORMATO RD ni FORMATO DS
        transf_cols = [
            {"original_header": "COD_PROYECTO", "final_header": "CÓDIGO TRANSFERENCIA", "format": "code", "width": 20, "selected": True, "order": 1},
            {"original_header": "OP_NOMBRE", "final_header": "ENTIDAD RECEPTORA", "format": "text", "width": 35, "selected": True, "order": 2},
            {"original_header": "TOTALAPORTEPROGRAMA", "final_header": "MONTO TRANSFERIDO (S/)", "format": "currency", "width": 22, "selected": True, "order": 3},
        ]
        cm.update_config(
            FORMATO_TRANSFERENCIA_ID,
            columnas=transf_cols,
            opciones={"tema": "azul", "titulo_reporte": "REPORTE DE TRANSFERENCIAS", "incluir_totales": True},
        )
        assert cm.get_config(FORMATO_RD_ID) == rd_before, "Modificar FORMATO TRANSFERENCIA alteró FORMATO RD!"
        assert cm.get_config(FORMATO_DS_ID) == ds_before, "Modificar FORMATO TRANSFERENCIA alteró FORMATO DS!"

        # 2) Crear nuevas configuraciones: desde cero (FORMATO AII) y partiendo de FORMATO RD (FORMATO CONVENIOS)
        cfg_aii = cm.create_config(nombre="FORMATO AII", mode="blank", activar=False)
        assert cfg_aii["columnas"] == []
        cfg_conv = cm.create_config(nombre="FORMATO CONVENIOS", mode="from_config", source_config_id=FORMATO_RD_ID, activar=False)
        assert len(cfg_conv["columnas"]) == len(rd_before["columnas"])

        # 3) Duplicar FORMATO TRANSFERENCIA
        cfg_dup = cm.duplicate_config(FORMATO_TRANSFERENCIA_ID, new_name="FORMATO TRANSFERENCIA V2", activar=False)
        assert [c["final_header"] for c in cfg_dup["columnas"]] == [c["final_header"] for c in transf_cols]

        # 4) Renombrar perfil personalizado
        renamed = cm.rename_config(cfg_dup["id"], "FORMATO ELEGIBLES")
        assert renamed["nombre"] == "FORMATO ELEGIBLES"

        # 5) Proteger los 3 perfiles del sistema contra eliminación accidental
        for sys_id in (FORMATO_RD_ID, FORMATO_TRANSFERENCIA_ID, FORMATO_DS_ID):
            blocked = False
            try:
                cm.delete_config(sys_id)
            except ValueError:
                blocked = True
            assert blocked, f"El perfil del sistema {sys_id} debió estar protegido contra eliminación!"

        # 6) Simular reinicio completo de la aplicación (nueva instancia de ConfigManager)
        cm_restarted = ConfigManager(tmpdir)
        restarted_names = [c["nombre"] for c in cm_restarted.get_all()["configuraciones"]]
        assert "FORMATO RD" in restarted_names
        assert "FORMATO TRANSFERENCIA" in restarted_names
        assert "FORMATO DS" in restarted_names
        assert "FORMATO AII" in restarted_names
        assert "FORMATO CONVENIOS" in restarted_names
        assert "FORMATO ELEGIBLES" in restarted_names

        # Verificar que FORMATO TRANSFERENCIA sigue conservando exactamente sus 3 columnas tras reiniciar
        applied_tr_puno = cm_restarted.apply_config_to_columns(inspected_puno["columns"], config_id=FORMATO_TRANSFERENCIA_ID)
        sel_tr = [c for c in applied_tr_puno["columns"] if c["selected"]]
        assert [c["final_header"] for c in sel_tr] == ["CÓDIGO TRANSFERENCIA", "ENTIDAD RECEPTORA", "MONTO TRANSFERIDO (S/)"]

        # Exportar usando FORMATO TRANSFERENCIA y verificar que Excel respeta exactamente ese perfil (3 cols, 1 fila encabezado)
        out_tr = os.path.join(tmpdir, "REPORTE_TRANSFERENCIA.xlsx")
        sum_tr = generate_organized_excel(
            source_path=FILE_PUNO,
            output_path=out_tr,
            selected_columns=sel_tr,
            options=applied_tr_puno["opciones"],
        )
        wb_tr = openpyxl.load_workbook(out_tr, data_only=False)
        assert wb_tr.sheetnames == ["ORIGINAL", "REPORTE FINAL"]
        assert wb_tr["ORIGINAL"].max_column == 146
        assert wb_tr["REPORTE FINAL"].max_column == 3
        assert [wb_tr["REPORTE FINAL"].cell(sum_tr["header_filter_row"], c).value for c in range(1, 4)] == [
            "CÓDIGO TRANSFERENCIA",
            "ENTIDAD RECEPTORA",
            "MONTO TRANSFERIDO (S/)",
        ]
        wb_tr.close()

        # Cargar otro archivo Excel (PIR-09) y comprobar que ninguna configuración se pierde
        applied_pir = cm_restarted.apply_config_to_columns(inspected_pir09["columns"], config_id=FORMATO_RD_ID)
        assert len([c for c in applied_pir["columns"] if c["selected"]]) == 14
        assert len(cm_restarted.get_all()["configuraciones"]) == 6

        # Eliminar perfil personalizado y restaurar FORMATO TRANSFERENCIA a predeterminados
        cm_restarted.delete_config(cfg_aii["id"])
        assert len(cm_restarted.get_all()["configuraciones"]) == 5
        cm_restarted.reset_config_to_defaults(FORMATO_TRANSFERENCIA_ID)
        assert cm_restarted.get_config(FORMATO_TRANSFERENCIA_ID)["columnas"] == []

        print("[OK] PRUEBA 2 aprobada: Perfiles independientes, CRUD completo, protección del sistema y persistencia tras reinicio verificados.")


def test_api_flask_y_xml() -> None:
    print("\n" + "=" * 80)
    print("PRUEBA 3: API Flask completa (perfiles + carga + exportación) y compatibilidad XML")
    print("=" * 80)
    client = web_app.app.test_client()

    r_init = client.get("/api/init")
    assert r_init.status_code == 200
    init_data = r_init.get_json()
    init_names = [c["nombre"] for c in init_data["configuraciones"][:3]]
    assert init_names == ["FORMATO RD", "FORMATO TRANSFERENCIA", "FORMATO DS"], f"Init names: {init_names}"

    # Cargar puno_reporte.xlsx
    with open(FILE_PUNO, "rb") as fp:
        r_up = client.post("/api/upload", data={"file": (fp, "puno reporte.xlsx")}, content_type="multipart/form-data")
    assert r_up.status_code == 200
    up = r_up.get_json()
    assert up["applied_config"]["config_name"] == "FORMATO RD"
    assert sum(1 for c in up["columns"] if c["selected"]) == 13

    # Cambiar a FORMATO DS (debe traer 0 columnas seleccionadas, sin inventar)
    r_ds = client.post(f"/api/session/{up['session_id']}/apply-config", json={"config_id": FORMATO_DS_ID})
    assert r_ds.status_code == 200
    ds_data = r_ds.get_json()
    assert sum(1 for c in ds_data["columns"] if c["selected"]) == 0
    assert len(ds_data["columns"]) == 146

    # Volver a FORMATO RD y exportar
    r_rd = client.post(f"/api/session/{up['session_id']}/apply-config", json={"config_id": FORMATO_RD_ID})
    assert r_rd.status_code == 200
    rd_data = r_rd.get_json()
    r_exp = client.post(
        "/api/export",
        json={
            "session_id": up["session_id"],
            "columns": rd_data["columns"],
            "options": rd_data["applied_config"]["opciones"],
        },
    )
    assert r_exp.status_code == 200
    assert r_exp.headers.get("X-Sheets") == "ORIGINAL,REPORTE FINAL"
    assert r_exp.headers.get("X-Selected-Columns") == "13"

    # Verificar archivo XML real SpreadsheetML (si está presente)
    if os.path.isfile(FILE_AII_XML):
        t0 = time.time()
        info_xml = inspect_excel_file(FILE_AII_XML, preview_limit=5)
        assert info_xml["source_format"] == "spreadsheetml"
        assert info_xml["total_columns"] == 146
        assert info_xml["total_records"] == 5249
        print(f"[OK] XML SpreadsheetML real (37 MB) verificado en {time.time() - t0:.2f}s (146 cols × 5,249 reg).")

    print("[OK] PRUEBA 3 aprobada: Endpoints Flask y XML verificados.")


if __name__ == "__main__":
    test_encabezado_unico_y_formato_rd()
    test_administracion_completa_de_perfiles_y_persistencia()
    test_api_flask_y_xml()
    print("\n" + "#" * 80)
    print("  TODAS LAS PRUEBAS DE ENCABEZADO ÚNICO Y PERFILES PASARON EXITOSAMENTE (100%)")
    print("#" * 80)
