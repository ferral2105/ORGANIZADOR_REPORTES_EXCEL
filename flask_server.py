"""Servidor web Flask para ORGANIZADOR DE REPORTES EXCEL.

Ejecutar con:
    py app.py
Y abrir en el navegador:
    http://127.0.0.1:5050
"""

from __future__ import annotations

import os
import shutil
import threading
import time
import uuid
import webbrowser
from typing import Any

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

from core.config_manager import FORMATO_RD_ID, ConfigManager
from core.excel_exporter import THEMES, generate_organized_excel
from core.excel_reader import inspect_excel_file

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "salidas")
CONFIG_DIR = os.path.join(BASE_DIR, "config")
SAMPLES_DIR = os.path.join(BASE_DIR, "pruebas")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200 MB

config_manager = ConfigManager(CONFIG_DIR)

# Sesiones activas en memoria: session_id -> dict con ruta de archivo y metadatos
SESSIONS: dict[str, dict[str, Any]] = {}


def _list_sample_files() -> list[dict[str, Any]]:
    if not os.path.isdir(SAMPLES_DIR):
        return []
    files = []
    for fname in sorted(os.listdir(SAMPLES_DIR)):
        if fname.lower().endswith((".xlsx", ".xls", ".xml")) and not fname.startswith("~$"):
            fpath = os.path.join(SAMPLES_DIR, fname)
            files.append({
                "name": fname,
                "size_kb": round(os.path.getsize(fpath) / 1024, 1),
            })
    return files


def _build_session_payload(
    session_id: str,
    file_path: str,
    display_name: str,
    sheet_name: str | None = None,
    config_id: str | None = None,
) -> dict[str, Any]:
    inspected = inspect_excel_file(file_path, sheet_name=sheet_name, preview_limit=60)
    applied = config_manager.apply_config_to_columns(inspected["columns"], config_id=config_id)

    opciones = applied["opciones"]
    if not opciones.get("titulo_reporte") and inspected.get("detected_title"):
        opciones["titulo_reporte"] = inspected["detected_title"]

    SESSIONS[session_id] = {
        "file_path": file_path,
        "display_name": display_name,
        "sheet_name": inspected["sheet_name"],
        "inspected": inspected,
        "created_at": time.time(),
    }

    return {
        "session_id": session_id,
        "file_info": {
            "file_name": display_name,
            "source_format": inspected.get("source_format", "xlsx"),
            "source_format_label": inspected.get("source_format_label", "Excel (.xlsx)"),
            "sheet_names": inspected["sheet_names"],
            "sheet_name": inspected["sheet_name"],
            "total_sheet_rows": inspected["total_sheet_rows"],
            "header_rows": inspected["header_rows"],
            "data_start_row": inspected["data_start_row"],
            "total_records": inspected["total_records"],
            "total_columns": inspected["total_columns"],
            "has_total_row": inspected["has_total_row"],
            "detected_title": inspected["detected_title"],
        },
        "applied_config": {
            "config_id": applied["config_id"],
            "config_name": applied["config_name"],
            "es_sistema": applied.get("es_sistema", False),
            "actualizado_en": applied.get("actualizado_en", ""),
            "order_mode": applied.get("order_mode", "institucional"),
            "matched_count": applied["matched_count"],
            "configured_columns_count": applied.get("configured_columns_count", 0),
            "opciones": opciones,
        },
        "columns": applied["columns"],
        "raw_excel_columns": inspected["columns"],
        "preview_rows": inspected["preview_rows"],
        "column_sums": inspected.get("column_sums", {}),
    }


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/init", methods=["GET"])
def api_init():
    cfg_data = config_manager.get_all()
    return jsonify({
        "active_config_id": cfg_data.get("active_config_id"),
        "configuraciones": cfg_data.get("configuraciones", []),
        "equivalencias": cfg_data.get("equivalencias", {}),
        "themes": [
            {
                "id": k,
                "name": v["name"],
                "header_fill": f"#{v['single_header_fill']}",
                "header_font": f"#{v['single_header_font']}",
            }
            for k, v in THEMES.items()
        ],
        "sample_files": _list_sample_files(),
    })


@app.route("/api/upload", methods=["POST"])
def api_upload():
    config_id = request.form.get("config_id") or None
    sheet_name = request.form.get("sheet_name") or None

    sample_name = request.form.get("sample_file")
    if sample_name:
        safe_name = os.path.basename(sample_name)
        src_sample = os.path.join(SAMPLES_DIR, safe_name)
        if not os.path.isfile(src_sample):
            return jsonify({"error": f"No se encontró el archivo de prueba: {safe_name}"}), 404
        session_id = uuid.uuid4().hex[:12]
        ext = os.path.splitext(safe_name)[1].lower()
        dest_path = os.path.join(UPLOAD_DIR, f"{session_id}{ext}")
        shutil.copy2(src_sample, dest_path)
        try:
            payload = _build_session_payload(session_id, dest_path, safe_name, sheet_name=sheet_name, config_id=config_id)
            return jsonify(payload)
        except Exception as exc:
            return jsonify({"error": f"Error al analizar el archivo: {exc}"}), 400

    if "file" not in request.files:
        return jsonify({"error": "No se recibió ningún archivo."}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "Nombre de archivo inválido."}), 400

    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in (".xlsx", ".xls", ".xml"):
        return jsonify({"error": "Formato no soportado. Cargue un archivo Excel (.xlsx, .xls) o XML de Excel (.xml)."}), 400

    session_id = uuid.uuid4().hex[:12]
    original_display_name = file.filename
    dest_path = os.path.join(UPLOAD_DIR, f"{session_id}_{secure_filename(file.filename) or 'archivo' + ext}")
    file.save(dest_path)

    try:
        payload = _build_session_payload(session_id, dest_path, original_display_name, sheet_name=sheet_name, config_id=config_id)
        return jsonify(payload)
    except Exception as exc:
        return jsonify({"error": f"Error al analizar el archivo: {exc}"}), 400


@app.route("/api/session/<session_id>/apply-config", methods=["POST"])
def api_apply_config(session_id: str):
    session = SESSIONS.get(session_id)
    if not session:
        return jsonify({"error": "Sesión expirada. Vuelva a cargar el archivo."}), 404

    body = request.get_json(silent=True) or {}
    config_id = body.get("config_id")
    sheet_name = body.get("sheet_name") or session.get("sheet_name")

    if sheet_name != session.get("sheet_name"):
        payload = _build_session_payload(
            session_id,
            session["file_path"],
            session["display_name"],
            sheet_name=sheet_name,
            config_id=config_id,
        )
        return jsonify(payload)

    inspected = session["inspected"]
    applied = config_manager.apply_config_to_columns(inspected["columns"], config_id=config_id)
    opciones = applied["opciones"]
    if not opciones.get("titulo_reporte") and inspected.get("detected_title"):
        opciones["titulo_reporte"] = inspected["detected_title"]

    return jsonify({
        "applied_config": {
            "config_id": applied["config_id"],
            "config_name": applied["config_name"],
            "es_sistema": applied.get("es_sistema", False),
            "actualizado_en": applied.get("actualizado_en", ""),
            "order_mode": applied.get("order_mode", "personalizado"),
            "matched_count": applied["matched_count"],
            "configured_columns_count": applied.get("configured_columns_count", 0),
            "opciones": opciones,
        },
        "columns": applied["columns"],
    })


@app.route("/api/session/<session_id>/reset-institutional", methods=["POST"])
def api_reset_institutional(session_id: str):
    """Recupera los valores predeterminados del perfil indicado (o FORMATO RD por defecto)."""
    session = SESSIONS.get(session_id)
    if not session:
        return jsonify({"error": "Sesión expirada. Vuelva a cargar el archivo."}), 404

    body = request.get_json(silent=True) or {}
    config_id = body.get("config_id") or FORMATO_RD_ID
    persist_reset = bool(body.get("persist", False))

    inspected = session["inspected"]
    if persist_reset:
        config_manager.reset_config_to_defaults(config_id)
        applied = config_manager.apply_config_to_columns(inspected["columns"], config_id=config_id)
    elif config_id == FORMATO_RD_ID:
        applied = config_manager.apply_config_to_columns(
            inspected["columns"], config_id=FORMATO_RD_ID, use_canonical_institutional=True
        )
    else:
        applied = config_manager.apply_config_to_columns(inspected["columns"], config_id=config_id)

    opciones = applied["opciones"]
    if not opciones.get("titulo_reporte") and inspected.get("detected_title"):
        opciones["titulo_reporte"] = inspected["detected_title"]

    return jsonify({
        "applied_config": {
            "config_id": applied["config_id"],
            "config_name": applied["config_name"],
            "es_sistema": applied.get("es_sistema", False),
            "actualizado_en": applied.get("actualizado_en", ""),
            "order_mode": applied.get("order_mode", "institucional"),
            "matched_count": applied["matched_count"],
            "configured_columns_count": applied.get("configured_columns_count", 0),
            "opciones": opciones,
        },
        "columns": applied["columns"],
        "all": config_manager.get_all(),
    })


@app.route("/api/configs", methods=["GET"])
def api_get_configs():
    return jsonify(config_manager.get_all())


@app.route("/api/configs", methods=["POST"])
def api_create_config():
    body = request.get_json(silent=True) or {}
    try:
        created = config_manager.create_config(
            nombre=body.get("nombre", ""),
            descripcion=body.get("descripcion", ""),
            columnas=body.get("columnas", []),
            opciones=body.get("opciones", {}),
            activar=bool(body.get("activar", True)),
            mode=body.get("mode", "current"),
            source_config_id=body.get("source_config_id"),
        )
        return jsonify({
            "message": f"Nueva configuración '{created['nombre']}' creada correctamente sin alterar las demás.",
            "config": created,
            "all": config_manager.get_all(),
        }), 201
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/configs/<config_id>", methods=["PUT"])
def api_update_config(config_id: str):
    body = request.get_json(silent=True) or {}
    try:
        updated = config_manager.update_config(
            config_id=config_id,
            columnas=body.get("columnas", []),
            opciones=body.get("opciones"),
            nombre=body.get("nombre"),
            descripcion=body.get("descripcion"),
        )
        return jsonify({
            "message": f"Cambios guardados exclusivamente en '{updated['nombre']}' ({len(updated['columnas'])} columnas).",
            "config": updated,
            "all": config_manager.get_all(),
        })
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/configs/<config_id>/duplicate", methods=["POST"])
def api_duplicate_config(config_id: str):
    body = request.get_json(silent=True) or {}
    try:
        dup = config_manager.duplicate_config(
            config_id=config_id,
            new_name=body.get("nombre"),
            activar=bool(body.get("activar", True)),
        )
        return jsonify({
            "message": f"Configuración duplicada como '{dup['nombre']}' sin alterar el perfil original.",
            "config": dup,
            "all": config_manager.get_all(),
        }), 201
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/configs/<config_id>/rename", methods=["POST"])
def api_rename_config(config_id: str):
    body = request.get_json(silent=True) or {}
    try:
        renamed = config_manager.rename_config(config_id=config_id, new_name=body.get("nombre", ""))
        return jsonify({
            "message": f"Configuración renombrada a '{renamed['nombre']}'.",
            "config": renamed,
            "all": config_manager.get_all(),
        })
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/configs/<config_id>/reset", methods=["POST"])
def api_reset_config(config_id: str):
    try:
        reset_prof = config_manager.reset_config_to_defaults(config_id)
        return jsonify({
            "message": f"Se recuperaron los valores predeterminados de '{reset_prof['nombre']}'.",
            "config": reset_prof,
            "all": config_manager.get_all(),
        })
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/configs/<config_id>/activate", methods=["POST"])
def api_activate_config(config_id: str):
    try:
        cfg = config_manager.set_active_config(config_id)
        return jsonify({
            "message": f"'{cfg['nombre']}' establecida como configuración predeterminada para futuras cargas.",
            "active_config_id": cfg["id"],
        })
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404


@app.route("/api/configs/<config_id>", methods=["DELETE"])
def api_delete_config(config_id: str):
    try:
        config_manager.delete_config(config_id)
        return jsonify({
            "message": "Configuración personalizada eliminada.",
            "all": config_manager.get_all(),
        })
    except KeyError as exc:
        return jsonify({"error": str(exc)}), 404
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400


@app.route("/api/export", methods=["POST"])
def api_export():
    body = request.get_json(silent=True) or {}
    session_id = body.get("session_id")
    session = SESSIONS.get(session_id)
    if not session:
        return jsonify({"error": "Sesión no encontrada o expirada. Vuelva a cargar el archivo."}), 404

    columns = body.get("columns") or []
    selected = [c for c in columns if c.get("selected")]
    selected.sort(key=lambda c: int(c.get("order", 999999)))

    if not selected:
        return jsonify({"error": "Debe marcar al menos una columna para generar el REPORTE FINAL."}), 400

    options = body.get("options") or {}
    out_filename = "REPORTE_ORGANIZADO.xlsx"
    unique_out_path = os.path.join(OUTPUT_DIR, f"REPORTE_ORGANIZADO_{session_id}.xlsx")
    latest_out_path = os.path.join(OUTPUT_DIR, out_filename)

    try:
        summary = generate_organized_excel(
            source_path=session["file_path"],
            output_path=unique_out_path,
            selected_columns=selected,
            sheet_name=session.get("sheet_name"),
            options=options,
        )
        shutil.copy2(unique_out_path, latest_out_path)
    except Exception as exc:
        return jsonify({"error": f"Error al generar REPORTE_ORGANIZADO.xlsx: {exc}"}), 500

    response = send_file(
        unique_out_path,
        as_attachment=True,
        download_name=out_filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.headers["X-Total-Records"] = str(summary["total_records"])
    response.headers["X-Selected-Columns"] = str(summary["selected_columns_count"])
    response.headers["X-Sheets"] = ",".join(summary["sheets"])
    return response


def _open_browser_delayed(url: str) -> None:
    time.sleep(1.2)
    try:
        webbrowser.open(url)
    except Exception:
        pass


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5050"))
    url = f"http://127.0.0.1:{port}"
    print("=" * 68)
    print("  ORGANIZADOR DE REPORTES EXCEL (Dos Hojas: ORIGINAL + REPORTE FINAL)")
    print(f"  Servidor activo en: {url}")
    print("  Presione Ctrl+C para detener.")
    print("=" * 68)
    if os.environ.get("NO_BROWSER") != "1":
        threading.Thread(target=_open_browser_delayed, args=(url,), daemon=True).start()
    app.run(host="127.0.0.1", port=port, debug=False)
