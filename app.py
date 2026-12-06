"""Aplicación web Streamlit para ORGANIZADOR DE REPORTES EXCEL.

Punto de entrada único de la interfaz visual:
    streamlit run app.py
Se ejecuta por defecto en http://localhost:8502 (configurado en .streamlit/config.toml).
"""

from __future__ import annotations

import copy
import hashlib
import importlib
import io
import json
import os
import shutil
import uuid
from typing import Any

import openpyxl
import pandas as pd
import streamlit as st
import streamlit.components.v2 as v2

import core.excel_exporter as _excel_exporter_mod
from core.config_manager import (
    FORMATO_RD_ID,
    ConfigManager,
    default_presentation_options,
)
from core.excel_reader import inspect_excel_file

importlib.reload(_excel_exporter_mod)
THEMES = _excel_exporter_mod.THEMES
generate_organized_excel = _excel_exporter_mod.generate_organized_excel

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "salidas")
CONFIG_DIR = os.path.join(BASE_DIR, "config")
SAMPLES_DIR = os.path.join(BASE_DIR, "pruebas")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

FORMAT_OPTIONS = ["auto", "text", "code", "integer", "currency", "date"]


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


def _get_config_manager() -> ConfigManager:
    if "config_manager" not in st.session_state:
        st.session_state.config_manager = ConfigManager(CONFIG_DIR)
    return st.session_state.config_manager


def _init_session_state() -> None:
    cm = _get_config_manager()
    defaults = {
        "file_path": None,
        "display_name": None,
        "sheet_name": None,
        "inspected": None,
        "current_config_id": cm.get_all().get("active_config_id", FORMATO_RD_ID),
        "columns": [],
        "options": default_presentation_options(),
        "order_mode": "institucional",
        "last_upload_key": None,
        "generated_excel_bytes": None,
        "generated_summary": None,
        "generated_signature": None,
        "col_widget_rev": 0,
        "last_dnd_nonce": None,
        "col_page": 0,
        "session_id": uuid.uuid4().hex[:12],
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _load_file_into_state(
    file_path: str,
    display_name: str,
    sheet_name: str | None = None,
    config_id: str | None = None,
) -> None:
    cm = _get_config_manager()
    inspected = inspect_excel_file(file_path, sheet_name=sheet_name, preview_limit=60)
    target_cfg_id = config_id or st.session_state.current_config_id
    applied = cm.apply_config_to_columns(inspected["columns"], config_id=target_cfg_id)

    opciones = applied["opciones"]
    if not opciones.get("titulo_reporte") and inspected.get("detected_title"):
        opciones["titulo_reporte"] = inspected["detected_title"]

    st.session_state.file_path = file_path
    st.session_state.display_name = display_name
    st.session_state.sheet_name = inspected["sheet_name"]
    st.session_state.inspected = inspected
    st.session_state.current_config_id = applied["config_id"]
    st.session_state.columns = applied["columns"]
    st.session_state.options = opciones
    st.session_state.order_mode = applied.get("order_mode", "institucional")
    st.session_state.generated_excel_bytes = None
    st.session_state.generated_summary = None
    st.session_state.generated_signature = None
    st.session_state.col_widget_rev = int(st.session_state.get("col_widget_rev", 0)) + 1
    st.session_state.col_page = 0


def _apply_config_to_current_file(config_id: str, use_canonical_institutional: bool = False) -> None:
    cm = _get_config_manager()
    inspected = st.session_state.inspected
    if not inspected:
        cfg = cm.get_config(config_id)
        st.session_state.current_config_id = cfg["id"]
        st.session_state.options = copy.deepcopy(cfg.get("opciones", default_presentation_options()))
        return

    applied = cm.apply_config_to_columns(
        inspected["columns"],
        config_id=config_id,
        use_canonical_institutional=use_canonical_institutional,
    )
    opciones = applied["opciones"]
    if not opciones.get("titulo_reporte") and inspected.get("detected_title"):
        opciones["titulo_reporte"] = inspected["detected_title"]

    st.session_state.current_config_id = applied["config_id"]
    st.session_state.columns = applied["columns"]
    st.session_state.options = opciones
    st.session_state.order_mode = applied.get("order_mode", "personalizado")
    st.session_state.generated_excel_bytes = None
    st.session_state.generated_summary = None
    st.session_state.generated_signature = None
    st.session_state.col_widget_rev = int(st.session_state.get("col_widget_rev", 0)) + 1
    st.session_state.col_page = 0


def _renumber_columns(cols: list[dict[str, Any]]) -> list[dict[str, Any]]:
    ordered = sorted(cols, key=lambda c: (int(c.get("order", 999999)), int(c.get("col_index", 0))))
    for idx, col in enumerate(ordered, start=1):
        col["order"] = idx
    return ordered


def _move_column_to_target(cols: list[dict[str, Any]], from_cid: int, to_cid: int) -> list[dict[str, Any]]:
    ordered = _renumber_columns(cols)
    from_pos = next((i for i, c in enumerate(ordered) if int(c["col_index"]) == int(from_cid)), None)
    to_pos = next((i for i, c in enumerate(ordered) if int(c["col_index"]) == int(to_cid)), None)
    if from_pos is None or to_pos is None or from_pos == to_pos:
        return ordered
    moved = ordered.pop(from_pos)
    ordered.insert(to_pos, moved)
    for idx, col in enumerate(ordered, start=1):
        col["order"] = idx
    return ordered


def _move_column_step(
    cols: list[dict[str, Any]], visible_cids: list[int], cid: int, delta: int
) -> list[dict[str, Any]]:
    if cid not in visible_cids:
        return _renumber_columns(cols)
    vis_idx = visible_cids.index(cid)
    target_idx = vis_idx + delta
    if target_idx < 0 or target_idx >= len(visible_cids):
        return _renumber_columns(cols)
    return _move_column_to_target(cols, cid, visible_cids[target_idx])


_UNIFIED_COLUMNS_TABLE = v2.component(
    "unified_columns_table",
    html="",
    css="""
    .uct-wrap {
        font-family: system-ui, -apple-system, Segoe UI, sans-serif;
        border: 1px solid #CBD5E1;
        border-radius: 8px;
        background: #FFFFFF;
        overflow: hidden;
    }
    .uct-pager {
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 8px;
        padding: 8px 12px;
        background: #F8FAFC;
        border-bottom: 1px solid #E2E8F0;
        font-size: 12px;
        color: #334155;
    }
    .uct-page-pills {
        display: flex;
        align-items: center;
        gap: 4px;
        flex-wrap: wrap;
    }
    .uct-page-btn {
        border: 1px solid #CBD5E1;
        background: #FFFFFF;
        color: #1E293B;
        border-radius: 5px;
        padding: 3px 9px;
        font-size: 12px;
        cursor: pointer;
        transition: all 0.12s;
    }
    .uct-page-btn:hover:not(:disabled) { border-color: #2563EB; color: #1D4ED8; background: #EFF6FF; }
    .uct-page-btn.active { background: #1B365D; color: #FFFFFF; border-color: #1B365D; font-weight: 600; }
    .uct-page-btn.drop-page { border: 2px dashed #1D4ED8; background: #DBEAFE; color: #1E40AF; }
    .uct-page-btn:disabled { opacity: 0.45; cursor: not-allowed; }
    .uct-scroll {
        max-height: 540px;
        overflow: auto;
    }
    .uct-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 12.5px;
    }
    .uct-table thead th {
        position: sticky;
        top: 0;
        z-index: 2;
        background: #F1F5F9;
        color: #1E293B;
        font-weight: 700;
        font-size: 12px;
        text-align: left;
        padding: 7px 5px;
        border-bottom: 2px solid #CBD5E1;
        white-space: nowrap;
    }
    .uct-table tbody tr {
        border-bottom: 1px solid #E2E8F0;
        transition: background 0.1s;
    }
    .uct-table tbody tr:hover { background: #F8FAFC; }
    .uct-table tbody tr.dragging { opacity: 0.45; background: #EFF6FF; }
    .uct-table tbody tr.drag-over { border-top: 3px solid #1D4ED8; background: #EFF6FF; }
    .uct-table td {
        padding: 3px 5px;
        vertical-align: middle;
    }
    .uct-handle {
        display: inline-block;
        cursor: grab;
        font-size: 16px;
        font-weight: 700;
        color: #64748B;
        padding: 2px 6px;
        letter-spacing: -2px;
        user-select: none;
    }
    .uct-handle:active { cursor: grabbing; }
    .uct-move-btn {
        border: 1px solid #CBD5E1;
        background: #FFFFFF;
        color: #1E293B;
        border-radius: 4px;
        width: 26px;
        height: 26px;
        font-size: 13px;
        font-weight: 700;
        cursor: pointer;
        line-height: 1;
    }
    .uct-move-btn:hover:not(:disabled) { border-color: #2563EB; background: #EFF6FF; color: #1D4ED8; }
    .uct-move-btn:disabled { opacity: 0.35; cursor: not-allowed; }
    .uct-order-pill {
        display: inline-block;
        min-width: 28px;
        text-align: center;
        font-weight: 700;
        font-size: 12px;
        color: #1E293B;
        background: #E2E8F0;
        border-radius: 4px;
        padding: 3px 6px;
    }
    .uct-orig {
        color: #475569;
        font-size: 12px;
        max-width: 190px;
        word-break: break-word;
    }
    .uct-input, .uct-select {
        width: 100%;
        box-sizing: border-box;
        border: 1px solid #CBD5E1;
        border-radius: 5px;
        padding: 5px 7px;
        font-size: 12.5px;
        color: #0F172A;
        background: #FFFFFF;
    }
    .uct-input:focus, .uct-select:focus {
        outline: none;
        border-color: #2563EB;
        box-shadow: 0 0 0 2px rgba(37, 99, 235, 0.15);
    }
    .uct-width { width: 70px; }
    .uct-chk { width: 16px; height: 16px; cursor: pointer; accent-color: #1B365D; }
    """,
    js="""
    export default function(component) {
        const { data, setTriggerValue, parentElement } = component;
        let isMounted = true;
        let root = parentElement.querySelector('#uct-root');
        if (!root) {
            root = document.createElement('div');
            root.id = 'uct-root';
            parentElement.appendChild(root);
        }
        const safeTrigger = (name, val) => {
            if (isMounted) {
                setTriggerValue(name, val);
            }
        };
        const items = (data && data.items) ? data.items : [];
        const fmtOpts = (data && data.format_options) ? data.format_options : ['auto'];

        let dragCid = null;
        let allowDrag = false;
        const nonce = () => `${Date.now()}_${Math.random()}`;
        const esc = (s) => String(s ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');

        const rowsHtml = items.map((it) => {
            const optsHtml = fmtOpts.map((opt) =>
                `<option value="${esc(opt)}" ${opt === it.format ? 'selected' : ''}>${esc(opt)}</option>`
            ).join('');
            const widthVal = (it.width !== null && it.width !== undefined && it.width !== '') ? esc(it.width) : '';
            return `
                <tr draggable="true" data-cid="${it.cid}">
                    <td style="text-align:center;"><span class="uct-handle" title="Arrastrar para reordenar">⋮⋮</span></td>
                    <td style="text-align:center;"><button type="button" class="uct-move-btn uct-up" data-cid="${it.cid}" ${it.is_first ? 'disabled' : ''} title="Subir una posición">↑</button></td>
                    <td style="text-align:center;"><button type="button" class="uct-move-btn uct-down" data-cid="${it.cid}" ${it.is_last ? 'disabled' : ''} title="Bajar una posición">↓</button></td>
                    <td style="text-align:center;"><span class="uct-order-pill">${it.order}</span></td>
                    <td style="text-align:center;"><input type="checkbox" class="uct-chk" data-cid="${it.cid}" ${it.selected ? 'checked' : ''} /></td>
                    <td class="uct-orig">${esc(it.orig)}</td>
                    <td><input type="text" class="uct-input uct-grp" data-cid="${it.cid}" value="${esc(it.group)}" placeholder="Sin grupo" /></td>
                    <td><input type="text" class="uct-input uct-fin" data-cid="${it.cid}" value="${esc(it.final)}" /></td>
                    <td><select class="uct-select uct-fmt" data-cid="${it.cid}">${optsHtml}</select></td>
                    <td><input type="number" class="uct-input uct-width uct-wid" data-cid="${it.cid}" min="4" max="120" step="1" value="${widthVal}" placeholder="Auto" /></td>
                </tr>`;
        }).join('');

        root.innerHTML = `
            <div class="uct-wrap">
                <div class="uct-scroll">
                    <table class="uct-table">
                        <thead>
                            <tr>
                                <th style="text-align:center;width:36px;">Mover</th>
                                <th style="text-align:center;width:32px;">↑</th>
                                <th style="text-align:center;width:32px;">↓</th>
                                <th style="text-align:center;width:54px;">Orden</th>
                                <th style="text-align:center;width:58px;">Incluir</th>
                                <th>Encabezado original</th>
                                <th>Agrupación</th>
                                <th>Encabezado final</th>
                                <th style="width:110px;">Formato</th>
                                <th style="width:82px;">Ancho</th>
                            </tr>
                        </thead>
                        <tbody>${rowsHtml}</tbody>
                    </table>
                </div>
            </div>`;

        const rows = root.querySelectorAll('tbody tr');
        rows.forEach((row) => {
            const handle = row.querySelector('.uct-handle');
            if (handle) {
                handle.addEventListener('mousedown', () => { allowDrag = true; });
            }
            row.addEventListener('dragstart', (e) => {
                const tag = (e.target && e.target.tagName) ? e.target.tagName.toLowerCase() : '';
                if (!allowDrag && (tag === 'input' || tag === 'select' || tag === 'button')) {
                    e.preventDefault();
                    return;
                }
                dragCid = row.getAttribute('data-cid');
                row.classList.add('dragging');
                if (e.dataTransfer) {
                    e.dataTransfer.effectAllowed = 'move';
                    e.dataTransfer.setData('text/plain', dragCid);
                }
            });
            row.addEventListener('dragend', () => {
                allowDrag = false;
                row.classList.remove('dragging');
                rows.forEach((r) => r.classList.remove('drag-over'));
                root.querySelectorAll('.uct-page-btn').forEach((b) => b.classList.remove('drop-page'));
            });
            row.addEventListener('dragover', (e) => {
                e.preventDefault();
                if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
                row.classList.add('drag-over');
            });
            row.addEventListener('dragleave', () => row.classList.remove('drag-over'));
            row.addEventListener('drop', (e) => {
                e.preventDefault();
                row.classList.remove('drag-over');
                const fromCid = dragCid || (e.dataTransfer ? e.dataTransfer.getData('text/plain') : null);
                const toCid = row.getAttribute('data-cid');
                if (fromCid && toCid && fromCid !== toCid) {
                    safeTrigger('action', {
                        type: 'reorder',
                        from_cid: Number(fromCid),
                        to_cid: Number(toCid),
                        nonce: nonce(),
                    });
                }
            });
        });

        // Up / Down buttons
        root.querySelectorAll('.uct-up').forEach((btn) => {
            btn.addEventListener('click', () => {
                safeTrigger('action', { type: 'step', cid: Number(btn.getAttribute('data-cid')), delta: -1, nonce: nonce() });
            });
        });
        root.querySelectorAll('.uct-down').forEach((btn) => {
            btn.addEventListener('click', () => {
                safeTrigger('action', { type: 'step', cid: Number(btn.getAttribute('data-cid')), delta: 1, nonce: nonce() });
            });
        });

        // Inline edits
        const sendEdit = (cid, field, value) => {
            safeTrigger('action', { type: 'edit', cid: Number(cid), field, value, nonce: nonce() });
        };
        root.querySelectorAll('.uct-chk').forEach((el) => {
            el.addEventListener('change', () => sendEdit(el.getAttribute('data-cid'), 'selected', el.checked));
        });
        root.querySelectorAll('.uct-grp').forEach((el) => {
            el.addEventListener('change', () => sendEdit(el.getAttribute('data-cid'), 'group_header', el.value));
        });
        root.querySelectorAll('.uct-fin').forEach((el) => {
            el.addEventListener('change', () => sendEdit(el.getAttribute('data-cid'), 'final_header', el.value));
        });
        root.querySelectorAll('.uct-fmt').forEach((el) => {
            el.addEventListener('change', () => sendEdit(el.getAttribute('data-cid'), 'format', el.value));
        });
        root.querySelectorAll('.uct-wid').forEach((el) => {
            el.addEventListener('change', () => sendEdit(el.getAttribute('data-cid'), 'width', el.value === '' ? null : Number(el.value)));
        });

        return () => {
            isMounted = false;
        };
    }
    """,
)


def _handle_unified_table_action(
    payload: dict[str, Any], filtered: list[dict[str, Any]]
) -> bool:
    """Procesa acciones de la tabla única (drag&drop, ↑/↓, edición inline)."""
    if not isinstance(payload, dict):
        return False
    nonce = payload.get("nonce")
    if nonce and nonce == st.session_state.get("last_dnd_nonce"):
        return False
    st.session_state.last_dnd_nonce = nonce

    act_type = payload.get("type")
    visible_cids = [int(c["col_index"]) for c in filtered]

    if act_type == "reorder":
        from_cid = int(payload["from_cid"])
        to_cid = int(payload["to_cid"])
        st.session_state.columns = _move_column_to_target(st.session_state.columns, from_cid, to_cid)
        st.session_state.order_mode = "personalizado"
        st.session_state.generated_excel_bytes = None
        return True

    if act_type == "step":
        cid = int(payload["cid"])
        delta = int(payload["delta"])
        st.session_state.columns = _move_column_step(st.session_state.columns, visible_cids, cid, delta)
        st.session_state.order_mode = "personalizado"
        st.session_state.generated_excel_bytes = None
        return True

    if act_type == "edit":
        cid = int(payload["cid"])
        field = str(payload.get("field", ""))
        val = payload.get("value")
        for col in st.session_state.columns:
            if int(col["col_index"]) == cid:
                if field == "selected":
                    col["selected"] = bool(val)
                elif field == "group_header":
                    col["group_header"] = str(val or "").strip()
                elif field == "final_header":
                    col["final_header"] = str(val or col["original_header"])
                elif field == "format":
                    col["format"] = str(val) if val in FORMAT_OPTIONS else "auto"
                elif field == "width":
                    col["width"] = float(val) if val not in (None, "") else None
                st.session_state.generated_excel_bytes = None
                return True
    return False


def _build_columns_payload_for_save() -> list[dict[str, Any]]:
    selected = [c for c in st.session_state.columns if c.get("selected")]
    selected.sort(key=lambda c: int(c.get("order", 999999)))
    return [
        {
            "original_header": c["original_header"],
            "final_header": c.get("final_header") or c["original_header"],
            "group_header": str(c.get("group_header") or "").strip(),
            "format": c.get("format") or "auto",
            "width": c.get("width"),
            "selected": True,
            "order": idx,
        }
        for idx, c in enumerate(selected, start=1)
    ]


def _render_header() -> None:
    logo_llamkasun = os.path.join(BASE_DIR, "assets", "logos", "logo_llamkasun.png")
    logo_mtpe = os.path.join(BASE_DIR, "assets", "logos", "logo_mtpe.png")

    col_l, col_c, col_r = st.columns([1.2, 3.2, 1.4], vertical_alignment="center")
    with col_l:
        if os.path.isfile(logo_llamkasun):
            st.image(logo_llamkasun, width=210)
    with col_c:
        st.markdown(
            """
            <div style="text-align:center; padding: 4px 8px;">
                <h1 style="margin:0; color:#1B365D; font-size:1.85rem; font-weight:800; letter-spacing:0.4px;">
                    ORGANIZADOR DE REPORTES DE EXCEL
                </h1>
                <p style="margin:4px 0 0 0; color:#334155; font-size:0.98rem; font-weight:500;">
                    Herramienta para la organización, estructuración y generación de reportes institucionales
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_r:
        if os.path.isfile(logo_mtpe):
            st.image(logo_mtpe, width=240)

    st.markdown(
        '<hr style="margin:6px 0 16px 0; border:none; border-top:2px solid #1B365D;">',
        unsafe_allow_html=True,
    )


def _render_upload_section() -> None:
    st.subheader("1. Cargar reporte del sistema (Excel o XML)")

    uploaded = st.file_uploader(
        "Seleccione un archivo Excel (.xlsx, .xls) o XML de Excel (.xml)",
        type=["xlsx", "xls", "xml"],
        key="excel_uploader",
    )
    if uploaded is not None:
        upload_key = f"{uploaded.name}:{uploaded.size}"
        if st.session_state.last_upload_key != upload_key:
            safe_name = os.path.basename(uploaded.name)
            dest_path = os.path.join(UPLOAD_DIR, f"{st.session_state.session_id}_{safe_name}")
            with open(dest_path, "wb") as f:
                f.write(uploaded.getbuffer())
            try:
                _load_file_into_state(dest_path, safe_name)
                st.session_state.last_upload_key = upload_key
                st.success(f"Archivo '{safe_name}' cargado correctamente.")
            except Exception as exc:
                st.error(f"Error al analizar el archivo: {exc}")

    inspected = st.session_state.inspected
    if inspected:
        sheet_names = inspected.get("sheet_names") or []
        if len(sheet_names) > 1:
            current_sheet = st.session_state.sheet_name
            selected_sheet = st.selectbox(
                "Hoja origen a procesar",
                options=sheet_names,
                index=sheet_names.index(current_sheet) if current_sheet in sheet_names else 0,
            )
            if selected_sheet != current_sheet:
                _load_file_into_state(
                    st.session_state.file_path,
                    st.session_state.display_name,
                    sheet_name=selected_sheet,
                    config_id=st.session_state.current_config_id,
                )
                st.rerun()

        selected_count = sum(1 for c in st.session_state.columns if c.get("selected"))
        cm = _get_config_manager()
        cfg_name = cm.get_config(st.session_state.current_config_id).get("nombre", "—")

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Archivo", st.session_state.display_name or "—")
        m2.metric("Formato", inspected.get("source_format_label", "Excel"))
        m3.metric("Registros totales", f"{inspected.get('total_records', 0):,}")
        m4.metric("Encabezados (Hoja 1)", inspected.get("total_columns", 0))
        m5.metric("Marcadas (Hoja 2)", f"{selected_count} · {cfg_name}")


def _render_config_manager() -> None:
    cm = _get_config_manager()
    cfg_data = cm.get_all()
    configs = cfg_data.get("configuraciones", [])
    active_id = cfg_data.get("active_config_id")

    if not configs:
        return

    st.divider()
    st.subheader("Configuración guardada (modelo institucional o perfiles personalizados)")

    cfg_ids = [c["id"] for c in configs]
    cfg_map = {c["id"]: c for c in configs}

    if st.session_state.current_config_id not in cfg_map:
        st.session_state.current_config_id = active_id if active_id in cfg_map else cfg_ids[0]

    def _format_cfg(cid: str) -> str:
        c = cfg_map[cid]
        badges = []
        if c.get("es_sistema"):
            badges.append("Sistema")
        if cid == active_id:
            badges.append("Por defecto")
        suffix = f" [{' · '.join(badges)}]" if badges else ""
        return f"{c['nombre']}{suffix}"

    c_sel, c_btn1, c_btn2 = st.columns([3, 1, 1])
    with c_sel:
        selected_cfg_id = st.selectbox(
            "Perfil de configuración",
            options=cfg_ids,
            index=cfg_ids.index(st.session_state.current_config_id),
            format_func=_format_cfg,
        )
    with c_btn1:
        st.write("")
        if st.button("Aplicar configuración", use_container_width=True):
            _apply_config_to_current_file(selected_cfg_id)
            st.toast(f"Configuración '{cfg_map[selected_cfg_id]['nombre']}' aplicada.")
            st.rerun()
    with c_btn2:
        st.write("")
        if st.button("★ Usar por defecto", use_container_width=True):
            cfg = cm.set_active_config(selected_cfg_id)
            st.toast(f"'{cfg['nombre']}' establecida como predeterminada.")
            st.rerun()

    current_cfg = cfg_map[selected_cfg_id]
    st.caption(
        f"Descripción: {current_cfg.get('descripcion') or 'Sin descripción'} · "
        f"Columnas configuradas: {len(current_cfg.get('columnas', []))} · "
        f"Actualizado: {current_cfg.get('actualizado_en') or '—'}"
    )

    a1, a2, a3, a4 = st.columns(4)
    with a1:
        if st.button("💾 Guardar cambios en este perfil", use_container_width=True, disabled=not st.session_state.inspected):
            try:
                updated = cm.update_config(
                    config_id=selected_cfg_id,
                    columnas=_build_columns_payload_for_save(),
                    opciones=st.session_state.options,
                )
                st.success(f"Cambios guardados en '{updated['nombre']}'.")
            except Exception as exc:
                st.error(str(exc))
    with a2:
        if st.button("↺ Recuperar predeterminados", use_container_width=True):
            cm.reset_config_to_defaults(selected_cfg_id)
            _apply_config_to_current_file(selected_cfg_id)
            st.toast(f"Valores predeterminados recuperados para '{current_cfg['nombre']}'.")
            st.rerun()
    with a3:
        if st.button("📋 Duplicar perfil", use_container_width=True):
            try:
                dup = cm.duplicate_config(selected_cfg_id, activar=True)
                _apply_config_to_current_file(dup["id"])
                st.success(f"Perfil duplicado como '{dup['nombre']}'.")
                st.rerun()
            except Exception as exc:
                st.error(str(exc))
    with a4:
        is_sys = bool(current_cfg.get("es_sistema"))
        if st.button("🗑 Eliminar perfil", use_container_width=True, disabled=is_sys):
            try:
                cm.delete_config(selected_cfg_id)
                st.session_state.current_config_id = FORMATO_RD_ID
                _apply_config_to_current_file(FORMATO_RD_ID)
                st.success("Configuración personalizada eliminada.")
                st.rerun()
            except Exception as exc:
                st.error(str(exc))

    with st.expander("➕ Crear nueva configuración o renombrar perfil"):
        tab_new, tab_rename = st.tabs(["Crear nueva configuración", "Cambiar nombre"])
        with tab_new:
            new_name = st.text_input("Nombre de la nueva configuración *", key="new_cfg_name")
            new_desc = st.text_input("Descripción (opcional)", key="new_cfg_desc")
            mode_label = st.radio(
                "Punto de partida",
                options=[
                    ("current", "Usar selección, encabezados y orden actuales"),
                    ("blank", "Crear desde cero (sin columnas marcadas)"),
                    ("from_config", "Partir de una configuración existente"),
                ],
                format_func=lambda x: x[1],
                horizontal=True,
            )
            mode_val = mode_label[0]
            source_id = None
            if mode_val == "from_config":
                source_id = st.selectbox(
                    "Configuración base",
                    options=cfg_ids,
                    format_func=_format_cfg,
                    key="new_cfg_source_sel",
                )
            set_default = st.checkbox("Establecer como predeterminada", value=True, key="new_cfg_default")
            if st.button("Guardar nueva configuración", type="primary"):
                try:
                    created = cm.create_config(
                        nombre=new_name,
                        descripcion=new_desc,
                        columnas=_build_columns_payload_for_save() if mode_val == "current" else [],
                        opciones=st.session_state.options,
                        activar=set_default,
                        mode=mode_val,
                        source_config_id=source_id,
                    )
                    _apply_config_to_current_file(created["id"])
                    st.success(f"Configuración '{created['nombre']}' creada.")
                    st.rerun()
                except Exception as exc:
                    st.error(str(exc))

        with tab_rename:
            rename_target = st.text_input(
                "Nuevo nombre para el perfil seleccionado",
                value=current_cfg["nombre"],
                disabled=bool(current_cfg.get("es_sistema")),
                key="rename_cfg_input",
            )
            if st.button("Confirmar cambio de nombre", disabled=bool(current_cfg.get("es_sistema"))):
                try:
                    renamed = cm.rename_config(selected_cfg_id, rename_target)
                    st.success(f"Renombrado a '{renamed['nombre']}'.")
                    st.rerun()
                except Exception as exc:
                    st.error(str(exc))


def _render_columns_editor() -> None:
    st.divider()
    st.subheader("2. Seleccionar y ordenar columnas para la Hoja 2 (REPORTE FINAL)")

    b1, b2, b3, b4, b5 = st.columns(5)
    with b1:
        if st.button("↺ Valores predeterminados", use_container_width=True):
            _apply_config_to_current_file(st.session_state.current_config_id)
            st.rerun()
    with b2:
        if st.button("Orden original Excel", use_container_width=True):
            for idx, col in enumerate(
                sorted(st.session_state.columns, key=lambda c: int(c.get("col_index", 0))),
                start=1,
            ):
                col["order"] = idx
            st.session_state.columns = _renumber_columns(st.session_state.columns)
            st.session_state.order_mode = "original"
            st.rerun()
    with b3:
        if st.button("⬆ Agrupar marcadas arriba", use_container_width=True):
            selected = sorted(
                [c for c in st.session_state.columns if c.get("selected")],
                key=lambda c: int(c.get("order", 999999)),
            )
            unselected = sorted(
                [c for c in st.session_state.columns if not c.get("selected")],
                key=lambda c: int(c.get("order", 999999)),
            )
            combined = selected + unselected
            for idx, col in enumerate(combined, start=1):
                col["order"] = idx
            st.session_state.columns = combined
            st.session_state.order_mode = "personalizado"
            st.rerun()
    with b4:
        if st.button("☑ Activar todas", use_container_width=True):
            for col in st.session_state.columns:
                col["selected"] = True
            st.session_state.col_widget_rev = int(st.session_state.get("col_widget_rev", 0)) + 1
            st.session_state.generated_excel_bytes = None
            st.rerun()
    with b5:
        if st.button("☐ Desactivar todas", use_container_width=True):
            for col in st.session_state.columns:
                col["selected"] = False
            st.session_state.col_widget_rev = int(st.session_state.get("col_widget_rev", 0)) + 1
            st.session_state.generated_excel_bytes = None
            st.rerun()

    f_col1, f_col2 = st.columns([2, 1])
    with f_col1:
        search_q = st.text_input(
            "Buscar columna por encabezado original o final",
            placeholder="Escriba para filtrar...",
        ).strip().lower()
    with f_col2:
        filter_mode = st.radio(
            "Mostrar",
            options=["Todos", "Seleccionados", "No seleccionados"],
            horizontal=True,
        )

    cols_sorted = _renumber_columns(st.session_state.columns)
    filtered = []
    for c in cols_sorted:
        if filter_mode == "Seleccionados" and not c.get("selected"):
            continue
        if filter_mode == "No seleccionados" and c.get("selected"):
            continue
        if search_q:
            orig = str(c.get("original_header", "")).lower()
            fin = str(c.get("final_header", "")).lower()
            if search_q not in orig and search_q not in fin:
                continue
        filtered.append(c)

    st.caption(
        f"Modo actual: **{st.session_state.order_mode}** · "
        f"Mostrando **{len(filtered)}** de **{len(cols_sorted)}** encabezados originales"
    )

    if not filtered:
        st.info("No hay columnas que coincidan con el filtro.")
    else:
        total_filtered = len(filtered)
        table_items = [
            {
                "cid": int(c["col_index"]),
                "order": int(c.get("order", i + 1)),
                "selected": bool(c.get("selected", False)),
                "orig": str(c.get("original_header", "")),
                "group": str(c.get("group_header") or ""),
                "final": str(c.get("final_header") or c.get("original_header", "")),
                "format": c.get("format") if c.get("format") in FORMAT_OPTIONS else "auto",
                "width": float(c["width"]) if c.get("width") not in (None, "") else None,
                "is_first": i == 0,
                "is_last": i >= total_filtered - 1,
            }
            for i, c in enumerate(filtered)
        ]

        table_res = _UNIFIED_COLUMNS_TABLE(
            data={
                "items": table_items,
                "format_options": FORMAT_OPTIONS,
            },
            key="unified_col_table",
        )
        action_payload = getattr(table_res, "action", None) if table_res else None
        if isinstance(table_res, dict) and not action_payload:
            action_payload = table_res.get("action")
        if action_payload and _handle_unified_table_action(action_payload, filtered):
            st.rerun()

    st.markdown("**Opciones de presentación e impresión**")
    opts = st.session_state.options
    o1, o2, o3 = st.columns([2, 1, 1])
    with o1:
        opts["titulo_reporte"] = st.text_input(
            "Título del reporte (opcional)",
            value=opts.get("titulo_reporte", ""),
            placeholder="REPORTE DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA / PROYECTOS DE INVERSIÓN",
        )
    with o2:
        theme_keys = list(THEMES.keys())
        current_theme = opts.get("tema", "llamkasun")
        opts["tema"] = st.selectbox(
            "Estilo institucional",
            options=theme_keys,
            index=theme_keys.index(current_theme) if current_theme in theme_keys else 0,
            format_func=lambda k: THEMES[k]["name"],
        )
    with o3:
        orient_opts = ["landscape", "portrait"]
        cur_orient = opts.get("orientacion", "landscape")
        opts["orientacion"] = st.selectbox(
            "Impresión",
            options=orient_opts,
            index=orient_opts.index(cur_orient) if cur_orient in orient_opts else 0,
            format_func=lambda k: "Horizontal (A4)" if k == "landscape" else "Vertical (A4)",
        )

    c1, c2, c3, c4, c5 = st.columns(5)
    opts["incluir_encabezado_superior"] = c1.checkbox(
        "Encabezado superior", value=bool(opts.get("incluir_encabezado_superior", True))
    )
    opts["incluir_resumen_indicadores"] = c2.checkbox(
        "Indicadores resumen (KPIs)", value=bool(opts.get("incluir_resumen_indicadores", True))
    )
    opts["incluir_correlativo"] = c3.checkbox(
        "Agregar columna N°", value=bool(opts.get("incluir_correlativo", False))
    )
    opts["incluir_totales"] = c4.checkbox(
        "Incluir fila TOTAL", value=bool(opts.get("incluir_totales", False))
    )
    opts["zebra_striping"] = c5.checkbox(
        "Filas alternas", value=bool(opts.get("zebra_striping", True))
    )


def _render_preview_and_export() -> None:
    st.divider()
    st.subheader("3. Vista previa de Hoja 2 (REPORTE FINAL) y exportación")

    selected = [c for c in st.session_state.columns if c.get("selected")]
    selected.sort(key=lambda c: int(c.get("order", 999999)))

    if not selected:
        st.warning("Debe marcar al menos una columna para previsualizar y generar `REPORTE_ORGANIZADO.xlsx`.")
        return

    p_col1, p_col2 = st.columns([1, 2])
    with p_col1:
        preview_limit = st.selectbox("Ver filas en vista previa", options=[10, 20, 50], index=1)

    inspected = st.session_state.inspected
    raw_preview = inspected.get("preview_rows", [])[:preview_limit]
    include_correlativo = bool(st.session_state.options.get("incluir_correlativo", False))

    grouped_names = []
    for c in selected:
        g = str(c.get("group_header") or "").strip()
        if g and g not in grouped_names:
            grouped_names.append(g)

    group_info_slot = st.empty()
    if grouped_names:
        group_info_slot.info(
            "Encabezados agrupados con celdas combinadas en `REPORTE FINAL`: **"
            + "**, **".join(grouped_names)
            + "**"
        )
    else:
        group_info_slot.empty()

    headers = (["N°"] if include_correlativo else []) + [
        (f"{c['group_header']} · {c.get('final_header') or c['original_header']}" if c.get("group_header") else (c.get("final_header") or c["original_header"]))
        for c in selected
    ]
    preview_table_rows = []
    for row_idx, row in enumerate(raw_preview, start=1):
        out_row = [row_idx] if include_correlativo else []
        for c in selected:
            idx = c["col_index"]
            val = row.get(str(idx), "") if isinstance(row, dict) else ""
            out_row.append("" if val is None else val)
        preview_table_rows.append(out_row)

    # Asegurar nombres de columna únicos en la vista previa si el usuario repitió un encabezado final
    unique_headers: list[str] = []
    seen: dict[str, int] = {}
    for h in headers:
        h_str = str(h)
        if h_str in seen:
            seen[h_str] += 1
            unique_headers.append(f"{h_str} ({seen[h_str]})")
        else:
            seen[h_str] = 1
            unique_headers.append(h_str)

    cm = _get_config_manager()
    current_cfg = cm.get_config(st.session_state.current_config_id)
    theme_id = st.session_state.options.get("tema", "llamkasun")
    theme_cfg = THEMES.get(theme_id, THEMES["llamkasun"])

    st.markdown(
        f"""
        <div style="border-radius:8px; overflow:hidden; border:1px solid #{theme_cfg['header_border']}; margin-bottom:10px;">
            <div style="background:#{theme_cfg['banner_fill']}; color:#{theme_cfg['banner_font']}; padding:8px 14px; font-weight:700; font-size:0.95rem;">
                ORGANIZADOR DE REPORTES DE EXCEL — Vista previa ({theme_cfg['name']})
            </div>
            <div style="background:#{theme_cfg['subtitle_fill']}; color:#{theme_cfg['subtitle_font']}; padding:5px 14px; font-size:0.82rem; display:flex; gap:14px; align-items:center; flex-wrap:wrap;">
                <span><strong>Perfil:</strong> {current_cfg.get('nombre', 'FORMATO RD')}</span>
                <span><strong>Encabezado principal:</strong> <span style="display:inline-block;width:12px;height:12px;background:#{theme_cfg['group_header_fill']};border:1px solid #{theme_cfg['header_border']};vertical-align:middle;"></span></span>
                <span><strong>Subencabezado:</strong> <span style="display:inline-block;width:12px;height:12px;background:#{theme_cfg['sub_header_fill']};border:1px solid #{theme_cfg['header_border']};vertical-align:middle;"></span></span>
                <span><strong>Fila alterna:</strong> <span style="display:inline-block;width:12px;height:12px;background:#{theme_cfg['zebra_fill']};border:1px solid #{theme_cfg['data_border']};vertical-align:middle;"></span></span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    preview_df = pd.DataFrame(preview_table_rows, columns=unique_headers)
    zebra_on = bool(st.session_state.options.get("zebra_striping", True))
    zebra_hex = f"#{theme_cfg['zebra_fill']}"

    def _style_preview_row(row: pd.Series) -> list[str]:
        bg = zebra_hex if (zebra_on and row.name % 2 == 1) else "#FFFFFF"
        return [f"background-color: {bg}; color: #1E293B;" for _ in row]

    st.dataframe(
        preview_df.style.apply(_style_preview_row, axis=1),
        use_container_width=True,
        hide_index=True,
        key="reporte_final_preview_df",
    )

    export_options = copy.deepcopy(st.session_state.options)
    export_options["profile_name"] = current_cfg.get("nombre", "FORMATO RD")

    sig_payload = json.dumps(
        {
            "file_path": st.session_state.file_path,
            "sheet_name": st.session_state.sheet_name,
            "selected": [
                {
                    "col_index": c["col_index"],
                    "final_header": c.get("final_header"),
                    "group_header": c.get("group_header", ""),
                    "format": c.get("format"),
                    "width": c.get("width"),
                    "order": c.get("order"),
                }
                for c in selected
            ],
            "options": export_options,
        },
        sort_keys=True,
        ensure_ascii=False,
    )
    current_signature = hashlib.sha256(sig_payload.encode("utf-8")).hexdigest()
    if st.session_state.generated_signature != current_signature:
        st.session_state.generated_excel_bytes = None
        st.session_state.generated_summary = None

    with p_col2:
        st.write("")
        if st.button("⬇ Generar REPORTE_ORGANIZADO.xlsx", type="primary", use_container_width=True):
            unique_out_path = os.path.join(OUTPUT_DIR, f"REPORTE_ORGANIZADO_{st.session_state.session_id}.xlsx")
            latest_out_path = os.path.join(OUTPUT_DIR, "REPORTE_ORGANIZADO.xlsx")
            try:
                with st.spinner("Generando archivo Excel de 2 hojas (ORIGINAL + REPORTE FINAL)..."):
                    summary = generate_organized_excel(
                        source_path=st.session_state.file_path,
                        output_path=unique_out_path,
                        selected_columns=selected,
                        sheet_name=st.session_state.sheet_name,
                        options=export_options,
                    )
                    if not os.path.isfile(unique_out_path):
                        raise RuntimeError("No se encontró el archivo XLSX generado en disco.")
                    with open(unique_out_path, "rb") as fp:
                        excel_bytes = fp.read()
                    if len(excel_bytes) == 0 or excel_bytes[:2] != b"PK":
                        raise RuntimeError("El archivo generado no tiene una estructura XLSX válida.")

                    wb_verify = openpyxl.load_workbook(io.BytesIO(excel_bytes), read_only=True)
                    try:
                        if wb_verify.sheetnames != ["ORIGINAL", "REPORTE FINAL"]:
                            raise RuntimeError(f"Hojas inesperadas en el archivo generado: {wb_verify.sheetnames}")
                    finally:
                        wb_verify.close()

                    shutil.copy2(unique_out_path, latest_out_path)
                    st.session_state.generated_excel_bytes = excel_bytes
                    st.session_state.generated_summary = summary
                    st.session_state.generated_signature = current_signature
            except Exception as exc:
                st.session_state.generated_excel_bytes = None
                st.session_state.generated_summary = None
                st.session_state.generated_signature = None
                st.error(f"Error al generar REPORTE_ORGANIZADO.xlsx: {exc}")

    status_slot = st.empty()
    download_slot = st.empty()
    if st.session_state.generated_excel_bytes and st.session_state.generated_summary:
        summary = st.session_state.generated_summary
        size_kb = round(len(st.session_state.generated_excel_bytes) / 1024, 1)
        status_slot.success(
            f"Archivo listo para descargar ({size_kb} KB): {summary['total_records']:,} registros · "
            f"{summary['selected_columns_count']} columnas · Hojas: {', '.join(summary['sheets'])}"
        )
        download_slot.download_button(
            label="📥 Descargar REPORTE_ORGANIZADO.xlsx",
            data=st.session_state.generated_excel_bytes,
            file_name="REPORTE_ORGANIZADO.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_reporte_organizado",
            type="primary",
            use_container_width=True,
        )
    else:
        status_slot.empty()
        download_slot.empty()


def main() -> None:
    st.set_page_config(
        page_title="ORGANIZADOR DE REPORTES DE EXCEL",
        page_icon="📊",
        layout="wide",
    )
    _init_session_state()
    _render_header()
    _render_upload_section()
    _render_config_manager()
    if st.session_state.inspected:
        _render_columns_editor()
        _render_preview_and_export()


if __name__ == "__main__":
    main()
