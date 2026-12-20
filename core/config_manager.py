"""Administrador de perfiles de configuración persistentes independientes (archivos JSON por perfil).

Estructura en disco:
- config/perfiles/<id>.json  -> Un archivo JSON independiente por cada perfil
- config/index.json          -> Perfil activo por defecto y orden del selector

Perfiles iniciales del sistema (protegidos contra eliminación accidental):
1. FORMATO RD             (adecuado desde el modelo institucional PIR-09 / Llamkasun Perú)
2. FORMATO TRANSFERENCIA  (sin columnas inventadas; listo para definir su propia estructura)
3. FORMATO DS             (sin columnas inventadas; listo para definir su propia estructura)

Cada perfil almacena de forma totalmente independiente:
- Nombre y descripción
- Columnas seleccionadas (checkbox), encabezados originales, encabezados finales, orden, formatos y anchos
- Equivalencias propias
- Configuración de presentación e impresión
- Fecha de creación y última modificación
"""

from __future__ import annotations

import copy
import datetime
import http.client
import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request
import uuid
from typing import Any

from core.excel_reader import normalize_header_key


FORMATO_RD_ID = "formato_rd"
FORMATO_TRANSFERENCIA_ID = "formato_transferencia"
FORMATO_DS_ID = "formato_ds"
SYSTEM_PROFILE_IDS = (FORMATO_RD_ID, FORMATO_TRANSFERENCIA_ID, FORMATO_DS_ID)

# Alias heredado por compatibilidad
INSTITUTIONAL_CONFIG_ID = FORMATO_RD_ID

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


BASE_EQUIVALENCIAS_RD: dict[str, dict[str, Any]] = {
    "N°": {"final_header": "N°", "format": "integer", "width": 7.5},
    "OF_NOMBRE": {"final_header": "UNIDAD TERRITORIAL", "format": "text", "width": 18},
    "AT_UBIGEO": {"final_header": "UBIGEO", "format": "code", "width": 15},
    "DEPARTAMENTO": {
        "final_header": "DEPARTAMENTO",
        "group_header": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
        "format": "text",
        "width": 17,
    },
    "PROVINCIA": {
        "final_header": "PROVINCIA",
        "group_header": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
        "format": "text",
        "width": 17,
    },
    "DISTRITO": {
        "final_header": "DISTRITO",
        "group_header": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
        "format": "text",
        "width": 18,
    },
    "COD_PROYECTO": {
        "final_header": 'CÓDIGO DEL PROYECTO PROGRAMA "LLAMKASUN PERÚ"',
        "format": "code",
        "width": 22,
    },
    "AT_CODSNIP": {"final_header": "CÓDIGO ÚNICO DE INVERSIONES", "format": "code", "width": 17},
    "AT_TXTNOMPRO": {"final_header": "NOMBRE DEL PROYECTO", "format": "text", "width": 54},
    "OP_NOMBRE": {"final_header": "ORGANISMO PROPONENTE", "format": "text", "width": 30},
    "OP_CODIGO": {"final_header": "CÓDIGO DEL ORGANISMO PROPONENTE", "format": "code", "width": 18},
    "UBIGEO_OP": {"final_header": "UBIGEO_OP", "format": "code", "width": 15},
    "TOTALAPORTEPROGRAMA": {"final_header": "TOTAL APORTE DEL PROGRAMA (S/)", "format": "currency", "width": 21},
    "APORTEDELPROGRAMA": {"final_header": "APORTE DEL PROGRAMA (S/)", "format": "currency", "width": 21},
    "TOTALCOFINANCIADO": {"final_header": "TOTAL COFINANCIAMIENTO (S/)", "format": "currency", "width": 21},
    "COFINANCIAMIENTO": {"final_header": "COFINANCIAMIENTO (S/)", "format": "currency", "width": 21},
    "COSTOTOTAL": {"final_header": "COSTO TOTAL (S/)", "format": "currency", "width": 21},
    "COSTODIRECTO": {"final_header": "COSTO DIRECTO (S/)", "format": "currency", "width": 21},
    "NUME_EMPLEOS_PROGRAMADOS": {"final_header": "EMPLEOS PROGRAMADOS", "format": "integer", "width": 16},
    "FINANCIAMIENTO": {"final_header": "FINANCIAMIENTO", "format": "text", "width": 16},
    "TIPO_PERFIL": {"final_header": "TIPO DE PERFIL", "format": "text", "width": 16},
    "ESTADOELEGIBILIDAD": {"final_header": "ESTADO DE ELEGIBILIDAD", "format": "text", "width": 18},
    "AT_APTO": {"final_header": "ESTADO APTO", "format": "text", "width": 14},
    "PLAZO_EJECUCION": {"final_header": "PLAZO DE EJECUCIÓN (DÍAS)", "format": "integer", "width": 16},
    "MODALIDAD": {"final_header": "MODALIDAD", "format": "text", "width": 16},
    "ETAPA": {"final_header": "ETAPA", "format": "text", "width": 16},
    "CONVENIO": {"final_header": "N° DE CONVENIO", "format": "code", "width": 18},
    "FECHA_REGISTRO_PROYECTO": {"final_header": "FECHA DE REGISTRO", "format": "date", "width": 15},
    "FECHA_CREACION": {"final_header": "FECHA DE CREACIÓN", "format": "date", "width": 15},
    "TPROYECTO": {"final_header": "TIPOLOGÍA DEL PROYECTO", "format": "text", "width": 32},
    "UNIDAD TERRITORIAL": {"final_header": "UNIDAD TERRITORIAL", "format": "text", "width": 18},
    "UBIGEO": {"final_header": "UBIGEO", "format": "code", "width": 15},
    'CODIGO DEL PROYECTO PROGRAMA "LLAMKASUN PERU"': {
        "final_header": 'CÓDIGO DEL PROYECTO PROGRAMA "LLAMKASUN PERÚ"',
        "format": "code",
        "width": 22,
    },
    "CODIGO UNICO DE INVERSIONES": {"final_header": "CÓDIGO ÚNICO DE INVERSIONES", "format": "code", "width": 17},
    "NOMBRE DEL PROYECTO": {"final_header": "NOMBRE DEL PROYECTO", "format": "text", "width": 54},
    "ORGANISMO PROPONENTE": {"final_header": "ORGANISMO PROPONENTE", "format": "text", "width": 30},
    "TOTAL APORTE DEL PROGRAMA (S/)": {"final_header": "TOTAL APORTE DEL PROGRAMA (S/)", "format": "currency", "width": 21},
    "TOTAL COFINANCIAMIENTO (S/)": {"final_header": "TOTAL COFINANCIAMIENTO (S/)", "format": "currency", "width": 21},
    "EMPLEOS PROGRAMADOS": {"final_header": "EMPLEOS PROGRAMADOS", "format": "integer", "width": 16},
}


def default_presentation_options() -> dict[str, Any]:
    return {
        "tema": "llamkasun",
        "titulo_reporte": "",
        "incluir_encabezado_superior": True,
        "incluir_resumen_indicadores": True,
        "incluir_correlativo": False,
        "incluir_totales": False,
        "zebra_striping": True,
        "orientacion": "landscape",
        "ajustar_una_pagina_ancho": True,
        "repetir_encabezados": True,
    }


def _now_str() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def build_canonical_formato_rd() -> dict[str, Any]:
    """Perfil del sistema 1: FORMATO RD (adecuado del modelo institucional PIR-09 / Llamkasun Perú)."""
    ts = _now_str()
    return {
        "id": FORMATO_RD_ID,
        "nombre": "FORMATO RD",
        "descripcion": (
            "Perfil institucional predeterminado (Resolución Directoral) con equivalencias, "
            "encabezados individuales y orden oficial del modelo Llamkasun Perú."
        ),
        "es_sistema": True,
        "creado_en": ts,
        "actualizado_en": ts,
        "opciones": default_presentation_options(),
        "equivalencias": copy.deepcopy(BASE_EQUIVALENCIAS_RD),
        "columnas": [
            {
                "original_header": "N°",
                "aliases": [],
                "final_header": "N°",
                "format": "integer",
                "width": 7.5,
                "selected": True,
                "order": 1,
            },
            {
                "original_header": "OF_NOMBRE",
                "aliases": ["UNIDAD TERRITORIAL"],
                "final_header": "UNIDAD TERRITORIAL",
                "format": "text",
                "width": 18,
                "selected": True,
                "order": 2,
            },
            {
                "original_header": "AT_UBIGEO",
                "aliases": ["UBIGEO"],
                "final_header": "UBIGEO",
                "format": "code",
                "width": 15,
                "selected": True,
                "order": 3,
            },
            {
                "original_header": "DEPARTAMENTO",
                "aliases": [],
                "final_header": "DEPARTAMENTO",
                "group_header": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
                "format": "text",
                "width": 17,
                "selected": True,
                "order": 4,
            },
            {
                "original_header": "PROVINCIA",
                "aliases": [],
                "final_header": "PROVINCIA",
                "group_header": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
                "format": "text",
                "width": 17,
                "selected": True,
                "order": 5,
            },
            {
                "original_header": "DISTRITO",
                "aliases": [],
                "final_header": "DISTRITO",
                "group_header": "UBICACIÓN GEOGRÁFICA DEL PROYECTO",
                "format": "text",
                "width": 18,
                "selected": True,
                "order": 6,
            },
            {
                "original_header": "COD_PROYECTO",
                "aliases": [
                    'CÓDIGO DEL PROYECTO PROGRAMA "LLAMKASUN PERÚ"',
                    "CÓDIGO DEL PROYECTO",
                ],
                "final_header": 'CÓDIGO DEL PROYECTO PROGRAMA "LLAMKASUN PERÚ"',
                "format": "code",
                "width": 22,
                "selected": True,
                "order": 7,
            },
            {
                "original_header": "AT_CODSNIP",
                "aliases": ["CÓDIGO ÚNICO DE INVERSIONES"],
                "final_header": "CÓDIGO ÚNICO DE INVERSIONES",
                "format": "code",
                "width": 17,
                "selected": True,
                "order": 8,
            },
            {
                "original_header": "AT_TXTNOMPRO",
                "aliases": ["NOMBRE DEL PROYECTO"],
                "final_header": "NOMBRE DEL PROYECTO",
                "format": "text",
                "width": 54,
                "selected": True,
                "order": 9,
            },
            {
                "original_header": "OP_NOMBRE",
                "aliases": ["ORGANISMO PROPONENTE"],
                "final_header": "ORGANISMO PROPONENTE",
                "format": "text",
                "width": 30,
                "selected": True,
                "order": 10,
            },
            {
                "original_header": "UBIGEO_OP",
                "aliases": [],
                "final_header": "UBIGEO_OP",
                "format": "code",
                "width": 15,
                "selected": True,
                "order": 11,
            },
            {
                "original_header": "TOTALAPORTEPROGRAMA",
                "aliases": ["TOTAL APORTE DEL PROGRAMA (S/)", "APORTEDELPROGRAMA"],
                "final_header": "TOTAL APORTE DEL PROGRAMA (S/)",
                "format": "currency",
                "width": 21,
                "selected": True,
                "order": 12,
            },
            {
                "original_header": "TOTALCOFINANCIADO",
                "aliases": ["TOTAL COFINANCIAMIENTO (S/)", "COFINANCIAMIENTO"],
                "final_header": "TOTAL COFINANCIAMIENTO (S/)",
                "format": "currency",
                "width": 21,
                "selected": True,
                "order": 13,
            },
            {
                "original_header": "NUME_EMPLEOS_PROGRAMADOS",
                "aliases": ["EMPLEOS PROGRAMADOS"],
                "final_header": "EMPLEOS PROGRAMADOS",
                "format": "integer",
                "width": 16,
                "selected": True,
                "order": 14,
            },
        ],
    }


def build_canonical_formato_transferencia() -> dict[str, Any]:
    """Perfil del sistema 2: FORMATO TRANSFERENCIA (sin columnas inventadas; configurable por el usuario)."""
    ts = _now_str()
    return {
        "id": FORMATO_TRANSFERENCIA_ID,
        "nombre": "FORMATO TRANSFERENCIA",
        "descripcion": (
            "Perfil institucional independiente para reportes de Transferencia. "
            "Marque las columnas requeridas, defina encabezados y orden, y presione 'Guardar cambios'."
        ),
        "es_sistema": True,
        "creado_en": ts,
        "actualizado_en": ts,
        "opciones": default_presentation_options(),
        "equivalencias": {},
        "columnas": [],
    }


def build_canonical_formato_ds() -> dict[str, Any]:
    """Perfil del sistema 3: FORMATO DS (sin columnas inventadas; configurable por el usuario)."""
    ts = _now_str()
    return {
        "id": FORMATO_DS_ID,
        "nombre": "FORMATO DS",
        "descripcion": (
            "Perfil institucional independiente para reportes de Decreto Supremo (DS). "
            "Marque las columnas requeridas, defina encabezados y orden, y presione 'Guardar cambios'."
        ),
        "es_sistema": True,
        "creado_en": ts,
        "actualizado_en": ts,
        "opciones": default_presentation_options(),
        "equivalencias": {},
        "columnas": [],
    }


def build_canonical_system_profile(profile_id: str) -> dict[str, Any]:
    if profile_id == FORMATO_RD_ID:
        return build_canonical_formato_rd()
    if profile_id == FORMATO_TRANSFERENCIA_ID:
        return build_canonical_formato_transferencia()
    if profile_id == FORMATO_DS_ID:
        return build_canonical_formato_ds()
    raise KeyError(f"No existe plantilla canónica del sistema para: {profile_id}")


def _sanitize_options(raw_opts: dict[str, Any] | None, base_opts: dict[str, Any] | None = None) -> dict[str, Any]:
    base = copy.deepcopy(base_opts) if base_opts else default_presentation_options()
    if not raw_opts:
        return base
    return {
        "tema": str(raw_opts.get("tema") or base["tema"]).strip().lower(),
        "titulo_reporte": str(raw_opts.get("titulo_reporte") if raw_opts.get("titulo_reporte") is not None else base["titulo_reporte"]),
        "incluir_encabezado_superior": bool(
            raw_opts.get("incluir_encabezado_superior", base["incluir_encabezado_superior"])
        ),
        "incluir_resumen_indicadores": bool(
            raw_opts.get("incluir_resumen_indicadores", base["incluir_resumen_indicadores"])
        ),
        "incluir_correlativo": bool(raw_opts.get("incluir_correlativo", base["incluir_correlativo"])),
        "incluir_totales": bool(raw_opts.get("incluir_totales", base["incluir_totales"])),
        "zebra_striping": bool(raw_opts.get("zebra_striping", base["zebra_striping"])),
        "orientacion": str(raw_opts.get("orientacion") or base["orientacion"]).strip().lower(),
        "ajustar_una_pagina_ancho": bool(
            raw_opts.get("ajustar_una_pagina_ancho", base["ajustar_una_pagina_ancho"])
        ),
        "repetir_encabezados": bool(raw_opts.get("repetir_encabezados", base["repetir_encabezados"])),
    }


def _sanitize_columns(columnas: list[dict[str, Any]]) -> list[dict[str, Any]]:
    sanitized: list[dict[str, Any]] = []
    for idx, col in enumerate(columnas or [], start=1):
        width_val = col.get("width")
        try:
            width_num = float(width_val) if width_val not in (None, "") else None
            if width_num is not None and width_num <= 0:
                width_num = None
        except (TypeError, ValueError):
            width_num = None

        sanitized.append({
            "original_header": str(col.get("original_header") or "").strip(),
            "aliases": list(col.get("aliases") or []),
            "final_header": str(col.get("final_header") or col.get("original_header") or "").strip(),
            "group_header": str(col.get("group_header") or "").strip(),
            "format": str(col.get("format") or "auto").strip().lower(),
            "width": width_num,
            "selected": bool(col.get("selected", True)),
            "order": int(col.get("order") or idx),
        })
    return sanitized


def _clean_secret_value(raw: Any) -> str:
    """Elimina espacios, saltos de línea, caracteres invisibles y caracteres de control."""
    txt = str(raw or "")
    txt = re.sub(r"[\x00-\x1f\x7f\u200b-\u200d\ufeff\s]+", "", txt)
    return txt.strip().strip('"').strip("'")


def _get_supabase_settings() -> dict[str, str] | None:
    """Lee y sanea credenciales de Supabase desde Streamlit Secrets o variables de entorno (solo backend)."""
    raw_url = os.environ.get("SUPABASE_URL", "")
    raw_key = os.environ.get("SUPABASE_SECRET_KEY", "") or os.environ.get("SUPABASE_KEY", "")
    try:
        import streamlit as st
        if hasattr(st, "secrets"):
            if not raw_url and "SUPABASE_URL" in st.secrets:
                raw_url = st.secrets["SUPABASE_URL"]
            if not raw_key:
                if "SUPABASE_SECRET_KEY" in st.secrets:
                    raw_key = st.secrets["SUPABASE_SECRET_KEY"]
                elif "SUPABASE_KEY" in st.secrets:
                    raw_key = st.secrets["SUPABASE_KEY"]
    except Exception:
        pass

    url = _clean_secret_value(raw_url)
    key = _clean_secret_value(raw_key)
    if not url or not key:
        return None

    url = re.sub(r"/rest/v1/?$", "", url.rstrip("/"), flags=re.IGNORECASE)
    parsed = urllib.parse.urlsplit(url)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError(
            "SUPABASE_URL tiene un formato inválido. Debe ser una URL como 'https://tu-proyecto.supabase.co' "
            "sin espacios ni saltos de línea."
        )
    return {
        "url": f"{parsed.scheme}://{parsed.netloc}{parsed.path.rstrip('/')}",
        "key": key,
    }


class _SupabaseProfileStorage:
    """Cliente REST ligero (PostgREST) para almacenamiento persistente y compartido en Supabase."""

    def __init__(self, settings: dict[str, str]) -> None:
        self.base_url = settings["url"]
        self.api_key = settings["key"]

    @staticmethod
    def _is_jwt_key(key: str) -> bool:
        return key.startswith("eyJ") and key.count(".") == 2

    def _request(
        self,
        method: str,
        table_and_query: str,
        payload: Any = None,
        prefer: str | None = None,
    ) -> Any:
        url = f"{self.base_url}/rest/v1/{table_and_query}"
        headers = {
            "apikey": self.api_key,
            "Accept": "application/json",
            "User-Agent": "Streamlit-Backend-Python/1.0",
        }
        # Las nuevas claves secretas/publicables (sb_secret_... / sb_publishable_...) NO son JWT:
        # enviarlas en Authorization: Bearer provoca rechazo 401/403 en el gateway de Supabase.
        if self._is_jwt_key(self.api_key):
            headers["Authorization"] = f"Bearer {self.api_key}"
        if prefer:
            headers["Prefer"] = prefer
        data = None
        if payload is not None:
            headers["Content-Type"] = "application/json"
            data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        try:
            req = urllib.request.Request(url, data=data, headers=headers, method=method)
            with urllib.request.urlopen(req, timeout=10) as resp:
                raw = resp.read().decode("utf-8")
                return json.loads(raw) if raw else []
        except http.client.InvalidURL as exc:
            raise ValueError(
                "Error en SUPABASE_URL: contiene caracteres inválidos o de control. "
                "Verifique el Secret SUPABASE_URL en Streamlit Cloud (sin espacios ni saltos de línea)."
            ) from exc
        except urllib.error.HTTPError as exc:
            detail = ""
            try:
                detail = exc.read().decode("utf-8", errors="replace")
            except Exception:
                detail = str(exc.reason)
            hint = ""
            if exc.code == 403:
                hint = (
                    " Verifique que SUPABASE_KEY sea la clave secreta/service_role o anon válida "
                    "y que las políticas RLS y permisos GRANT estén aplicados en perfiles_config y perfiles_meta."
                )
            raise RuntimeError(
                f"Error de Supabase ({exc.code}) en '{table_and_query.split('?')[0]}': {detail}.{hint}"
            ) from exc
        except urllib.error.URLError as exc:
            raise RuntimeError(
                f"No se pudo conectar con Supabase ({exc.reason}). Verifique SUPABASE_URL y conexión de red."
            ) from exc

    def list_profiles(self) -> list[dict[str, Any]]:
        rows = self._request("GET", "perfiles_config?select=*")
        return rows if isinstance(rows, list) else []

    def insert_profile(self, profile: dict[str, Any]) -> dict[str, Any]:
        row = {
            "id": profile["id"],
            "nombre": profile["nombre"],
            "descripcion": profile.get("descripcion", ""),
            "es_sistema": bool(profile.get("es_sistema", False)),
            "creado_en": profile.get("creado_en") or _now_str(),
            "actualizado_en": profile.get("actualizado_en") or _now_str(),
            "version": int(profile.get("version", 1)),
            "opciones": profile.get("opciones") or {},
            "equivalencias": profile.get("equivalencias") or {},
            "columnas": profile.get("columnas") or [],
        }
        res = self._request(
            "POST",
            "perfiles_config",
            payload=row,
            prefer="return=representation",
        )
        return res[0] if isinstance(res, list) and res else row

    def upsert_profile(self, profile: dict[str, Any]) -> dict[str, Any]:
        row = {
            "id": profile["id"],
            "nombre": profile["nombre"],
            "descripcion": profile.get("descripcion", ""),
            "es_sistema": bool(profile.get("es_sistema", False)),
            "creado_en": profile.get("creado_en") or _now_str(),
            "actualizado_en": profile.get("actualizado_en") or _now_str(),
            "version": int(profile.get("version", 1)),
            "opciones": profile.get("opciones") or {},
            "equivalencias": profile.get("equivalencias") or {},
            "columnas": profile.get("columnas") or [],
        }
        res = self._request(
            "POST",
            "perfiles_config?on_conflict=id",
            payload=row,
            prefer="resolution=merge-duplicates,return=representation",
        )
        return res[0] if isinstance(res, list) and res else row

    def update_profile_optimistic(self, profile: dict[str, Any], expected_version: int) -> dict[str, Any]:
        """Actualiza con bloqueo optimista (version) para evitar sobrescritura entre usuarios simultáneos."""
        pid_q = urllib.parse.quote(str(profile["id"]), safe="")
        next_version = int(expected_version) + 1
        patch_body = {
            "nombre": profile["nombre"],
            "descripcion": profile.get("descripcion", ""),
            "actualizado_en": profile.get("actualizado_en") or _now_str(),
            "version": next_version,
            "opciones": profile.get("opciones") or {},
            "equivalencias": profile.get("equivalencias") or {},
            "columnas": profile.get("columnas") or [],
        }
        res = self._request(
            "PATCH",
            f"perfiles_config?id=eq.{pid_q}&version=eq.{int(expected_version)}",
            payload=patch_body,
            prefer="return=representation",
        )
        if not isinstance(res, list) or len(res) == 0:
            raise ValueError(
                f"El perfil '{profile['nombre']}' fue modificado por otro usuario. "
                "Presione 'Aplicar configuración' para cargar la versión más reciente antes de guardar."
            )
        profile["version"] = next_version
        return res[0]

    def delete_profile(self, profile_id: str) -> None:
        pid_q = urllib.parse.quote(str(profile_id), safe="")
        self._request("DELETE", f"perfiles_config?id=eq.{pid_q}")

    def get_meta(self) -> dict[str, Any] | None:
        rows = self._request("GET", "perfiles_meta?meta_key=eq.global&select=*")
        if isinstance(rows, list) and rows:
            row = rows[0]
            return {
                "active_config_id": row.get("active_config_id") or FORMATO_RD_ID,
                "order": row.get("profile_order") or list(SYSTEM_PROFILE_IDS),
                "actualizado_en": row.get("actualizado_en") or _now_str(),
            }
        return None

    def save_meta(self, active_config_id: str, order: list[str]) -> None:
        body = {
            "meta_key": "global",
            "active_config_id": active_config_id,
            "profile_order": order,
            "actualizado_en": _now_str(),
        }
        self._request(
            "POST",
            "perfiles_meta?on_conflict=meta_key",
            payload=body,
            prefer="resolution=merge-duplicates,return=minimal",
        )


class ConfigManager:
    """Administra perfiles compartidos en Supabase (principal) y config/perfiles/*.json (respaldo local)."""

    def __init__(self, config_path: str) -> None:
        # Acepta ruta a un directorio config/ o a un archivo dentro de config/ (compatibilidad con tests)
        if config_path.lower().endswith(".json"):
            self.config_dir = os.path.dirname(os.path.abspath(config_path))
            self.legacy_json_path = os.path.abspath(config_path)
        else:
            self.config_dir = os.path.abspath(config_path)
            self.legacy_json_path = os.path.join(self.config_dir, "configuraciones.json")

        self.profiles_dir = os.path.join(self.config_dir, "perfiles")
        self.index_path = os.path.join(self.config_dir, "index.json")
        self._loaded_versions: dict[str, int] = {}

        default_config_dir = os.path.join(
            os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "config"
        )
        self._supabase: _SupabaseProfileStorage | None = None
        if os.path.abspath(self.config_dir) == os.path.abspath(default_config_dir):
            sb_cfg = _get_supabase_settings()
            if sb_cfg:
                self._supabase = _SupabaseProfileStorage(sb_cfg)

        os.makedirs(self.profiles_dir, exist_ok=True)
        self._bootstrap_storage()

    def is_supabase_enabled(self) -> bool:
        return self._supabase is not None

    def _profile_path(self, profile_id: str) -> str:
        safe_id = re.sub(r"[^a-zA-Z0-9_-]", "_", str(profile_id))
        return os.path.join(self.profiles_dir, f"{safe_id}.json")

    def _write_json_atomic(self, path: str, payload: dict[str, Any]) -> None:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        tmp_path = path + ".tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, path)

    def _read_json(self, path: str) -> dict[str, Any]:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)

    def _load_index(self) -> dict[str, Any]:
        if self._supabase:
            try:
                remote_meta = self._supabase.get_meta()
                if remote_meta:
                    return remote_meta
            except Exception:
                pass
        if not os.path.exists(self.index_path):
            return {"active_config_id": FORMATO_RD_ID, "order": list(SYSTEM_PROFILE_IDS)}
        try:
            idx = self._read_json(self.index_path)
            if not isinstance(idx, dict):
                return {"active_config_id": FORMATO_RD_ID, "order": list(SYSTEM_PROFILE_IDS)}
            return idx
        except Exception:
            return {"active_config_id": FORMATO_RD_ID, "order": list(SYSTEM_PROFILE_IDS)}

    def _save_index(self, active_config_id: str, order: list[str]) -> None:
        if self._supabase:
            try:
                self._supabase.save_meta(active_config_id, order)
            except Exception:
                pass
        self._write_json_atomic(
            self.index_path,
            {
                "active_config_id": active_config_id,
                "order": order,
                "actualizado_en": _now_str(),
            },
        )

    def _read_local_profiles(self) -> dict[str, dict[str, Any]]:
        found: dict[str, dict[str, Any]] = {}
        if os.path.isdir(self.profiles_dir):
            for fname in sorted(os.listdir(self.profiles_dir)):
                if not fname.lower().endswith(".json"):
                    continue
                fpath = os.path.join(self.profiles_dir, fname)
                try:
                    profile = self._read_json(fpath)
                    pid = profile.get("id") or os.path.splitext(fname)[0]
                    profile["id"] = pid
                    profile["es_sistema"] = bool(profile.get("es_sistema") or pid in SYSTEM_PROFILE_IDS)
                    profile["opciones"] = _sanitize_options(profile.get("opciones"))
                    profile.setdefault("equivalencias", {})
                    profile.setdefault("columnas", [])
                    profile.setdefault("version", 1)
                    found[pid] = profile
                except Exception:
                    continue
        return found

    def migrate_local_profiles_to_supabase(self, overwrite_existing: bool = False) -> dict[str, int]:
        """Migra los perfiles JSON locales hacia Supabase sin sobrescribir los existentes."""
        if not self._supabase:
            raise RuntimeError("Supabase no está configurado (faltan SUPABASE_URL y SUPABASE_KEY).")
        remote_rows = self._supabase.list_profiles()
        remote_ids = {r.get("id") for r in remote_rows if r.get("id")}
        local_map = self._read_local_profiles()
        inserted = 0
        skipped = 0
        for pid, prof in local_map.items():
            if pid in remote_ids and not overwrite_existing:
                skipped += 1
                continue
            self._supabase.upsert_profile(prof)
            inserted += 1
        if self._supabase.get_meta() is None:
            local_idx = self._load_index()
            self._supabase.save_meta(
                local_idx.get("active_config_id") or FORMATO_RD_ID,
                local_idx.get("order") or list(local_map.keys()),
            )
        final_rows = self._supabase.list_profiles()
        return {"inserted": inserted, "skipped": skipped, "total_remote": len(final_rows)}

    def _bootstrap_storage(self) -> None:
        """Inicializa los 3 perfiles del sistema (FORMATO RD, TRANSFERENCIA, DS) y migra perfiles personalizados previos."""
        # 1. Asegurar los 3 perfiles del sistema en archivos JSON independientes
        for sys_id in SYSTEM_PROFILE_IDS:
            p_path = self._profile_path(sys_id)
            if not os.path.exists(p_path):
                self._write_json_atomic(p_path, build_canonical_system_profile(sys_id))

        # 2. Si existe un archivo heredado configuraciones.json con perfiles personalizados del usuario, migrarlos una sola vez
        if os.path.exists(self.legacy_json_path) and not os.path.exists(self.index_path):
            try:
                legacy = self._read_json(self.legacy_json_path)
                for cfg in legacy.get("configuraciones", []):
                    if not cfg.get("es_sistema") and cfg.get("id"):
                        cid = cfg["id"]
                        if not os.path.exists(self._profile_path(cid)):
                            migrated = {
                                "id": cid,
                                "nombre": cfg.get("nombre", cid),
                                "descripcion": cfg.get("descripcion", ""),
                                "es_sistema": False,
                                "creado_en": cfg.get("creado_en") or _now_str(),
                                "actualizado_en": cfg.get("actualizado_en") or _now_str(),
                                "opciones": _sanitize_options(cfg.get("opciones")),
                                "equivalencias": {},
                                "columnas": _sanitize_columns(cfg.get("columnas", [])),
                            }
                            self._write_json_atomic(self._profile_path(cid), migrated)
            except Exception:
                pass

        # 3. Asegurar index.json válido
        if not os.path.exists(self.index_path):
            self._save_index(FORMATO_RD_ID, list(SYSTEM_PROFILE_IDS))

        # 4. Si Supabase está configurado, migrar automáticamente perfiles locales faltantes sin sobrescribir
        if self._supabase:
            try:
                self.migrate_local_profiles_to_supabase(overwrite_existing=False)
            except Exception:
                pass

    def _discover_profiles(self) -> list[dict[str, Any]]:
        """Descubre perfiles desde Supabase (compartido) o desde archivos JSON locales (respaldo)."""
        found_map: dict[str, dict[str, Any]] = {}
        if self._supabase:
            try:
                for profile in self._supabase.list_profiles():
                    pid = profile.get("id")
                    if not pid:
                        continue
                    profile["es_sistema"] = bool(profile.get("es_sistema") or pid in SYSTEM_PROFILE_IDS)
                    profile["opciones"] = _sanitize_options(profile.get("opciones"))
                    profile.setdefault("equivalencias", {})
                    profile.setdefault("columnas", [])
                    ver = int(profile.get("version") or 1)
                    profile["version"] = ver
                    self._loaded_versions[pid] = ver
                    found_map[pid] = profile
            except Exception:
                found_map = {}

        if not found_map:
            found_map = self._read_local_profiles()
            for pid, prof in found_map.items():
                self._loaded_versions[pid] = int(prof.get("version") or 1)

        # Garantizar que los 3 perfiles del sistema siempre existan
        for sys_id in SYSTEM_PROFILE_IDS:
            if sys_id not in found_map:
                prof = build_canonical_system_profile(sys_id)
                prof["version"] = 1
                self._write_json_atomic(self._profile_path(sys_id), prof)
                if self._supabase:
                    try:
                        self._supabase.upsert_profile(prof)
                    except Exception:
                        pass
                self._loaded_versions[sys_id] = 1
                found_map[sys_id] = prof

        idx = self._load_index()
        ordered_ids: list[str] = []
        # Primero los 3 perfiles del sistema en su orden exacto
        for sys_id in SYSTEM_PROFILE_IDS:
            if sys_id in found_map and sys_id not in ordered_ids:
                ordered_ids.append(sys_id)
        # Luego los perfiles personalizados según orden guardado y alfabético para descubiertos
        for cid in idx.get("order", []):
            if cid in found_map and cid not in ordered_ids:
                ordered_ids.append(cid)
        for cid in sorted(found_map.keys()):
            if cid not in ordered_ids:
                ordered_ids.append(cid)

        return [found_map[cid] for cid in ordered_ids]

    def get_all(self) -> dict[str, Any]:
        profiles = self._discover_profiles()
        idx = self._load_index()
        active_id = idx.get("active_config_id") or FORMATO_RD_ID
        if not any(p["id"] == active_id for p in profiles):
            active_id = FORMATO_RD_ID
            self._save_index(active_id, [p["id"] for p in profiles])

        active_prof = next(p for p in profiles if p["id"] == active_id)
        return {
            "active_config_id": active_id,
            "configuraciones": profiles,
            "equivalencias": active_prof.get("equivalencias", {}),
        }

    def get_config(self, config_id: str | None = None) -> dict[str, Any]:
        all_data = self.get_all()
        target_id = config_id or all_data["active_config_id"]
        for prof in all_data["configuraciones"]:
            if prof["id"] == target_id:
                return prof
        return all_data["configuraciones"][0]

    def set_active_config(self, config_id: str) -> dict[str, Any]:
        profiles = self._discover_profiles()
        found = next((p for p in profiles if p["id"] == config_id), None)
        if not found:
            raise KeyError(f"Configuración no encontrada: {config_id}")
        self._save_index(config_id, [p["id"] for p in profiles])
        return found

    def _validate_unique_name(self, nombre: str, exclude_id: str | None = None) -> str:
        clean = (nombre or "").strip()
        if not clean:
            raise ValueError("El nombre de la configuración es obligatorio.")
        norm_new = normalize_header_key(clean)
        for prof in self._discover_profiles():
            if exclude_id and prof["id"] == exclude_id:
                continue
            if normalize_header_key(prof["nombre"]) == norm_new:
                raise ValueError(f"Ya existe otra configuración llamada '{prof['nombre']}'. Elija un nombre distinto.")
        return clean

    def _build_equivalences_from_columns(
        self,
        columnas: list[dict[str, Any]],
        existing_eqs: dict[str, Any] | None = None,
    ) -> dict[str, dict[str, Any]]:
        eqs = copy.deepcopy(existing_eqs or {})
        for col in columnas:
            if col.get("original_header") and col.get("final_header"):
                key = normalize_header_key(col["original_header"])
                if key:
                    eqs[key] = {
                        "final_header": col["final_header"],
                        "format": col.get("format", "auto"),
                        "width": col.get("width") or eqs.get(key, {}).get("width"),
                    }
        return eqs

    def create_config(
        self,
        nombre: str,
        columnas: list[dict[str, Any]] | None = None,
        opciones: dict[str, Any] | None = None,
        descripcion: str = "",
        activar: bool = True,
        mode: str = "current",
        source_config_id: str | None = None,
    ) -> dict[str, Any]:
        """Crea un NUEVO perfil independiente en su propio archivo JSON sin alterar ninguno existente.

        Modos soportados:
        - 'current'     : usa las columnas y opciones actuales enviadas desde la pantalla.
        - 'blank'       : crea la configuración desde cero (sin columnas seleccionadas).
        - 'from_config' : parte de una configuración existente (duplicando sus parámetros base).
        """
        clean_name = self._validate_unique_name(nombre)
        slug = re.sub(r"[^a-z0-9]+", "_", normalize_header_key(clean_name).lower()).strip("_")[:28] or "perfil"
        new_id = f"{slug}_{uuid.uuid4().hex[:6]}"
        ts = _now_str()

        if mode == "blank":
            init_cols: list[dict[str, Any]] = []
            init_opts = _sanitize_options(opciones)
            init_eqs: dict[str, Any] = {}
            default_desc = "Configuración personalizada creada desde cero."
        elif mode == "from_config" and source_config_id:
            src_prof = self.get_config(source_config_id)
            init_cols = copy.deepcopy(src_prof.get("columnas", []))
            init_opts = _sanitize_options(opciones, base_opts=src_prof.get("opciones"))
            init_eqs = copy.deepcopy(src_prof.get("equivalencias", {}))
            default_desc = f"Configuración personalizada creada a partir de '{src_prof['nombre']}'."
        else:
            init_cols = _sanitize_columns(columnas or [])
            init_opts = _sanitize_options(opciones)
            init_eqs = self._build_equivalences_from_columns(init_cols)
            default_desc = "Configuración personalizada guardada por el usuario."

        new_profile = {
            "id": new_id,
            "nombre": clean_name,
            "descripcion": (descripcion or "").strip() or default_desc,
            "es_sistema": False,
            "creado_en": ts,
            "actualizado_en": ts,
            "version": 1,
            "opciones": init_opts,
            "equivalencias": init_eqs,
            "columnas": init_cols,
        }

        if self._supabase:
            self._supabase.insert_profile(new_profile)
        self._loaded_versions[new_id] = 1
        self._write_json_atomic(self._profile_path(new_id), new_profile)

        profiles = self._discover_profiles()
        idx = self._load_index()
        active_id = new_id if activar else (idx.get("active_config_id") or FORMATO_RD_ID)
        self._save_index(active_id, [p["id"] for p in profiles])
        return new_profile

    def duplicate_config(
        self,
        config_id: str,
        new_name: str | None = None,
        activar: bool = True,
    ) -> dict[str, Any]:
        """Duplica cualquier perfil existente en un nuevo perfil personalizado independiente."""
        src = self.get_config(config_id)
        if not new_name or not new_name.strip():
            base_name = f"{src['nombre']} (Copia)"
            candidate = base_name
            counter = 2
            existing_norms = {normalize_header_key(p["nombre"]) for p in self._discover_profiles()}
            while normalize_header_key(candidate) in existing_norms:
                candidate = f"{src['nombre']} (Copia {counter})"
                counter += 1
            new_name = candidate

        return self.create_config(
            nombre=new_name,
            descripcion=f"Duplicado de '{src['nombre']}'.",
            activar=activar,
            mode="from_config",
            source_config_id=src["id"],
        )

    def rename_config(self, config_id: str, new_name: str) -> dict[str, Any]:
        """Cambia el nombre de una configuración sin alterar ninguna otra."""
        expected_ver = self._loaded_versions.get(config_id)
        profiles = self._discover_profiles()
        target = next((p for p in profiles if p["id"] == config_id), None)
        if not target:
            raise KeyError(f"Configuración no encontrada: {config_id}")
        if target.get("es_sistema"):
            raise ValueError(
                f"La configuración del sistema '{target['nombre']}' conserva su nombre oficial. "
                "Si desea otro nombre, use 'Duplicar' o 'Guardar como nueva configuración'."
            )

        clean_name = self._validate_unique_name(new_name, exclude_id=config_id)
        if expected_ver is None:
            expected_ver = int(target.get("version") or 1)
        target["nombre"] = clean_name
        target["actualizado_en"] = _now_str()
        if self._supabase:
            self._supabase.update_profile_optimistic(target, expected_ver)
            self._loaded_versions[config_id] = int(target.get("version", expected_ver + 1))
        else:
            target["version"] = expected_ver + 1
            self._loaded_versions[config_id] = target["version"]
        self._write_json_atomic(self._profile_path(config_id), target)
        return target

    def update_config(
        self,
        config_id: str,
        columnas: list[dict[str, Any]],
        opciones: dict[str, Any] | None = None,
        nombre: str | None = None,
        descripcion: str | None = None,
    ) -> dict[str, Any]:
        """Guarda cambios EXCLUSIVAMENTE sobre el perfil indicado (sin modificar ningún otro archivo JSON)."""
        expected_ver = self._loaded_versions.get(config_id)
        profiles = self._discover_profiles()
        target = next((p for p in profiles if p["id"] == config_id), None)
        if not target:
            raise KeyError(f"Configuración no encontrada: {config_id}")
        if expected_ver is None:
            expected_ver = int(target.get("version") or 1)

        if nombre is not None and nombre.strip() and not target.get("es_sistema"):
            target["nombre"] = self._validate_unique_name(nombre, exclude_id=config_id)
        if descripcion is not None:
            target["descripcion"] = descripcion.strip()

        sanitized_cols = _sanitize_columns(columnas)
        target["columnas"] = sanitized_cols
        target["equivalencias"] = self._build_equivalences_from_columns(
            sanitized_cols, existing_eqs=target.get("equivalencias")
        )
        if opciones is not None:
            target["opciones"] = _sanitize_options(opciones, base_opts=target.get("opciones"))

        target["actualizado_en"] = _now_str()
        if self._supabase:
            self._supabase.update_profile_optimistic(target, expected_ver)
            self._loaded_versions[config_id] = int(target.get("version", expected_ver + 1))
        else:
            target["version"] = expected_ver + 1
            self._loaded_versions[config_id] = target["version"]
        self._write_json_atomic(self._profile_path(config_id), target)
        return target

    def reset_config_to_defaults(self, config_id: str) -> dict[str, Any]:
        """Recupera los valores predeterminados del perfil seleccionado sin afectar otros perfiles."""
        if config_id in SYSTEM_PROFILE_IDS:
            fresh = build_canonical_system_profile(config_id)
            if self._supabase:
                saved = self._supabase.upsert_profile(fresh)
                fresh["version"] = int(saved.get("version") or 1)
            else:
                fresh["version"] = 1
            self._loaded_versions[config_id] = fresh["version"]
            self._write_json_atomic(self._profile_path(config_id), fresh)
            return fresh
        # Para perfiles personalizados, recargar la última versión guardada
        return self.get_config(config_id)

    def delete_config(self, config_id: str) -> bool:
        """Elimina una configuración personalizada; protege FORMATO RD, FORMATO TRANSFERENCIA y FORMATO DS."""
        profiles = self._discover_profiles()
        target = next((p for p in profiles if p["id"] == config_id), None)
        if not target:
            raise KeyError(f"Configuración no encontrada: {config_id}")
        if target.get("es_sistema") or config_id in SYSTEM_PROFILE_IDS:
            raise ValueError(
                f"La configuración del sistema '{target['nombre']}' está protegida contra eliminación."
            )

        if self._supabase:
            self._supabase.delete_profile(config_id)
        self._loaded_versions.pop(config_id, None)
        p_path = self._profile_path(config_id)
        if os.path.exists(p_path):
            os.remove(p_path)

        remaining = self._discover_profiles()
        idx = self._load_index()
        active_id = idx.get("active_config_id")
        if active_id == config_id or not any(p["id"] == active_id for p in remaining):
            active_id = FORMATO_RD_ID
        self._save_index(active_id, [p["id"] for p in remaining])
        return True

    def apply_config_to_columns(
        self,
        excel_columns: list[dict[str, Any]],
        config_id: str | None = None,
        use_canonical_institutional: bool = False,
    ) -> dict[str, Any]:
        """Aplica EXCLUSIVAMENTE el perfil indicado sobre TODOS los encabezados detectados del archivo.

        - Muestra el 100% de encabezados del archivo original (sin ocultar ninguno).
        - Marca con checkbox (selected=True) ÚNICAMENTE las columnas configuradas en ese perfil.
        - Nunca inventa columnas ni selecciona todas por defecto.
        - No utiliza encabezados agrupados (encabezado de una sola fila).
        """
        cfg = build_canonical_formato_rd() if use_canonical_institutional else self.get_config(config_id)
        prof_equivalencias = cfg.get("equivalencias") or {}

        eq_norm: dict[str, dict[str, Any]] = {
            normalize_header_key(k): v for k, v in prof_equivalencias.items()
        }

        excel_by_norm: dict[str, list[dict[str, Any]]] = {}
        for col in excel_columns:
            k = normalize_header_key(col["original_header"])
            excel_by_norm.setdefault(k, []).append(col)

        used_col_indices: set[int] = set()
        ordered_result: list[dict[str, Any]] = []

        # 1. Columnas definidas por el perfil en su orden exacto
        cfg_cols_sorted = sorted(cfg.get("columnas", []), key=lambda x: int(x.get("order", 9999)))
        for rule in cfg_cols_sorted:
            candidates = [rule.get("original_header", "")] + list(rule.get("aliases") or [])
            matched_excel_col = None
            for cand in candidates:
                norm_cand = normalize_header_key(cand)
                if not norm_cand:
                    continue
                for candidate_col in excel_by_norm.get(norm_cand, []):
                    if candidate_col["col_index"] not in used_col_indices:
                        matched_excel_col = candidate_col
                        break
                if matched_excel_col is not None:
                    break

            if matched_excel_col is not None:
                used_col_indices.add(matched_excel_col["col_index"])
                norm_h = normalize_header_key(matched_excel_col["original_header"])
                eq_fallback = eq_norm.get(norm_h, {})
                final_h = rule.get("final_header") or matched_excel_col["original_header"]
                raw_group = str(rule.get("group_header") or eq_fallback.get("group_header") or "").strip()
                group_h = _resolve_default_group(matched_excel_col["original_header"], final_h, raw_group)
                ordered_result.append({
                    "col_index": matched_excel_col["col_index"],
                    "original_header": matched_excel_col["original_header"],
                    "final_header": final_h,
                    "group_header": group_h,
                    "format": rule.get("format") or matched_excel_col.get("inferred_format", "auto"),
                    "width": rule.get("width") or eq_fallback.get("width"),
                    "selected": bool(rule.get("selected", True)),
                    "sample_values": matched_excel_col.get("sample_values", []),
                })

        matched_count = sum(1 for c in ordered_result if c["selected"])

        # 2. Todas las columnas restantes del archivo (visibles y DESMARCADAS)
        for col in excel_columns:
            if col["col_index"] in used_col_indices:
                continue
            norm_h = normalize_header_key(col["original_header"])
            eq = eq_norm.get(norm_h)
            final_h = eq["final_header"] if eq else col["original_header"]
            raw_group = str((eq.get("group_header") if eq else None) or col.get("detected_group") or "").strip()
            group_h = _resolve_default_group(col["original_header"], final_h, raw_group)
            ordered_result.append({
                "col_index": col["col_index"],
                "original_header": col["original_header"],
                "final_header": final_h,
                "group_header": group_h,
                "format": (eq.get("format") if eq and eq.get("format") else col.get("inferred_format", "auto")),
                "width": (eq.get("width") if eq else None),
                "selected": False,
                "sample_values": col.get("sample_values", []),
            })

        for idx, item in enumerate(ordered_result, start=1):
            item["order"] = idx

        if cfg["id"] == FORMATO_RD_ID:
            order_mode = "institucional"
        elif not cfg.get("columnas"):
            order_mode = "original"
        else:
            order_mode = "personalizado"

        return {
            "config_id": cfg["id"],
            "config_name": cfg["nombre"],
            "es_sistema": bool(cfg.get("es_sistema")),
            "actualizado_en": cfg.get("actualizado_en", ""),
            "order_mode": order_mode,
            "matched_count": matched_count,
            "configured_columns_count": len([c for c in cfg.get("columnas", []) if c.get("selected", True)]),
            "opciones": copy.deepcopy(cfg.get("opciones", default_presentation_options())),
            "columns": ordered_result,
        }
