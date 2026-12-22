"""
cuaderno_envases.py — Cuaderno Digital de Consumo de Envases en Producción (FO003 - RP06 - PRO).
100% Modo Claro, sincronizado en tiempo real (SSE), casado automáticamente con el puesto de
Despaletizador (Grupo A / Grupo B) de la Pizarra Digital de Envasado, soporte multi-proveedor
(AMCOR y OTRO: LT / VL / otros prefijos) y exportación/importación Excel oficial (.xlsx)
para todas las líneas (L1, L2, L3, L4) y sus presentaciones.
"""

import base64
import csv
import hashlib
import io
import json
import os
import re
import threading
import time
import unicodedata
import uuid
import xml.etree.ElementTree as ET
import zipfile
from copy import copy
from datetime import date as dt_date, datetime, time as dt_time
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from flask import Blueprint, Response, jsonify, redirect, render_template, request, send_file, session
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
try:
    from PIL import Image as _PILImage, ImageOps as _PILImageOps
except ImportError:  # pragma: no cover
    _PILImage = None
    _PILImageOps = None

from db_compat import (
    get_db,
    get_user_signature,
    get_weekly_group_shift_schedule,
    plant_now,
    registrar_auditoria,
    set_user_signature,
)
from observabilidad import TTLCache, compute_etag, etag_matches
from storage_supabase import (
    decode_and_validate_label_data_url,
    delete_cuaderno_label_photo,
    get_supabase_storage_origin,
    read_local_cuaderno_photo,
    store_cuaderno_label_photo,
)
from seguridad import (
    ROLES_CUADERNO_ADMIN,
    SESION_MAX_S,
    get_csp_nonce,
    get_csrf_token,
    ip_cliente,
    is_valid_op_id,
    validar_archivo_importacion,
    validar_fecha_logica,
    validar_imagen_data_url,
)

LINEAS_CUADERNO = ("L1", "L2", "L3", "L4")
TURNOS_CUADERNO = ("T1", "T2", "T3")
PREFIJOS_VALIDOS = ("LT", "VL", "OT")
_PREFIJO_CUSTOM_RE = re.compile(r"^[A-Z0-9]{1,4}$")

LINEA_DEFAULTS: Dict[str, Dict[str, Any]] = {
    "L1": {
        "nombre": "Línea 1",
        "codigo": "Cod.B",
        "presentaciones": [
            {"label": "355 ml", "cod": "32"},
        ],
        "default_pres": "355 ml",
        "tiene_sabor": False,
        "guia": {"lote": "181216AMR", "hora_desp": "11:00:00", "pref": "LT/VL", "bull": "83505072", "fecha_prod": "12/16/18", "hora_p": "05:37:00"},
    },
    "L2": {
        "nombre": "Línea 2",
        "codigo": "Cod.B",
        "presentaciones": [
            {"label": "600 ml", "cod": "80"},
            {"label": "1500 ml", "cod": "59"},
        ],
        "default_pres": "600 ml",
        "tiene_sabor": False,
        "guia": {"lote": "181216AMR", "hora_desp": "11:00:00", "pref": "LT/VL", "bull": "83505072", "fecha_prod": "12/16/18", "hora_p": "05:37:00"},
    },
    "L3": {
        "nombre": "Línea 3",
        "codigo": "Cod.B",
        "presentaciones": [
            {"label": "5 Litros (5L)", "cod": "390"},
        ],
        "default_pres": "5 Litros (5L)",
        "tiene_sabor": False,
        "guia": {"lote": "261118AMR", "hora_desp": "11:00:00", "pref": "LT/VL", "bull": "G3228973", "fecha_prod": "11/18/26", "hora_p": "09:23:00"},
    },
    "L4": {
        "nombre": "Línea 4",
        "codigo": "Cod.B",
        "presentaciones": [
            {"label": "500 ml", "cod": "18"},
            {"label": "1000 ml", "cod": ""},
        ],
        "default_pres": "500 ml",
        "tiene_sabor": True,
        "guia": {"lote": "191017AMR", "hora_desp": "11:00:00", "pref": "LT/VL", "bull": "91916156", "fecha_prod": "2019-10-17", "hora_p": "07:49:00"},
    },
}

_CUADERNO_HOJAS_ALTER_SQL: Dict[str, str] = {
    "operador_auto": "ALTER TABLE cuaderno_hojas ADD COLUMN operador_auto INTEGER NOT NULL DEFAULT 1",
    "analista_calidad": "ALTER TABLE cuaderno_hojas ADD COLUMN analista_calidad TEXT NOT NULL DEFAULT ''",
    "facilitador": "ALTER TABLE cuaderno_hojas ADD COLUMN facilitador TEXT NOT NULL DEFAULT ''",
    "firma_facilitador_por": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_facilitador_por TEXT NOT NULL DEFAULT ''",
    "firma_facilitador_en": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_facilitador_en TEXT NOT NULL DEFAULT ''",
    "firma_facilitador_hash": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_facilitador_hash TEXT NOT NULL DEFAULT ''",
    "firma_facilitador_img": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_facilitador_img TEXT NOT NULL DEFAULT ''",
    "firma_facilitador_invalida": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_facilitador_invalida INTEGER NOT NULL DEFAULT 0",
    "firma_analista_por": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_analista_por TEXT NOT NULL DEFAULT ''",
    "firma_analista_en": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_analista_en TEXT NOT NULL DEFAULT ''",
    "firma_analista_hash": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_analista_hash TEXT NOT NULL DEFAULT ''",
    "firma_analista_img": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_analista_img TEXT NOT NULL DEFAULT ''",
    "firma_analista_invalida": "ALTER TABLE cuaderno_hojas ADD COLUMN firma_analista_invalida INTEGER NOT NULL DEFAULT 0",
}

_VOID_BLANK = "/////"
_VOID_BLANK_RE = re.compile(r"^(?:/{2,}|\u2014+)$")


def _strip_void_blank(val: Any) -> str:
    s = str(val or "").strip()
    if not s or _VOID_BLANK_RE.match(s):
        return ""
    return s


def _normalize_signature_png_data_url(raw_data_url: str) -> Tuple[str, str]:
    """
    Valida y normaliza una firma digital (dibujada en canvas o foto en hoja blanca):
    - Si tiene fondo opaco claro (papel), elimina el fondo a transparente conservando la tinta.
    - Recorta al cuadro mínimo de la firma + margen y redimensiona a máx. 420x130 px.
    Devuelve (data_url_png, error_msg).
    """
    raw = str(raw_data_url or "").strip()
    if not raw:
        return "", "Dibuja tu firma o sube una foto de tu firma."
    ok_img, err_img = validar_imagen_data_url(raw)
    if not ok_img:
        return "", err_img or "Imagen de firma inválida."
    if _PILImage is None:
        return raw, ""
    try:
        _, b64_part = raw.split(",", 1)
        raw_bytes = base64.b64decode(b64_part, validate=False)
        with _PILImage.open(io.BytesIO(raw_bytes)) as im_in:
            if _PILImageOps is not None:
                im_in = _PILImageOps.exif_transpose(im_in)
            rgba = im_in.convert("RGBA")
            rgba.thumbnail((840, 420), _PILImage.Resampling.LANCZOS)
            w, h = rgba.size
            px = rgba.load()

            # Detectar si proviene de foto en hoja blanca (esquinas/bordes opacos y claros)
            sample_coords = [
                (0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1),
                (w // 2, 0), (w // 2, h - 1), (0, h // 2), (w - 1, h // 2),
            ]
            sample_alphas = [px[x, y][3] for x, y in sample_coords]
            sample_lums = [0.299 * px[x, y][0] + 0.587 * px[x, y][1] + 0.114 * px[x, y][2] for x, y in sample_coords]
            is_paper_bg = (sum(sample_alphas) / len(sample_alphas) > 220) and (sum(sample_lums) / len(sample_lums) > 165)

            if is_paper_bg:
                bg_lum = min(235.0, max(170.0, (sum(sample_lums) / len(sample_lums)) - 22.0))
                new_data = []
                for r, g, b, a in rgba.getdata():
                    lum = 0.299 * r + 0.587 * g + 0.114 * b
                    if lum >= bg_lum or a < 20:
                        new_data.append((0, 0, 0, 0))
                    else:
                        strength = min(1.0, (bg_lum - lum) / max(45.0, bg_lum * 0.42))
                        alpha_out = int(round(strength * 255))
                        if alpha_out < 24:
                            new_data.append((0, 0, 0, 0))
                        else:
                            # Preservar tono azul/negro del bolígrafo oscureciendo ligeramente para nitidez al imprimir
                            new_data.append((int(r * 0.55), int(g * 0.58), int(b * 0.72), alpha_out))
                rgba.putdata(new_data)
                # Limpiar posible sombra/borde del escáner en los márgenes extremos de la hoja
                if w > 120 and h > 60:
                    margin_x = max(4, int(round(w * 0.015)))
                    margin_y = max(4, int(round(h * 0.02)))
                    rgba = rgba.crop((margin_x, margin_y, w - margin_x, h - margin_y))

            alpha_mask = rgba.getchannel("A").point(lambda v: 255 if v > 18 else 0)
            bbox = alpha_mask.getbbox()
            if not bbox:
                return "", "La firma está vacía. Dibuja tu firma con trazo visible o sube una foto clara."

            left, top, right, bottom = bbox
            crop = rgba.crop((left, top, right, bottom))
            pad = 8
            padded = _PILImage.new("RGBA", (crop.width + pad * 2, crop.height + pad * 2), (0, 0, 0, 0))
            padded.paste(crop, (pad, pad))
            padded.thumbnail((420, 130), _PILImage.Resampling.LANCZOS)

            out = io.BytesIO()
            padded.save(out, format="PNG", optimize=True)
            b64_out = base64.b64encode(out.getvalue()).decode("ascii")
            return f"data:image/png;base64,{b64_out}", ""
    except Exception:
        return "", "No se pudo procesar la imagen de firma. Intenta dibujar de nuevo o subir un PNG/JPG válido."


def _decode_sig_png_bytes(data_url: str) -> bytes:
    raw = str(data_url or "").strip()
    if not raw.startswith("data:image/png;base64,"):
        return b""
    try:
        data = base64.b64decode(raw.split(",", 1)[1], validate=False)
        return data if data.startswith(b"\x89PNG\r\n\x1a\n") else b""
    except Exception:
        return b""


def _format_sig_short_ts(iso_ts: str) -> str:
    raw = str(iso_ts or "").strip()
    if not raw:
        return ""
    try:
        dt = datetime.fromisoformat(raw.replace("Z", "+00:00"))
        return dt.strftime("%d/%m/%y %H:%M")
    except Exception:
        return raw[:16]


def _compute_hoja_signature_hash(hoja: Dict[str, Any], registros: List[Dict[str, Any]]) -> str:
    canonical = {
        "fecha": str(hoja.get("fecha") or ""),
        "linea": str(hoja.get("linea") or ""),
        "turno": str(hoja.get("turno") or ""),
        "operador": str(hoja.get("operador") or ""),
        "relevo": str(hoja.get("relevo") or ""),
        "presentacion": str(hoja.get("presentacion") or ""),
        "sabor": str(hoja.get("sabor") or ""),
        "material_sap": str(hoja.get("material_sap") or ""),
        "registros": [
            {
                "n": int(r.get("num_item") or 0),
                "lote_sap": str(r.get("lote_sap") or ""),
                "hora_desp": str(r.get("hora_desp") or ""),
                "prefijo": str(r.get("prefijo_proveedor") or ""),
                "bull": str(r.get("codigo_bull") or ""),
                "fecha_prod": str(r.get("fecha_prod") or ""),
                "hora_prod": str(r.get("hora_prod") or ""),
                "obs": str(r.get("observacion") or ""),
            }
            for r in registros
        ],
    }
    blob = json.dumps(canonical, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(blob).hexdigest()[:12].upper()


def _invalidate_hoja_signatures(conn: Any, hoja_id: str, actor: str, ip: str = "", ruta: str = "") -> bool:
    """Invalida automáticamente las firmas digitales vigentes de la hoja cuando se modifica una paleta."""
    row = conn.execute(
        """
        SELECT firma_facilitador_en, firma_facilitador_invalida, firma_analista_en, firma_analista_invalida
        FROM cuaderno_hojas
        WHERE id = ?
        """,
        (hoja_id,),
    ).fetchone()
    if not row:
        return False
    fac_signed = bool((row["firma_facilitador_en"] or "").strip()) and not bool(row["firma_facilitador_invalida"])
    ana_signed = bool((row["firma_analista_en"] or "").strip()) and not bool(row["firma_analista_invalida"])
    if not (fac_signed or ana_signed):
        return False
    conn.execute(
        """
        UPDATE cuaderno_hojas
        SET firma_facilitador_invalida = CASE WHEN firma_facilitador_en != '' THEN 1 ELSE firma_facilitador_invalida END,
            firma_analista_invalida = CASE WHEN firma_analista_en != '' THEN 1 ELSE firma_analista_invalida END
        WHERE id = ?
        """,
        (hoja_id,),
    )
    registrar_auditoria(
        evento="FIRMA_CUADERNO_INVALIDADA",
        usuario=actor,
        ip=ip,
        ruta=ruta,
        detalle=f"Hoja {hoja_id} modificada después de firmada; se requiere volver a firmar.",
    )
    return True


def _normalize_supervisor_key(nombre: Any) -> str:
    raw = str(nombre or "").strip()
    if not raw:
        return ""
    decomposed = unicodedata.normalize("NFKD", raw)
    stripped = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", stripped).strip().lower()


def _list_supervisores_con_firmas(conn: Any, include_png: bool = False) -> List[Dict[str, Any]]:
    """
    Devuelve la lista consolidada de supervisores/facilitadores (desde la nómina de Supervisión
    en `operadores` + cualquier firma cargada en `cuaderno_firmas_supervisores`), indicando
    quién ya tiene firma digital cargada.
    """
    op_cols = conn.table_columns("operadores")
    has_tipo_personal = "tipo_personal" in op_cols
    if has_tipo_personal:
        op_rows = conn.execute(
            """
            SELECT nombre, puesto
            FROM operadores
            WHERE tipo_personal = 'supervision'
               OR columna = 'SUPERVISION'
               OR LOWER(puesto) LIKE '%supervisor%'
               OR LOWER(puesto) LIKE '%facilitador%'
            ORDER BY nombre ASC
            """
        ).fetchall()
    else:
        op_rows = conn.execute(
            """
            SELECT nombre, puesto
            FROM operadores
            WHERE columna = 'SUPERVISION'
               OR LOWER(puesto) LIKE '%supervisor%'
               OR LOWER(puesto) LIKE '%facilitador%'
            ORDER BY nombre ASC
            """
        ).fetchall()

    sig_rows = conn.execute(
        """
        SELECT supervisor_key, nombre, puesto, firma_png, updated_at, updated_by
        FROM cuaderno_firmas_supervisores
        ORDER BY nombre ASC
        """
    ).fetchall()

    merged: Dict[str, Dict[str, Any]] = {}
    for r in op_rows:
        nombre = _clean_str(r["nombre"], 80)
        key = _normalize_supervisor_key(nombre)
        if not key:
            continue
        puesto = _clean_str(r["puesto"], 60) or "Supervisor"
        if key not in merged:
            entry: Dict[str, Any] = {
                "supervisor_key": key,
                "nombre": nombre,
                "puesto": puesto,
                "has_firma": False,
                "updated_at": "",
            }
            if include_png:
                entry["firma_png"] = ""
            merged[key] = entry

    for sr in sig_rows:
        key = str(sr["supervisor_key"] or "").strip() or _normalize_supervisor_key(sr["nombre"])
        if not key:
            continue
        png = str(sr["firma_png"] or "").strip()
        has_sig = bool(png.startswith("data:image/"))
        if key in merged:
            merged[key]["has_firma"] = has_sig
            merged[key]["updated_at"] = str(sr["updated_at"] or "")
            if not merged[key]["puesto"] and sr["puesto"]:
                merged[key]["puesto"] = _clean_str(sr["puesto"], 60)
            if include_png:
                merged[key]["firma_png"] = png if has_sig else ""
        else:
            entry = {
                "supervisor_key": key,
                "nombre": _clean_str(sr["nombre"], 80),
                "puesto": _clean_str(sr["puesto"], 60) or "Supervisor",
                "has_firma": has_sig,
                "updated_at": str(sr["updated_at"] or ""),
            }
            if include_png:
                entry["firma_png"] = png if has_sig else ""
            merged[key] = entry

    def _sort_key(item: Dict[str, Any]) -> Tuple[int, str]:
        p = str(item.get("puesto") or "").lower()
        prio = 0 if ("supervisor" in p or "facilitador" in p) else 1
        return (prio, _normalize_supervisor_key(item.get("nombre") or ""))

    return sorted(merged.values(), key=_sort_key)


def _get_supervisor_signature(conn: Any, nombre: str) -> Tuple[str, str]:
    """Busca la firma digital guardada de un supervisor por nombre (insensible a acentos/mayúsculas)."""
    key = _normalize_supervisor_key(nombre)
    if not key:
        return "", ""
    row = conn.execute(
        """
        SELECT nombre, firma_png
        FROM cuaderno_firmas_supervisores
        WHERE supervisor_key = ?
        """,
        (key,),
    ).fetchone()
    if not row:
        return "", ""
    png = str(row["firma_png"] or "").strip()
    if not png.startswith("data:image/"):
        return "", ""
    return _clean_str(row["nombre"], 80), png


def _set_supervisor_signature(conn: Any, nombre: str, puesto: str, firma_png: str, actor: str) -> str:
    """Guarda o elimina la firma digital asociada a un supervisor."""
    clean_nombre = _clean_str(nombre, 80)
    key = _normalize_supervisor_key(clean_nombre)
    if not key:
        return ""
    if not firma_png:
        conn.execute("DELETE FROM cuaderno_firmas_supervisores WHERE supervisor_key = ?", (key,))
        return key
    clean_puesto = _clean_str(puesto, 60) or "Supervisor"
    now_s = _now_iso()
    conn.execute(
        """
        INSERT INTO cuaderno_firmas_supervisores (supervisor_key, nombre, puesto, firma_png, updated_at, updated_by)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT (supervisor_key) DO UPDATE SET
            nombre = EXCLUDED.nombre,
            puesto = CASE WHEN EXCLUDED.puesto != '' THEN EXCLUDED.puesto ELSE cuaderno_firmas_supervisores.puesto END,
            firma_png = EXCLUDED.firma_png,
            updated_at = EXCLUDED.updated_at,
            updated_by = EXCLUDED.updated_by
        """,
        (key, clean_nombre, clean_puesto, firma_png, now_s, actor),
    )
    return key


def _get_pendientes_firma_dia(conn: Any, fecha: str) -> List[Dict[str, Any]]:
    """
    Devuelve todas las hojas de la fecha indicada que tienen al menos 1 paleta registrada
    y aún NO cuentan con firma digital vigente de Facilitador/Supervisor.
    Un cuaderno con producción en un turno no puede considerarse cerrado sin su firma.
    """
    today_now = _today_ymd()
    turno_now = _infer_current_turno()
    rows = conn.execute(
        """
        SELECT h.id, h.fecha, h.linea, h.turno, h.facilitador,
               h.firma_facilitador_por, h.firma_facilitador_en, h.firma_facilitador_invalida,
               COUNT(r.id) AS total_paletas
        FROM cuaderno_hojas h
        JOIN cuaderno_registros r ON r.hoja_id = h.id
        WHERE h.fecha = ?
        GROUP BY h.id, h.fecha, h.linea, h.turno, h.facilitador,
                 h.firma_facilitador_por, h.firma_facilitador_en, h.firma_facilitador_invalida
        HAVING COUNT(r.id) > 0
        ORDER BY h.turno ASC, h.linea ASC
        """,
        (fecha,),
    ).fetchall()
    pendientes: List[Dict[str, Any]] = []
    for row in rows:
        signed_en = str(row["firma_facilitador_en"] or "").strip()
        invalida = bool(row["firma_facilitador_invalida"])
        fac_name = str(row["facilitador"] or "").strip()
        signed_por = str(row["firma_facilitador_por"] or "").strip()
        mismatch = bool(fac_name and signed_por and _normalize_supervisor_key(fac_name) != _normalize_supervisor_key(signed_por))
        if signed_en and not invalida and not mismatch:
            continue
        turno_row = str(row["turno"] or "T1")
        turno_cerrado = bool(fecha < today_now or (fecha == today_now and turno_row != turno_now))
        pendientes.append(
            {
                "hoja_id": row["id"],
                "fecha": row["fecha"],
                "linea": row["linea"],
                "turno": turno_row,
                "facilitador": fac_name,
                "total_paletas": int(row["total_paletas"] or 0),
                "firma_invalida": invalida,
                "turno_cerrado": turno_cerrado,
            }
        )
    return pendientes

# Datos impresos en texto (no vienen en la barra 1D): se leen por OCR de la foto o se escriben a mano.
_CUADERNO_REGISTROS_ALTER_SQL: Dict[str, str] = {
    "cantidad": "ALTER TABLE cuaderno_registros ADD COLUMN cantidad TEXT NOT NULL DEFAULT ''",
    "operador_proveedor": "ALTER TABLE cuaderno_registros ADD COLUMN operador_proveedor TEXT NOT NULL DEFAULT ''",
    "material_sap": "ALTER TABLE cuaderno_registros ADD COLUMN material_sap TEXT NOT NULL DEFAULT ''",
    "foto_etiqueta_thumb": "ALTER TABLE cuaderno_registros ADD COLUMN foto_etiqueta_thumb TEXT NOT NULL DEFAULT ''",
}


def _amcor_mid_bar_bull(first_digit: str, tail7: str) -> str:
    """Barra central AMCOR (ej. 011563228973): el dígito 6 representa la letra G del Bull (G3228973)."""
    return ("G" if first_digit == "6" else first_digit) + tail7

# Soporta etiquetas AMCOR (LTG3228973, VLG2853755, 011563228973, 011162853755) y otros proveedores (VL91916156, VL62477447, prefijos 2 letras o numéricos)
_BULL_TOKEN_RE = re.compile(r"\b(VL|LT|OT)\s*[-:]?\s*([A-Z0-9]{6,12})\b", re.IGNORECASE)
_OTHER_PREFIX_BULL_RE = re.compile(r"\b(?!(?:NO|ID|OK|SAP)\b)([A-Z]{2})\s*[-:]?\s*((?=[A-Z0-9]*\d{4})[A-Z0-9]{6,12})\b", re.IGNORECASE)
_SAP_MATERIAL_RE = re.compile(r"\b(500\d{5})\b")
_AMCOR_UPPER_BAR_RE = re.compile(r"\b0?(115|111)(\d)(\d{7})\b")
_DIGITS_8_RE = re.compile(r"\b([A-Z]?\d{7,8})\b", re.IGNORECASE)
_TIME_HHMM_RE = re.compile(r"\b([01]?\d|2[0-3]):([0-5]\d)(?::([0-5]\d))?\b")
_DATE_PRINT_RE = re.compile(r"\b(\d{2}[/-]\d{2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2})\b")
_SPARKLING_RE = re.compile(r"\bSPARKL[I1L]NG\b", re.IGNORECASE)
_L2_600_MARKER_RE = re.compile(r"\b(?:MINALBA\s*TR|MINALBATR|SERVSOPF|3040|29/25)\b", re.IGNORECASE)
_L4_STRONG_MARKER_RE = re.compile(r"\b(?:SPARKL[I1L]NG|2660|C/G|LIMON|TORONJA|NARANJA|COCO)\b", re.IGNORECASE)
_CANT_PK_RE = re.compile(r"\b(\d{2,5})\s+\d{3,5}[A-Z]{2}\d{1,3}\b", re.IGNORECASE)
_CANT_LBL_RE = re.compile(r"CANTIDAD\s*[:.]?\s*(\d{2,5})\b", re.IGNORECASE)
_OP_LBL_RE = re.compile(r"OPERADOR\s*[:.]?\s*([A-Z]{4,14})\b", re.IGNORECASE)

SAP_MATERIAL_CATALOG: Dict[str, Dict[str, str]] = {
    "50028404": {"linea": "L2", "presentacion": "600 ml", "proveedor_envase": "AMCOR", "proveedor_otro": ""},
    "50034443": {"linea": "L2", "presentacion": "600 ml", "proveedor_envase": "AMCOR", "proveedor_otro": ""},
    "50033037": {"linea": "L2", "presentacion": "1500 ml", "proveedor_envase": "AMCOR", "proveedor_otro": ""},
    "50034396": {"linea": "L3", "presentacion": "5 Litros (5L)", "proveedor_envase": "AMCOR", "proveedor_otro": ""},
    "50039501": {"linea": "L4", "presentacion": "500 ml", "proveedor_envase": "AMCOR", "proveedor_otro": "", "sabor": "Sparkling"},
}

_PRES_DETECT_RULES: Tuple[Tuple[re.Pattern, str, str], ...] = (
    (re.compile(r"(?:^|[^0-9.,]|[^0-9][.,])(?:1[.,]5\s*(?:LITROS?|LTS?|LT|L)|1500\s*ML)(?=$|[^A-Z])", re.IGNORECASE), "L2", "1500 ml"),
    (re.compile(r"(?:^|[^0-9.,]|[^0-9][.,])(?:5\s*(?:LITROS?|LTS?|LT|L)|5000\s*ML)(?=$|[^A-Z])", re.IGNORECASE), "L3", "5 Litros (5L)"),
    (re.compile(r"(?:^|[^0-9.,]|[^0-9][.,])(?:1(?:[.,]0)?\s*(?:LITRO|LT|L)|1000\s*ML)(?=$|[^A-Z])", re.IGNORECASE), "L4", "1000 ml"),
    (re.compile(r"(?:^|[^0-9.,]|[^0-9][.,])(?:600\s*ML|0[.,]6\s*(?:LTS?|LT|L))(?=$|[^A-Z])", re.IGNORECASE), "L2", "600 ml"),
    (re.compile(r"(?:^|[^0-9.,]|[^0-9][.,])(?:500\s*ML|0[.,]5\s*(?:LTS?|LT|L))(?=$|[^A-Z])", re.IGNORECASE), "L4", "500 ml"),
    (re.compile(r"(?:^|[^0-9.,]|[^0-9][.,])(?:355\s*ML|0[.,]355\s*(?:LTS?|LT|L))(?=$|[^A-Z])", re.IGNORECASE), "L1", "355 ml"),
)
_SUPPLIER_AMCOR_RE = re.compile(r"\b(?:AMCOR|AMR)\b", re.IGNORECASE)
_SUPPLIER_OTRO_RE = re.compile(
    r"\b(PROPET|PRY|ENVASES\s+INDUSTRIALES(?:\s+DEL\s+CENTRO)?|EIC|VENVIDRIO|PLASTIPAK|ENVASES(?:\s+\w+)?|SMURFIT|ALPLA|CROWN|OWENS)\b",
    re.IGNORECASE,
)

_tag_photo_lock = threading.Lock()
_tag_photo_cache: Dict[str, Tuple[str, str, bytes, str]] = {}
_TAG_PHOTO_CACHE_MAX_BYTES = 16 * 1024 * 1024
_tag_photo_cache_bytes = 0
_cuaderno_cache = TTLCache(default_ttl_s=15.0, max_entries=128)


def invalidate_cuaderno_cache() -> None:
    _cuaderno_cache.invalidate()
_FOTO_RX = re.compile(r"^data:(image/(?:png|jpeg|jpg|webp));base64,([A-Za-z0-9+/=]+)$")
_TAG_PHOTO_MAX_SIDE = 720
_TAG_PHOTO_TARGET_BYTES = 45 * 1024
_TAG_PHOTO_MAX_PIXELS = 4_000_000
_EXCEL_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _excel_safe_text(val: Any) -> str:
    """Neutraliza inyección de fórmulas Excel/CSV (CWE-1236) sin alterar texto operativo normal."""
    if val is None:
        return ""
    s = str(val)
    if not s:
        return ""
    stripped = s.lstrip(" ")
    if s[0] in _EXCEL_FORMULA_PREFIXES or (stripped and stripped[0] in _EXCEL_FORMULA_PREFIXES):
        return "'" + s
    return s


def _compress_label_photo_data_url(raw_data_url: str) -> str:
    """Recompresión optimizada en WebP (~15-45 KB) para guardar en web con peso mínimo y lectura nítida."""
    s = (raw_data_url or "").strip()
    if not s or _PILImage is None:
        return s
    m = _FOTO_RX.match(s)
    if not m:
        return s
    prev_limit = _PILImage.MAX_IMAGE_PIXELS
    try:
        raw_bytes = base64.b64decode(m.group(2), validate=True)
        if not raw_bytes:
            return s
        _PILImage.MAX_IMAGE_PIXELS = _TAG_PHOTO_MAX_PIXELS
        with _PILImage.open(io.BytesIO(raw_bytes)) as probe_img:
            pw, ph = probe_img.size
            if pw <= 0 or ph <= 0 or pw > 4096 or ph > 4096 or (pw * ph) > _TAG_PHOTO_MAX_PIXELS:
                return ""
        # Si ya es WebP válido y está por debajo del tamaño objetivo, conservar tal cual
        if m.group(1).lower() == "image/webp" and len(raw_bytes) <= _TAG_PHOTO_TARGET_BYTES:
            return s
        with _PILImage.open(io.BytesIO(raw_bytes)) as img:
            if _PILImageOps is not None:
                img = _PILImageOps.exif_transpose(img)
            if img.mode not in ("RGB", "L"):
                img = img.convert("RGB")
            w, h = img.size
            max_dim = max(w, h)
            if max_dim > _TAG_PHOTO_MAX_SIDE:
                ratio = _TAG_PHOTO_MAX_SIDE / float(max_dim)
                img = img.resize((max(1, int(round(w * ratio))), max(1, int(round(h * ratio)))), _PILImage.Resampling.LANCZOS)
            best_bytes = None
            for qual in (60, 48, 36):
                buf = io.BytesIO()
                img.save(buf, format="WEBP", quality=qual, method=6)
                cand = buf.getvalue()
                best_bytes = cand
                if len(cand) <= _TAG_PHOTO_TARGET_BYTES:
                    break
            if best_bytes and len(best_bytes) < len(raw_bytes):
                return "data:image/webp;base64," + base64.b64encode(best_bytes).decode("ascii")
    except Exception:
        return ""
    finally:
        _PILImage.MAX_IMAGE_PIXELS = prev_limit
    return s


def _now_iso() -> str:
    return plant_now().strftime("%Y-%m-%d %H:%M:%S")


def _today_ymd() -> str:
    return plant_now().strftime("%Y-%m-%d")


def _infer_current_turno(now_dt: Optional[datetime] = None) -> str:
    """T1: 06:00–14:30, T2: 14:30–22:30, T3: 22:30–06:00."""
    dt = now_dt or plant_now()
    mins = dt.hour * 60 + dt.minute
    if 6 * 60 <= mins < 14 * 60 + 30:
        return "T1"
    if 14 * 60 + 30 <= mins < 22 * 60 + 30:
        return "T2"
    return "T3"


def _clean_str(val: Any, max_len: int = 120) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            s = val.strftime("%d/%m/%y")
        else:
            s = val.strftime("%d/%m/%y %H:%M")
    elif isinstance(val, dt_date):
        s = val.strftime("%d/%m/%y")
    elif isinstance(val, dt_time):
        s = val.strftime("%H:%M:%S") if val.second else val.strftime("%H:%M")
    elif isinstance(val, float) and val.is_integer():
        s = str(int(val))
    else:
        s = str(val)
    return re.sub(r"\s+", " ", s).strip()[:max_len]


def _normalize_prefix(raw_pref: Any, default: str = "LT") -> str:
    raw_up = str(raw_pref or "").strip().upper()
    if raw_up in ("NONE", "-", "SIN"):
        return ""
    s = re.sub(r"[^A-Z0-9]", "", raw_up)[:4]
    if s in PREFIJOS_VALIDOS or _PREFIJO_CUSTOM_RE.match(s):
        return s
    return default


def _clean_bull_code(raw_bull: Any) -> str:
    s = re.sub(r"[^A-Z0-9]", "", str(raw_bull or "").upper())
    if s.startswith(("VL", "LT", "OT")) and len(s) >= 8:
        s = s[2:]
    return s[:12] if len(s) > 12 else s


def _format_lote_proveedor(prefijo: Any, codigo_bull: Any) -> str:
    """Formatea Lote de Proveedor legible en 1 línea preservando iniciales de origen/proveedor (ej. 'LT G3228973', 'VL G2853755')."""
    pref = str(prefijo or "").strip().upper()
    bull = str(codigo_bull or "").strip().upper()
    if pref and bull:
        return f"{pref} {bull}"
    return bull or pref


_DATE_YMD_PARTS_RE = re.compile(r"^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})$")
_DATE_MDY_PARTS_RE = re.compile(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$")


def supplier_initials(proveedor_envase: Any = "AMCOR", proveedor_otro: Any = "") -> str:
    """Devuelve las siglas oficiales del proveedor de botellas para el Lote SAP:
    - AMCOR -> AMR
    - PROPET -> PRY
    - ENVASES INDUSTRIALES DEL CENTRO -> EIC
    """
    prov = _clean_str(proveedor_envase, 40).upper()
    otro = _clean_str(proveedor_otro, 80).upper()
    src = otro if prov == "OTRO" else (prov or "AMCOR")
    if "AMCOR" in src or src == "AMR":
        return "AMR"
    if "PROPET" in src or src == "PRY":
        return "PRY"
    if "ENVASES INDUSTRIALES" in src or "INDUSTRIALES DEL CENTRO" in src or src == "EIC":
        return "EIC"
    letters = re.sub(r"[^A-Z0-9]", "", src)
    if not letters:
        return "AMR"
    return letters[:3]


def format_fecha_prod_dmy(fecha_prod: Any) -> str:
    """Formatea Fecha Prod. para mostrar en Cuaderno/Excel como DD/MM/AA (ej. 11/23/26 -> 23/11/26) sin alterar Lote SAP."""
    s = _clean_str(fecha_prod, 24)
    if not s:
        return ""
    m_ymd = _DATE_YMD_PARTS_RE.match(s)
    if m_ymd:
        yy = m_ymd.group(1)[-2:]
        mm = int(m_ymd.group(2))
        dd = int(m_ymd.group(3))
        if 1 <= mm <= 12 and 1 <= dd <= 31:
            return f"{dd:02d}/{mm:02d}/{yy}"
        return s
    m_mdy = _DATE_MDY_PARTS_RE.match(s)
    if m_mdy:
        p1 = int(m_mdy.group(1))
        p2 = int(m_mdy.group(2))
        yy = m_mdy.group(3)[-2:]
        if p1 > 12 and 1 <= p2 <= 12:
            dd, mm = p1, p2
        elif 1 <= p1 <= 12 and 1 <= p2 <= 31:
            mm, dd = p1, p2
        else:
            return s
        return f"{dd:02d}/{mm:02d}/{yy}"
    return s


def build_lote_sap(fecha_prod: Any, proveedor_envase: Any = "AMCOR", proveedor_otro: Any = "") -> str:
    """Genera Lote SAP en formato AAMMDD + siglas del proveedor (ej. 11/23/26 + AMCOR -> 261123AMR)."""
    s = _clean_str(fecha_prod, 24)
    if not s:
        return ""
    yy = ""
    mm = 0
    dd = 0
    m_ymd = _DATE_YMD_PARTS_RE.match(s)
    if m_ymd:
        yy = m_ymd.group(1)[-2:]
        mm = int(m_ymd.group(2))
        dd = int(m_ymd.group(3))
    else:
        m_mdy = _DATE_MDY_PARTS_RE.match(s)
        if not m_mdy:
            return ""
        p1 = int(m_mdy.group(1))
        p2 = int(m_mdy.group(2))
        yy = m_mdy.group(3)[-2:]
        if p1 > 12 and 1 <= p2 <= 12:
            dd, mm = p1, p2
        else:
            mm, dd = p1, p2
    if not (1 <= mm <= 12 and 1 <= dd <= 31):
        return ""
    siglas = supplier_initials(proveedor_envase, proveedor_otro)
    return f"{yy}{mm:02d}{dd:02d}{siglas}"


def _effective_group(row: Any) -> str:
    estado = str(row["estado"] or "normal").strip()
    cambio = str(row["cambio_grupo"] or "").strip()
    grupo = str(row["grupo"] or "").strip()
    if estado == "cambio_turno" and cambio:
        return cambio
    return grupo


def init_cuaderno_tables(conn: Any) -> None:
    """Crea y migra tablas e índices del Cuaderno Digital FO003-RP06-PRO en SQLite o PostgreSQL."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS cuaderno_hojas (
            id TEXT PRIMARY KEY,
            fecha TEXT NOT NULL,
            linea TEXT NOT NULL,
            turno TEXT NOT NULL,
            grupo TEXT NOT NULL DEFAULT '',
            codigo_linea TEXT NOT NULL DEFAULT 'Cod.B',
            operador TEXT NOT NULL DEFAULT '',
            operador_auto INTEGER NOT NULL DEFAULT 1,
            relevo TEXT NOT NULL DEFAULT '',
            proveedor_envase TEXT NOT NULL DEFAULT 'AMCOR',
            proveedor_otro TEXT NOT NULL DEFAULT '',
            presentacion TEXT NOT NULL DEFAULT '500 ml',
            sabor TEXT NOT NULL DEFAULT '',
            material_sap TEXT NOT NULL DEFAULT '',
            analista_calidad TEXT NOT NULL DEFAULT '',
            facilitador TEXT NOT NULL DEFAULT '',
            firma_facilitador_por TEXT NOT NULL DEFAULT '',
            firma_facilitador_en TEXT NOT NULL DEFAULT '',
            firma_facilitador_hash TEXT NOT NULL DEFAULT '',
            firma_facilitador_img TEXT NOT NULL DEFAULT '',
            firma_facilitador_invalida INTEGER NOT NULL DEFAULT 0,
            firma_analista_por TEXT NOT NULL DEFAULT '',
            firma_analista_en TEXT NOT NULL DEFAULT '',
            firma_analista_hash TEXT NOT NULL DEFAULT '',
            firma_analista_img TEXT NOT NULL DEFAULT '',
            firma_analista_invalida INTEGER NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL,
            updated_by TEXT NOT NULL DEFAULT ''
        )
        """
    )
    existing_cols = conn.table_columns("cuaderno_hojas")
    for col_name, alter_sql in _CUADERNO_HOJAS_ALTER_SQL.items():
        if col_name not in existing_cols:
            conn.execute(alter_sql)

    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS cuaderno_registros (
            id TEXT PRIMARY KEY,
            hoja_id TEXT NOT NULL,
            num_item INTEGER NOT NULL DEFAULT 1,
            lote_sap TEXT NOT NULL DEFAULT '',
            hora_desp TEXT NOT NULL DEFAULT '',
            prefijo_proveedor TEXT NOT NULL DEFAULT 'LT',
            codigo_bull TEXT NOT NULL DEFAULT '',
            fecha_prod TEXT NOT NULL DEFAULT '',
            hora_prod TEXT NOT NULL DEFAULT '',
            observacion TEXT NOT NULL DEFAULT '',
            raw_barcode TEXT NOT NULL DEFAULT '',
            foto_etiqueta TEXT NOT NULL DEFAULT '',
            foto_etiqueta_thumb TEXT NOT NULL DEFAULT '',
            cantidad TEXT NOT NULL DEFAULT '',
            operador_proveedor TEXT NOT NULL DEFAULT '',
            material_sap TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            created_by TEXT NOT NULL DEFAULT ''
        )
        """
    )
    existing_reg_cols = conn.table_columns("cuaderno_registros")
    for col_name, alter_sql in _CUADERNO_REGISTROS_ALTER_SQL.items():
        if col_name not in existing_reg_cols:
            conn.execute(alter_sql)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS cuaderno_firmas_supervisores (
            supervisor_key TEXT PRIMARY KEY,
            nombre TEXT NOT NULL,
            puesto TEXT NOT NULL DEFAULT '',
            firma_png TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL,
            updated_by TEXT NOT NULL DEFAULT ''
        )
        """
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_cuaderno_hojas_fecha_linea ON cuaderno_hojas (fecha DESC, linea, turno)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_cuaderno_reg_hoja_num ON cuaderno_registros (hoja_id, num_item ASC)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_cuaderno_reg_bull ON cuaderno_registros (hoja_id, codigo_bull)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_cuaderno_reg_bull_global ON cuaderno_registros (codigo_bull)")


def _find_duplicate_bull_error(conn: Any, codigo_bull: str, fecha: str, linea: str, turno: str, exclude_reg_id: str = "") -> str:
    """Devuelve mensaje de error si el codigo Bull/paleta ya fue escaneado en cualquier hoja."""
    if not codigo_bull:
        return ""
    if exclude_reg_id:
        dup = conn.execute(
            """
            SELECT r.num_item, r.hora_desp, r.prefijo_proveedor, h.fecha, h.linea, h.turno
            FROM cuaderno_registros r
            JOIN cuaderno_hojas h ON h.id = r.hoja_id
            WHERE r.codigo_bull = ? AND r.id != ?
            LIMIT 1
            """,
            (codigo_bull, exclude_reg_id),
        ).fetchone()
    else:
        dup = conn.execute(
            """
            SELECT r.num_item, r.hora_desp, r.prefijo_proveedor, h.fecha, h.linea, h.turno
            FROM cuaderno_registros r
            JOIN cuaderno_hojas h ON h.id = r.hoja_id
            WHERE r.codigo_bull = ?
            LIMIT 1
            """,
            (codigo_bull,),
        ).fetchone()
    if not dup:
        return ""
    pref_dup = dup["prefijo_proveedor"] or "LT"
    if dup["fecha"] == fecha and dup["linea"] == linea and dup["turno"] == turno:
        return f"La paleta {pref_dup}-{codigo_bull} ya fue escaneada en la fila N° {dup['num_item']} ({dup['hora_desp']})."
    return (
        f"La paleta {pref_dup}-{codigo_bull} ya fue escaneada en {dup['linea']} · {dup['turno']} "
        f"({dup['fecha']}, fila N° {dup['num_item']} · {dup['hora_desp']})."
    )


def make_hoja_id(fecha: str, linea: str, turno: str) -> str:
    return f"{fecha}_{linea}_{turno}"


def _resolve_known_sap(cand: str, catalog: Dict[str, Dict[str, str]]) -> str:
    """Resuelve Material SAP exacto o con tolerancia de 1 dígito OCR contra el catálogo conocido."""
    c = re.sub(r"\D", "", str(cand or ""))
    if not c:
        return ""
    if c in catalog:
        return c
    if len(c) == 8 and c.startswith("500"):
        matches = [k for k in catalog if len(k) == 8 and sum(a != b for a, b in zip(c, k)) == 1]
        if len(matches) == 1:
            return matches[0]
    return c


def parse_bull_barcode(raw_text: str, default_pref: str = "LT") -> Dict[str, str]:
    """
    Extrae datos de etiquetas blancas AMCOR y de otros proveedores al escanear:
    - Ej. 'LTG3228973' / '011563228973' -> prefijo='LT' (Los Teques), codigo_bull='G3228973'
    - Ej. 'VLG2853755' / '011162853755' -> prefijo='VL' (Valencia), codigo_bull='G2853755'
    - Ej. '50039501 F,WT,500ML,2660,21.5 GMINALB,CL,SPARKLING AMCOR 2660 4511PK05 10/12/26 22:09 VLG2853755 GOMEZES'
      -> detecta L4, 500 ml, Sparkling, AMCOR, SAP, Fecha, Hora, Cantidad, Operador y Bull.
    """
    s = _clean_str(raw_text, 600)
    fallback_pref = _normalize_prefix(default_pref, "LT")
    out = {
        "prefijo_proveedor": fallback_pref,
        "codigo_bull": "",
        "fecha_prod": "",
        "hora_prod": "",
        "lote_sap": "",
        "material_sap": "",
        "linea_detectada": "",
        "presentacion_detectada": "",
        "proveedor_detectado": "",
        "proveedor_otro_detectado": "",
        "sabor_detectado": "",
        "cantidad_detectada": "",
        "operador_detectado": "",
        "origen_planta": "",
    }
    if not s:
        return out

    m_sap = _SAP_MATERIAL_RE.search(s)
    rest = s
    if m_sap:
        out["material_sap"] = _resolve_known_sap(m_sap.group(1), SAP_MATERIAL_CATALOG)
        rest = rest.replace(m_sap.group(1), " ", 1)

    # Prioridad 1: Catálogo SAP conocido (evita que un error OCR 600ML->500ML desvíe L2 a L4)
    if out["material_sap"] in SAP_MATERIAL_CATALOG:
        cat = SAP_MATERIAL_CATALOG[out["material_sap"]]
        out["linea_detectada"] = cat["linea"]
        out["presentacion_detectada"] = cat["presentacion"]
        if cat.get("sabor"):
            out["sabor_detectado"] = cat["sabor"]

    # Prioridad 2: Marcadores inequívocos de L2 600 ml (MINALBATR, SERVSOPF, 3040, 29/25) cuando no es Sparkling
    if not out["linea_detectada"] and _L2_600_MARKER_RE.search(s) and not _SPARKLING_RE.search(s):
        out["linea_detectada"] = "L2"
        out["presentacion_detectada"] = "600 ml"

    if not out["linea_detectada"]:
        for rx_pres, ln_code, pres_lbl in _PRES_DETECT_RULES:
            if rx_pres.search(s):
                out["linea_detectada"] = ln_code
                out["presentacion_detectada"] = pres_lbl
                break

    if _SPARKLING_RE.search(s):
        out["sabor_detectado"] = "Sparkling"
        if out["material_sap"] not in SAP_MATERIAL_CATALOG:
            out["linea_detectada"] = "L4"
            if not out["presentacion_detectada"]:
                out["presentacion_detectada"] = "500 ml"

    if _SUPPLIER_AMCOR_RE.search(s):
        out["proveedor_detectado"] = "AMCOR"
    else:
        m_sup_otro = _SUPPLIER_OTRO_RE.search(s)
        if m_sup_otro:
            out["proveedor_detectado"] = "OTRO"
            out["proveedor_otro_detectado"] = m_sup_otro.group(1).upper()

    if out["material_sap"] in SAP_MATERIAL_CATALOG and not out["proveedor_detectado"]:
        out["proveedor_detectado"] = SAP_MATERIAL_CATALOG[out["material_sap"]]["proveedor_envase"]

    m_cant = _CANT_PK_RE.search(s) or _CANT_LBL_RE.search(s)
    if m_cant:
        out["cantidad_detectada"] = m_cant.group(1)
    m_op_lbl = _OP_LBL_RE.search(s)
    if m_op_lbl:
        out["operador_detectado"] = m_op_lbl.group(1).upper()

    m_bull = _BULL_TOKEN_RE.search(rest)
    if m_bull:
        out["prefijo_proveedor"] = m_bull.group(1).upper()
        tail = re.sub(r"[^A-Z0-9]", "", m_bull.group(2).upper())
        out["codigo_bull"] = tail[-8:] if len(tail) > 8 else tail
        if not out["operador_detectado"]:
            after_bull = rest[m_bull.end() :]
            m_op_after = re.match(r"^\s*[:.]?\s*([A-Z]{4,14})\b", after_bull, re.IGNORECASE)
            if m_op_after and m_op_after.group(1).upper() not in ("AMCOR", "VALENCIA", "CARABOBO", "VENEZUELA", "SPARKLING", "MINALBA", "TEQUES", "MIRANDA"):
                out["operador_detectado"] = m_op_after.group(1).upper()
        rest = rest[: m_bull.start()] + " " + rest[m_bull.end() :]
    else:
        m_other = _OTHER_PREFIX_BULL_RE.search(rest)
        if m_other:
            out["prefijo_proveedor"] = m_other.group(1).upper()
            tail = re.sub(r"[^A-Z0-9]", "", m_other.group(2).upper())
            out["codigo_bull"] = tail[-8:] if len(tail) > 8 else tail
            rest = rest[: m_other.start()] + " " + rest[m_other.end() :]
        else:
            m_upper = _AMCOR_UPPER_BAR_RE.search(rest)
            if m_upper:
                planta_code = m_upper.group(1)
                out["prefijo_proveedor"] = "VL" if planta_code == "111" else "LT"
                out["codigo_bull"] = _amcor_mid_bar_bull(m_upper.group(2), m_upper.group(3))
                rest = rest.replace(m_upper.group(0), " ", 1)
            else:
                m_any = _DIGITS_8_RE.findall(rest)
                if m_any:
                    cand = m_any[0].upper()
                    if "VALENCIA" in s.upper():
                        out["prefijo_proveedor"] = "VL"
                    elif "TEQUES" in s.upper():
                        out["prefijo_proveedor"] = "LT"
                    else:
                        out["prefijo_proveedor"] = "LT" if cand[0].isalpha() else ("VL" if fallback_pref == "LT" else fallback_pref)
                    out["codigo_bull"] = cand[-8:]
                else:
                    alnum = re.sub(r"[^A-Z0-9]", "", rest.upper())
                    if len(alnum) >= 6:
                        out["codigo_bull"] = alnum[-8:]

    if out["prefijo_proveedor"] == "VL" or "VALENCIA" in s.upper():
        out["origen_planta"] = "Valencia"
    elif out["prefijo_proveedor"] == "LT" or "TEQUES" in s.upper():
        out["origen_planta"] = "Los Teques"

    m_time = _TIME_HHMM_RE.search(rest)
    if m_time:
        out["hora_prod"] = f"{int(m_time.group(1)):02d}:{m_time.group(2)}"

    m_date = _DATE_PRINT_RE.search(rest)
    if m_date:
        out["fecha_prod"] = m_date.group(1)

    if out["fecha_prod"]:
        out["lote_sap"] = build_lote_sap(out["fecha_prod"], out["proveedor_detectado"] or "AMCOR", out["proveedor_otro_detectado"])

    return out


def _build_sap_catalogo(conn: Any) -> Dict[str, Dict[str, str]]:
    cat: Dict[str, Dict[str, str]] = {k: dict(v) for k, v in SAP_MATERIAL_CATALOG.items()}
    rows = conn.execute(
        """
        SELECT material_sap, linea, presentacion, proveedor_envase, proveedor_otro
        FROM cuaderno_hojas
        WHERE material_sap != ''
        ORDER BY updated_at ASC
        """
    ).fetchall()
    for r in rows:
        sap = _clean_str(r["material_sap"], 30)
        if not sap:
            continue
        cat[sap] = {
            "linea": r["linea"] or "",
            "presentacion": r["presentacion"] or "",
            "proveedor_envase": r["proveedor_envase"] or "AMCOR",
            "proveedor_otro": r["proveedor_otro"] or "",
        }
    return cat


def _cache_tag_photo(reg_id: str, data_url: str) -> str:
    global _tag_photo_cache_bytes
    raw = (data_url or "").strip()
    if not raw or not raw.startswith("data:image/"):
        if reg_id:
            with _tag_photo_lock:
                old = _tag_photo_cache.pop(reg_id, None)
                if old:
                    _tag_photo_cache_bytes = max(0, _tag_photo_cache_bytes - len(old[2]))
        return ""
    ver = hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12]
    with _tag_photo_lock:
        ex = _tag_photo_cache.get(reg_id)
        if ex and ex[0] == ver:
            return ver
    m = _FOTO_RX.match(raw)
    if not m:
        return ""
    mime = "image/jpeg" if m.group(1).lower() == "image/jpg" else m.group(1).lower()
    try:
        img_bytes = base64.b64decode(m.group(2), validate=True)
    except Exception:
        return ""
    if not img_bytes:
        return ""
    etag = f'"bullfoto-{reg_id}-{ver}"'
    with _tag_photo_lock:
        prev = _tag_photo_cache.pop(reg_id, None)
        if prev:
            _tag_photo_cache_bytes = max(0, _tag_photo_cache_bytes - len(prev[2]))
        while _tag_photo_cache and (len(_tag_photo_cache) >= 256 or _tag_photo_cache_bytes + len(img_bytes) > _TAG_PHOTO_CACHE_MAX_BYTES):
            evicted = _tag_photo_cache.pop(next(iter(_tag_photo_cache)), None)
            if evicted:
                _tag_photo_cache_bytes = max(0, _tag_photo_cache_bytes - len(evicted[2]))
        _tag_photo_cache[reg_id] = (ver, mime, img_bytes, etag)
        _tag_photo_cache_bytes += len(img_bytes)
    return ver


def resolve_pizarra_link(conn: Any, linea: str, grupo_pref: str = "") -> Dict[str, Any]:
    """
    Obtiene en tiempo real desde la Pizarra quién está en el cargo vinculado al Cuaderno:
    - En L1 y L2: Pela paletas (compartido en slot 0 de L1/L2).
    - En L3 y L4: Despaletizador (slots 0 y 1).
    También obtiene el Relevo del grupo activo.
    """
    op_cols = conn.table_columns("operadores") if hasattr(conn, "table_columns") else set()
    has_lineas_cargo = "lineas_cargo" in op_cols
    if has_lineas_cargo:
        rows = conn.execute(
            """
            SELECT id, nombre, columna, puesto, grupo, estado, cambio_grupo, posicion, lineas_cargo
            FROM operadores
            WHERE columna IN ('L1', 'L2', 'L3', 'L4', 'RELEVO', 'SUPERVISION')
              AND estado NOT IN ('vacaciones', 'ausente', 'licencia')
            ORDER BY posicion ASC, nombre ASC
            """
        ).fetchall()
    else:
        rows = conn.execute(
            """
            SELECT id, nombre, columna, puesto, grupo, estado, cambio_grupo, posicion
            FROM operadores
            WHERE columna IN ('L1', 'L2', 'L3', 'L4', 'RELEVO', 'SUPERVISION')
              AND estado NOT IN ('vacaciones', 'ausente', 'licencia')
            ORDER BY posicion ASC, nombre ASC
            """
        ).fetchall()

    uses_pela_paletas = linea in ("L1", "L2")
    puesto_vinculado = "Pela paletas" if uses_pela_paletas else "Despaletizador"
    desp_slots = {
        "L1": {1},
        "L2": {1},
        "L3": {0, 1},
        "L4": {0, 1},
    }.get(linea, {0, 1})

    def _is_pela_paletas_row(r: Any) -> bool:
        if r["columna"] not in ("L1", "L2"):
            return False
        pos = int(r["posicion"] or 0)
        p_low = (r["puesto"] or "").lower()
        return (r["columna"] == "L1" and pos == 0) or (pos == 0 and r["columna"] == "L2") or ("pela paleta" in p_low) or ("preparador" in p_low)

    grupos_set: Set[str] = {"Grupo A", "Grupo B"}
    por_grupo_desp: Dict[str, List[str]] = {}
    for r in rows:
        eg = _effective_group(r)
        if eg:
            grupos_set.add(eg)
        if uses_pela_paletas:
            if _is_pela_paletas_row(r):
                por_grupo_desp.setdefault(eg or "General", []).append(r["nombre"])
        elif r["columna"] == linea:
            pos = int(r["posicion"] or 0)
            p_low = (r["puesto"] or "").lower()
            if pos in desp_slots or "despaletiz" in p_low:
                por_grupo_desp.setdefault(eg or "General", []).append(r["nombre"])

    target_group = _clean_str(grupo_pref, 40)
    if not target_group:
        for cand_g in ("Grupo A", "Grupo B", "Grupo C"):
            if por_grupo_desp.get(cand_g):
                target_group = cand_g
                break
        if not target_group and por_grupo_desp:
            first_g = next(iter(por_grupo_desp.keys()))
            target_group = "" if first_g == "General" else first_g

    def _matches_grp(r: Any) -> bool:
        if not target_group:
            return True
        eg = _effective_group(r)
        return (not eg) or eg == target_group

    despaletizadores: List[Dict[str, Any]] = []
    pela_paletas: List[Dict[str, Any]] = []
    relevos: List[Dict[str, Any]] = []
    supervision_all: List[Dict[str, Any]] = []

    for r in rows:
        if not _matches_grp(r):
            continue
        col = r["columna"]
        pos = int(r["posicion"] or 0)
        eg = _effective_group(r)
        lc_raw = (r["lineas_cargo"] if has_lineas_cargo and "lineas_cargo" in r.keys() else "") or ""
        item = {
            "id": r["id"],
            "nombre": r["nombre"],
            "puesto": r["puesto"] or "",
            "grupo": eg,
            "posicion": pos,
            "lineas_cargo": lc_raw,
        }
        if uses_pela_paletas and _is_pela_paletas_row(r):
            pela_paletas.append(item)
        elif col == linea:
            p_low = (r["puesto"] or "").lower()
            if pos in desp_slots or "despaletiz" in p_low:
                despaletizadores.append(item)
        elif col == "RELEVO":
            relevos.append(item)
        elif col == "SUPERVISION":
            supervision_all.append(item)

    def _sup_matches_linea(it: Dict[str, Any]) -> bool:
        tokens = [t.strip().upper() for t in str(it.get("lineas_cargo") or "").split(",") if t.strip()]
        return (linea in tokens) or ("TODAS" in tokens)

    def _sup_is_fac_or_sup(it: Dict[str, Any]) -> bool:
        pl = str(it.get("puesto") or "").lower()
        return ("facilitador" in pl) or ("supervisor" in pl)

    facilitadores = (
        [x for x in supervision_all if _sup_matches_linea(x) and _sup_is_fac_or_sup(x)]
        or [x for x in supervision_all if _sup_matches_linea(x)]
        or [x for x in supervision_all if _sup_is_fac_or_sup(x)]
        or supervision_all
    )

    sugerido_op = ""
    sugerido_rol = ""
    if uses_pela_paletas:
        if pela_paletas:
            sugerido_op = " / ".join(p["nombre"] for p in pela_paletas[:2])
            sugerido_rol = "Pela paletas"
    elif despaletizadores:
        sugerido_op = " / ".join(d["nombre"] for d in despaletizadores[:2])
        sugerido_rol = "Despaletizador"

    sugerido_relevo = relevos[0]["nombre"] if relevos else ""
    sugerido_facilitador = " / ".join(f["nombre"] for f in facilitadores[:2]) if facilitadores else ""

    return {
        "linea": linea,
        "grupo_activo": target_group or "Grupo A",
        "grupos_disponibles": sorted(grupos_set),
        "despaletizador_por_grupo": {k: " / ".join(v[:2]) for k, v in por_grupo_desp.items() if v},
        "operador_sugerido": sugerido_op,
        "puesto_sugerido": sugerido_rol,
        "puesto_vinculado": puesto_vinculado,
        "relevo_sugerido": sugerido_relevo,
        "facilitador_sugerido": sugerido_facilitador,
        "despaletizadores": despaletizadores,
        "pela_paletas": pela_paletas,
        "relevos": relevos,
        "facilitadores": facilitadores,
    }


def _ensure_or_load_hoja(
    conn: Any,
    fecha: str,
    linea: str,
    turno: str,
    actor: str = "Sistema",
    create_if_missing: bool = True,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    hoja_id = make_hoja_id(fecha, linea, turno)
    row = conn.execute("SELECT * FROM cuaderno_hojas WHERE id = ?", (hoja_id,)).fetchone()
    rotacion_sem = get_weekly_group_shift_schedule(fecha)
    grupo_por_turno = rotacion_sem.get(turno) or ""
    pizarra_info = resolve_pizarra_link(conn, linea, (row["grupo"] if row else "") or grupo_por_turno)

    if not row:
        cfg = LINEA_DEFAULTS.get(linea, LINEA_DEFAULTS["L1"])
        now_s = _now_iso()
        grupo_ini = grupo_por_turno or pizarra_info["grupo_activo"] or "Grupo A"
        op_ini = pizarra_info["operador_sugerido"] or ""
        rel_ini = pizarra_info["relevo_sugerido"] or ""
        fac_ini = ""
        if not create_if_missing:
            virtual_hoja = {
                "id": hoja_id,
                "fecha": fecha,
                "linea": linea,
                "turno": turno,
                "grupo": grupo_ini,
                "codigo_linea": cfg["codigo"],
                "operador": op_ini,
                "operador_auto": 1,
                "relevo": rel_ini,
                "proveedor_envase": "AMCOR",
                "proveedor_otro": "",
                "presentacion": cfg["default_pres"],
                "sabor": "",
                "material_sap": "",
                "analista_calidad": "",
                "facilitador": fac_ini,
                "firma_facilitador_por": "",
                "firma_facilitador_en": "",
                "firma_facilitador_hash": "",
                "firma_facilitador_img": "",
                "firma_facilitador_invalida": 0,
                "firma_analista_por": "",
                "firma_analista_en": "",
                "firma_analista_hash": "",
                "firma_analista_img": "",
                "firma_analista_invalida": 0,
                "updated_at": "",
                "updated_by": "",
            }
            return virtual_hoja, pizarra_info
        conn.execute(
            """
            INSERT INTO cuaderno_hojas (
                id, fecha, linea, turno, grupo, codigo_linea, operador, operador_auto, relevo,
                proveedor_envase, proveedor_otro, presentacion, sabor, material_sap,
                analista_calidad, facilitador, updated_at, updated_by
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?, 'AMCOR', '', ?, '', '', '', ?, ?, ?)
            ON CONFLICT (id) DO NOTHING
            """,
            (
                hoja_id,
                fecha,
                linea,
                turno,
                grupo_ini,
                cfg["codigo"],
                op_ini,
                rel_ini,
                cfg["default_pres"],
                fac_ini,
                now_s,
                actor,
            ),
        )
        row = conn.execute("SELECT * FROM cuaderno_hojas WHERE id = ?", (hoja_id,)).fetchone()
    else:
        is_auto = int(row["operador_auto"] if "operador_auto" in row.keys() and row["operador_auto"] is not None else 1) == 1
        # Si es hoja del día y está casada automáticamente (operador_auto=1), reflejar Operador actual de la Pizarra (sin pisar la firma/nombre de Producción)
        if fecha == _today_ymd() and is_auto:
            live_op = pizarra_info["operador_sugerido"]
            new_grp = row["grupo"] or pizarra_info["grupo_activo"] or "Grupo A"
            if live_op != (row["operador"] or "") or new_grp != (row["grupo"] or ""):
                if create_if_missing:
                    conn.execute(
                        """
                        UPDATE cuaderno_hojas
                        SET operador = ?, grupo = ?, updated_at = ?
                        WHERE id = ?
                        """,
                        (live_op, new_grp, _now_iso(), hoja_id),
                    )
                    row = conn.execute("SELECT * FROM cuaderno_hojas WHERE id = ?", (hoja_id,)).fetchone()
                else:
                    d_row = dict(row)
                    d_row["operador"] = live_op
                    d_row["grupo"] = new_grp
                    return d_row, pizarra_info

    return dict(row), pizarra_info


def sync_cuaderno_with_pizarra(db_lock: threading.RLock, broadcast_fn: Callable[[str, Dict[str, Any]], None]) -> None:
    """
    Se invoca cada vez que cambia la Pizarra de Envasado (Grupo A / Grupo B).
    Actualiza automáticamente el Despaletizador en las hojas activas de hoy (operador_auto = 1)
    y difunde por SSE al instante a teléfonos y PCs conectados.
    """
    today = _today_ymd()
    updated_payloads: List[Dict[str, Any]] = []
    try:
        with db_lock:
            with get_db() as conn:
                hojas_hoy = conn.execute(
                    "SELECT id, fecha, linea, turno, grupo, operador, operador_auto, facilitador FROM cuaderno_hojas WHERE fecha = ?",
                    (today,),
                ).fetchall()
                for h in hojas_hoy:
                    auto_flag = int(h["operador_auto"] if h["operador_auto"] is not None else 1)
                    if auto_flag != 1:
                        continue
                    piz = resolve_pizarra_link(conn, h["linea"], h["grupo"] or "")
                    nuevo_op = piz["operador_sugerido"]
                    nuevo_grp = h["grupo"] or piz["grupo_activo"] or "Grupo A"
                    if nuevo_op != (h["operador"] or "") or nuevo_grp != (h["grupo"] or ""):
                        conn.execute(
                            "UPDATE cuaderno_hojas SET operador = ?, grupo = ?, updated_at = ? WHERE id = ?",
                            (nuevo_op, nuevo_grp, _now_iso(), h["id"]),
                        )
                        updated_payloads.append(build_cuaderno_payload(conn, h["fecha"], h["linea"], h["turno"], "Pizarra"))
        for p in updated_payloads:
            invalidate_cuaderno_cache()
            broadcast_fn(
                "cuaderno_actualizado",
                {
                    "hoja": p["hoja"],
                    "registros": p["registros"],
                    "pizarra": p["pizarra"],
                    "resumen": p["resumen"],
                    "server_time": p["server_time"],
                    "hora_planta": p["hora_planta"],
                },
            )
    except Exception:
        pass


def _reindex_hoja_items(conn: Any, hoja_id: str) -> None:
    rows = conn.execute(
        "SELECT id, num_item FROM cuaderno_registros WHERE hoja_id = ? ORDER BY num_item ASC, created_at ASC, id ASC",
        (hoja_id,),
    ).fetchall()
    updates = [(idx + 1, r["id"]) for idx, r in enumerate(rows) if int(r["num_item"] or 0) != idx + 1]
    if updates:
        conn.executemany("UPDATE cuaderno_registros SET num_item = ? WHERE id = ?", updates)


def build_cuaderno_payload(
    conn: Any,
    fecha: str,
    linea: str,
    turno: str,
    actor: str = "Sistema",
    create_if_missing: bool = False,
) -> Dict[str, Any]:
    hoja, pizarra_info = _ensure_or_load_hoja(conn, fecha, linea, turno, actor, create_if_missing=create_if_missing)
    reg_rows = conn.execute(
        """
        SELECT id, hoja_id, num_item, lote_sap, hora_desp, prefijo_proveedor, codigo_bull,
               fecha_prod, hora_prod, observacion, raw_barcode, foto_etiqueta, foto_etiqueta_thumb,
               cantidad, operador_proveedor, material_sap, created_at, created_by
        FROM cuaderno_registros
        WHERE hoja_id = ?
        ORDER BY num_item ASC, created_at ASC
        """,
        (hoja["id"],),
    ).fetchall()

    registros: List[Dict[str, Any]] = []
    lotes_vistos: Set[str] = set()
    for r in reg_rows:
        raw_foto = (r["foto_etiqueta"] or "").strip()
        raw_thumb = (r["foto_etiqueta_thumb"] or "").strip() if "foto_etiqueta_thumb" in r.keys() else ""
        foto_url_out = ""
        foto_thumb_out = ""
        foto_kb = 0.0
        if raw_foto.startswith("https://"):
            foto_url_out = raw_foto
            foto_thumb_out = raw_thumb if raw_thumb.startswith("https://") else raw_foto
        elif raw_foto.startswith("local://cuaderno/"):
            ver = hashlib.sha1(raw_foto.encode("utf-8")).hexdigest()[:12]
            foto_url_out = f"/api/cuaderno/registros/{r['id']}/foto?v={ver}"
            foto_thumb_out = (
                f"/api/cuaderno/registros/{r['id']}/foto?size=thumb&v={ver}"
                if raw_thumb.startswith("local://cuaderno/")
                else foto_url_out
            )
            local_bytes = read_local_cuaderno_photo(raw_foto)
            if local_bytes:
                foto_kb = round(len(local_bytes) / 1024.0, 1)
        elif raw_foto.startswith("data:image/"):
            ver = _cache_tag_photo(r["id"], raw_foto)
            if ver:
                foto_url_out = f"/api/cuaderno/registros/{r['id']}/foto?v={ver}"
                foto_thumb_out = foto_url_out
                with _tag_photo_lock:
                    c_hit = _tag_photo_cache.get(r["id"])
                    if c_hit:
                        foto_kb = round(len(c_hit[2]) / 1024.0, 1)
        if r["lote_sap"]:
            lotes_vistos.add(r["lote_sap"])
        registros.append(
            {
                "id": r["id"],
                "hoja_id": r["hoja_id"],
                "num_item": int(r["num_item"] or 1),
                "lote_sap": r["lote_sap"] or "",
                "hora_desp": r["hora_desp"] or "",
                "prefijo_proveedor": r["prefijo_proveedor"] or "LT",
                "codigo_bull": r["codigo_bull"] or "",
                "fecha_prod": r["fecha_prod"] or "",
                "hora_prod": r["hora_prod"] or "",
                "observacion": r["observacion"] or "",
                "raw_barcode": r["raw_barcode"] or "",
                "cantidad": r["cantidad"] or "",
                "operador_proveedor": r["operador_proveedor"] or "",
                "material_sap": r["material_sap"] or "",
                "tiene_foto": bool(foto_url_out),
                "foto_url": foto_url_out,
                "foto_thumb_url": foto_thumb_out,
                "foto_kb": foto_kb,
                "created_at": r["created_at"] or "",
                "created_by": r["created_by"] or "",
            }
        )

    resumen_dia_rows = conn.execute(
        """
        SELECT h.linea, h.turno, h.operador, COUNT(r.id) AS total_paletas
        FROM cuaderno_hojas h
        LEFT JOIN cuaderno_registros r ON r.hoja_id = h.id
        WHERE h.fecha = ?
        GROUP BY h.linea, h.turno, h.operador
        ORDER BY h.linea ASC, h.turno ASC
        """,
        (fecha,),
    ).fetchall()

    resumen_lineas: Dict[str, int] = {ln: 0 for ln in LINEAS_CUADERNO}
    hojas_dia: List[Dict[str, Any]] = []
    for rr in resumen_dia_rows:
        cnt = int(rr["total_paletas"] or 0)
        if rr["turno"] == turno and rr["linea"] in resumen_lineas:
            resumen_lineas[rr["linea"]] = cnt
        hojas_dia.append(
            {
                "linea": rr["linea"],
                "turno": rr["turno"],
                "operador": rr["operador"] or "",
                "total_paletas": cnt,
            }
        )

    ultimo_lote = registros[-1]["lote_sap"] if registros else ""
    ultima_hora = registros[-1]["hora_desp"] if registros else ""

    today_now = _today_ymd()
    turno_now = _infer_current_turno()
    return {
        "hoja": hoja,
        "registros": registros,
        "pizarra": pizarra_info,
        "resumen": {
            "total_paletas": len(registros),
            "total_lotes_sap": len(lotes_vistos),
            "ultimo_lote_sap": ultimo_lote,
            "ultima_hora_desp": ultima_hora,
            "por_linea_turno": resumen_lineas,
            "hojas_dia": hojas_dia,
        },
        "catalogo_lineas": LINEA_DEFAULTS,
        "sap_catalogo": _build_sap_catalogo(conn),
        "supervisores_firmas": _list_supervisores_con_firmas(conn, include_png=False),
        "pendientes_firma_dia": _get_pendientes_firma_dia(conn, fecha),
        "pendientes_firma_hoy": _get_pendientes_firma_dia(conn, today_now),
        "rotacion_turnos": get_weekly_group_shift_schedule(fecha),
        "server_time": _now_iso(),
        "hora_planta": plant_now().strftime("%H:%M:%S"),
        "today": today_now,
        "turno_actual": turno_now,
        "turno_abierto": bool(fecha == today_now and turno == turno_now),
    }


def _format_dmy_short(ymd: str) -> str:
    try:
        dt = datetime.strptime(ymd, "%Y-%m-%d")
        return dt.strftime("%d/%m/%y")
    except ValueError:
        return ymd


_OFFICIAL_TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "fo003_base_oficial.xlsx")
_XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
_A16_NS = "http://schemas.microsoft.com/office/drawing/2014/main"

ET.register_namespace("xdr", _XDR_NS)
ET.register_namespace("a", _A_NS)
ET.register_namespace("r", _R_NS)
ET.register_namespace("a14", _A14_NS)
ET.register_namespace("a16", _A16_NS)


def _load_official_drawing_assets() -> Tuple[bytes, bytes, Dict[str, bytes]]:
    with zipfile.ZipFile(_OFFICIAL_TEMPLATE_PATH, "r") as zf:
        d_xml = zf.read("xl/drawings/drawing1.xml")
        d_rels = zf.read("xl/drawings/_rels/drawing1.xml.rels")
        media = {
            name: zf.read(name)
            for name in zf.namelist()
            if name.startswith("xl/media/")
        }
    return d_xml, d_rels, media


def _set_shape_check_mark(anchor_el: ET.Element, checked: bool) -> None:
    sp = anchor_el.find(f"{{{_XDR_NS}}}sp")
    if sp is None:
        return
    tx_body = sp.find(f"{{{_XDR_NS}}}txBody")
    if tx_body is None:
        return
    body_pr = tx_body.find(f"{{{_A_NS}}}bodyPr")
    if body_pr is not None:
        body_pr.set("anchor", "ctr")
        body_pr.set("lIns", "0")
        body_pr.set("rIns", "0")
        body_pr.set("tIns", "0")
        body_pr.set("bIns", "0")
    p = tx_body.find(f"{{{_A_NS}}}p")
    if p is None:
        p = ET.SubElement(tx_body, f"{{{_A_NS}}}p")
    for child in list(p):
        p.remove(child)
    p_pr = ET.SubElement(p, f"{{{_A_NS}}}pPr")
    p_pr.set("algn", "ctr")
    if checked:
        r = ET.SubElement(p, f"{{{_A_NS}}}r")
        r_pr = ET.SubElement(r, f"{{{_A_NS}}}rPr")
        r_pr.set("lang", "es-VE")
        r_pr.set("sz", "900")
        r_pr.set("b", "1")
        fill = ET.SubElement(r_pr, f"{{{_A_NS}}}solidFill")
        clr = ET.SubElement(fill, f"{{{_A_NS}}}srgbClr")
        clr.set("val", "0F172A")
        t = ET.SubElement(r, f"{{{_A_NS}}}t")
        t.text = "✓"
    end_pr = ET.SubElement(p, f"{{{_A_NS}}}endParaRPr")
    end_pr.set("lang", "es-VE")
    end_pr.set("sz", "900")


_REMOVED_DRAWING_NAMES = frozenset({
    "Rectángulo redondeado 55",
    "Rectángulo redondeado 56",
    "Rectángulo redondeado 24",  # Checkbox de PROVEEDOR AMCOR (eliminado)
    "Rectángulo redondeado 26",  # Checkbox T2 (solo se deja la casilla del turno actual)
    "Rectángulo redondeado 27",  # Checkbox T3 (solo se deja la casilla del turno actual)
    "Imagen 8",                  # Imagen guía de etiqueta (eliminada)
    "Imagen 3",                  # Logo/cinta inferior junto a firmas (eliminado; queda solo el logo superior)
    "Imagen 23",                 # Logo inferior derecho (eliminado)
    "Imagen 43",                 # Logo inferior derecho duplicado (eliminado)
    "Conector recto de flecha 12",
    "Conector recto de flecha 13",
    "Conector recto de flecha 28",
    "Conector recto de flecha 29",
    "Conector recto 30",
    "Conector recto 35",
    "Conector recto de flecha 36",
    "Conector recto de flecha 37",
})


def _customize_drawing_xml(base_drawing_xml: bytes, meta: Dict[str, Any]) -> bytes:
    root = ET.fromstring(base_drawing_xml)
    turno = str(meta.get("turno") or "T1").upper()
    pres_idx = int(meta.get("pres_idx") if meta.get("pres_idx") is not None else -1)
    pres_count = int(meta.get("pres_count") or 1)
    extra_rows = int(meta.get("extra_rows") or 0)

    to_remove: List[ET.Element] = []
    for anc in list(root):
        nv = anc.find(f".//{{{_XDR_NS}}}cNvPr")
        name = nv.attrib.get("name", "") if nv is not None else ""
        if name in _REMOVED_DRAWING_NAMES:
            to_remove.append(anc)
            continue
        if name == "Rectángulo redondeado 15" and pres_count < 2:
            to_remove.append(anc)
            continue
        if name == "Rectángulo redondeado 25":
            _set_shape_check_mark(anc, True)
        elif name == "Rectángulo redondeado 14":
            _set_shape_check_mark(anc, pres_idx == 0)
        elif name == "Rectángulo redondeado 15":
            _set_shape_check_mark(anc, pres_idx == 1)

    for anc in to_remove:
        root.remove(anc)

    # Anclar firmas digitales PNG vigentes directamente sobre las líneas de Analista y Facilitador
    signatures = meta.get("signatures") or []
    for sig_idx, sig in enumerate(signatures, start=1):
        rid = str(sig.get("rid") or f"rIdSig{sig_idx}")
        col_from = int(sig.get("col_from", 11))
        col_to = int(sig.get("col_to", 16))
        row_idx = int(sig.get("row_idx", 56))
        label_name = f"Firma_{sig.get('tipo', 'digital')}_{sig_idx}"

        anc = ET.SubElement(root, f"{{{_XDR_NS}}}twoCellAnchor")
        anc.set("editAs", "oneCell")

        frm = ET.SubElement(anc, f"{{{_XDR_NS}}}from")
        ET.SubElement(frm, f"{{{_XDR_NS}}}col").text = str(col_from)
        ET.SubElement(frm, f"{{{_XDR_NS}}}colOff").text = "38100"
        ET.SubElement(frm, f"{{{_XDR_NS}}}row").text = str(row_idx)
        ET.SubElement(frm, f"{{{_XDR_NS}}}rowOff").text = "12700"

        to_el = ET.SubElement(anc, f"{{{_XDR_NS}}}to")
        ET.SubElement(to_el, f"{{{_XDR_NS}}}col").text = str(col_to)
        ET.SubElement(to_el, f"{{{_XDR_NS}}}colOff").text = "0"
        ET.SubElement(to_el, f"{{{_XDR_NS}}}row").text = str(row_idx)
        ET.SubElement(to_el, f"{{{_XDR_NS}}}rowOff").text = "292100"

        pic = ET.SubElement(anc, f"{{{_XDR_NS}}}pic")
        nv_pic = ET.SubElement(pic, f"{{{_XDR_NS}}}nvPicPr")
        c_nv = ET.SubElement(nv_pic, f"{{{_XDR_NS}}}cNvPr")
        c_nv.set("id", str(9100 + sig_idx))
        c_nv.set("name", label_name)
        c_nv_pic = ET.SubElement(nv_pic, f"{{{_XDR_NS}}}cNvPicPr")
        locks = ET.SubElement(c_nv_pic, f"{{{_A_NS}}}picLocks")
        locks.set("noChangeAspect", "1")

        blip_fill = ET.SubElement(pic, f"{{{_XDR_NS}}}blipFill")
        blip = ET.SubElement(blip_fill, f"{{{_A_NS}}}blip")
        blip.set(f"{{{_R_NS}}}embed", rid)
        stretch = ET.SubElement(blip_fill, f"{{{_A_NS}}}stretch")
        ET.SubElement(stretch, f"{{{_A_NS}}}fillRect")

        sp_pr = ET.SubElement(pic, f"{{{_XDR_NS}}}spPr")
        prst = ET.SubElement(sp_pr, f"{{{_A_NS}}}prstGeom")
        prst.set("prst", "rect")
        ET.SubElement(prst, f"{{{_A_NS}}}avLst")

        ET.SubElement(anc, f"{{{_XDR_NS}}}clientData")

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _inject_official_drawings(raw_xlsx_bytes: bytes, sheet_metas: List[Dict[str, Any]]) -> bytes:
    base_drawing_xml, base_drawing_rels, base_media = _load_official_drawing_assets()
    in_zf = zipfile.ZipFile(io.BytesIO(raw_xlsx_bytes), "r")
    out_buf = io.BytesIO()
    num_sheets = len(sheet_metas)

    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as out_zf:
        for item in in_zf.infolist():
            fn = item.filename
            if fn.startswith("xl/media/") or fn.startswith("xl/drawings/") or fn.startswith("xl/worksheets/_rels/"):
                continue
            data = in_zf.read(fn)
            if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
                s_txt = data.decode("utf-8")
                if 'xmlns:r=' not in s_txt.split(">", 1)[0]:
                    s_txt = s_txt.replace(
                        "<worksheet ",
                        '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
                        1,
                    )
                s_txt = re.sub(r"<drawing\b[^>]*/>", "", s_txt)
                drawing_tag = '<drawing r:id="rIdDrawing1"/>'
                m_tail = re.search(r"<(?:legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b", s_txt)
                if m_tail:
                    s_txt = s_txt[: m_tail.start()] + drawing_tag + s_txt[m_tail.start() :]
                else:
                    s_txt = s_txt.replace("</worksheet>", f"{drawing_tag}</worksheet>")
                data = s_txt.encode("utf-8")
            elif fn == "[Content_Types].xml":
                ct = data.decode("utf-8")
                ct = re.sub(r'<Override\s+PartName="/xl/drawings/drawing\d+\.xml"[^>]*/>', "", ct)
                if 'Extension="jpeg"' not in ct:
                    ct = ct.replace("</Types>", '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>')
                if 'Extension="png"' not in ct:
                    ct = ct.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>')
                overrides = "".join(
                    f'<Override PartName="/xl/drawings/drawing{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
                    for i in range(1, num_sheets + 1)
                )
                ct = ct.replace("</Types>", f"{overrides}</Types>")
                data = ct.encode("utf-8")
            out_zf.writestr(fn, data)

        for media_name, media_bytes in base_media.items():
            out_zf.writestr(media_name, media_bytes)

        for idx, meta in enumerate(sheet_metas, start=1):
            custom_drawing = _customize_drawing_xml(base_drawing_xml, meta)
            out_zf.writestr(f"xl/drawings/drawing{idx}.xml", custom_drawing)

            d_rels_txt = base_drawing_rels.decode("utf-8")
            for sig in (meta.get("signatures") or []):
                png_bytes = sig.get("png_bytes") or b""
                rid = str(sig.get("rid") or "")
                tipo = str(sig.get("tipo") or "sig")
                if not png_bytes or not rid:
                    continue
                media_rel = f"sig_s{idx}_{tipo}.png"
                out_zf.writestr(f"xl/media/{media_rel}", png_bytes)
                rel_tag = (
                    f'<Relationship Id="{rid}" '
                    f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                    f'Target="../media/{media_rel}"/>'
                )
                d_rels_txt = d_rels_txt.replace("</Relationships>", f"{rel_tag}</Relationships>")
            out_zf.writestr(f"xl/drawings/_rels/drawing{idx}.xml.rels", d_rels_txt.encode("utf-8"))

            orig_rels_path = f"xl/worksheets/_rels/sheet{idx}.xml.rels"
            if orig_rels_path in in_zf.namelist():
                rels_txt = in_zf.read(orig_rels_path).decode("utf-8")
                rels_txt = re.sub(r'<Relationship[^>]*relationships/drawing[^>]*/>', "", rels_txt)
                rels_txt = rels_txt.replace(
                    "</Relationships>",
                    f'<Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{idx}.xml"/></Relationships>',
                )
            else:
                rels_txt = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{idx}.xml"/>'
                    "</Relationships>"
                )
            out_zf.writestr(orig_rels_path, rels_txt.encode("utf-8"))

    in_zf.close()
    return out_buf.getvalue()


def _copy_row_style(ws: Any, src_row: int, dst_row: int, max_col: int = 48) -> None:
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height or 13.5
    for c in range(1, max_col + 1):
        sc = ws.cell(src_row, c)
        dc = ws.cell(dst_row, c)
        if sc.has_style:
            dc.font = copy(sc.font)
            dc.border = copy(sc.border)
            dc.fill = copy(sc.fill)
            dc.number_format = sc.number_format
            dc.alignment = copy(sc.alignment)


def _ensure_merged_range(ws: Any, cell_range: str) -> None:
    from openpyxl.utils import range_boundaries

    min_c, min_r, max_c, max_r = range_boundaries(cell_range)
    existing_exact = False
    to_unmerge: List[str] = []
    for rng in list(ws.merged_cells.ranges):
        if (rng.min_col, rng.min_row, rng.max_col, rng.max_row) == (min_c, min_r, max_c, max_r):
            existing_exact = True
            continue
        if not (rng.max_col < min_c or rng.min_col > max_c or rng.max_row < min_r or rng.min_row > max_r):
            to_unmerge.append(str(rng))
    for old_rng in to_unmerge:
        ws.unmerge_cells(old_rng)
    if not existing_exact:
        ws.merge_cells(cell_range)


def _apply_box_border(ws: Any, min_r: int, min_c: int, max_r: int, max_c: int, side: Side) -> None:
    """Aplica borde exterior limpio a un bloque fusionado sin divisiones internas."""
    for r in range(min_r, max_r + 1):
        for c in range(min_c, max_c + 1):
            ws.cell(r, c).border = Border(
                left=side if c == min_c else None,
                right=side if c == max_c else None,
                top=side if r == min_r else None,
                bottom=side if r == max_r else None,
            )


def _populate_fo003_worksheet(ws: Any, hoja: Dict[str, Any], registros: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Rellena la plantilla oficial FO003-RP06-PRO con anchos calibrados para impresión nítida y Lote de Proveedor unificado."""
    from openpyxl.utils import get_column_letter

    cfg = LINEA_DEFAULTS.get(hoja["linea"], LINEA_DEFAULTS["L1"])
    f_val = Font(name="Calibri", size=11, bold=False, color="0F172A")
    f_lbl = Font(name="Calibri", size=11, bold=True, color="0F172A")
    f_hdr = Font(name="Calibri", size=9.5, bold=True, color="0F172A")
    f_data = Font(name="Calibri", size=10, bold=False, color="0F172A")
    f_mono = Font(name="Calibri", size=10.5, bold=True, color="0F172A")
    s_thin = Side(border_style="thin", color="0F172A")
    b_bottom = Border(bottom=s_thin)
    fill_hdr = PatternFill(fill_type="solid", start_color="F1F5F9", end_color="F1F5F9")
    fill_none = PatternFill(fill_type=None)

    # Calibrar anchos de columnas A..AV para que TODOS los títulos y campos quepan sin cortarse al abrir o imprimir
    col_widths: Dict[int, float] = {}
    for c_i in range(1, 3):        # A..B: N° (~4.8)
        col_widths[c_i] = 2.4
    for c_i in range(3, 8):        # C..G: LOTE SAP (~12.5)
        col_widths[c_i] = 2.5
    for c_i in range(8, 13):       # H..L: HORA DESPALETIZADO (~16.0 -> DESPALETIZADO en 1 línea)
        col_widths[c_i] = 3.2
    for c_i in range(13, 23):      # M..V: LOTE DE PROVEEDOR (~22.0)
        col_widths[c_i] = 2.2
    for c_i in range(23, 29):      # W..AB: FECHA PRODUCCIÓN (~14.4)
        col_widths[c_i] = 2.4
    for c_i in range(29, 33):      # AC..AF: HORA PRODUCCIÓN (~13.6 -> PRODUCCIÓN en 1 línea)
        col_widths[c_i] = 3.4
    for c_i in range(33, 49):      # AG..AV: OBSERVACIÓN hasta el borde derecho (~38.0)
        col_widths[c_i] = 2.4
    col_widths[44] = 3.2           # AR: mantener proporción del bloque derecho superior
    for c_i, w_val in col_widths.items():
        ws.column_dimensions[get_column_letter(c_i)].width = w_val

    # Encabezado: Fecha (ampliado a A7:M7 para que jamás se corte), Operador (F9:Q9), Relevo (W9:AL9)
    for rng in [str(m) for m in ws.merged_cells.ranges if m.min_row == 7 and m.max_row == 7 and m.max_col <= 15]:
        ws.unmerge_cells(rng)
    for c_idx in range(1, 16):
        ws.cell(7, c_idx).value = None
    _ensure_merged_range(ws, "A7:M7")
    ws["A7"] = f"FECHA:   {_format_dmy_short(hoja['fecha'])}"
    ws["A7"].font = f_lbl
    ws["A7"].alignment = Alignment(horizontal="left", vertical="center")

    for rng in [str(m) for m in ws.merged_cells.ranges if m.min_row == 9 and m.max_row == 9 and m.max_col <= 38]:
        ws.unmerge_cells(rng)
    for c_idx in range(1, 39):
        c9 = ws.cell(9, c_idx)
        c9.value = None
        c9.border = Border()
    ws.row_dimensions[9].height = 18.0

    _ensure_merged_range(ws, "A9:E9")
    ws["A9"] = "OPERADOR:"
    ws["A9"].font = f_lbl
    ws["A9"].alignment = Alignment(horizontal="left", vertical="center")

    _ensure_merged_range(ws, "F9:Q9")
    op_txt = _excel_safe_text(hoja.get("operador") or "")
    ws["F9"] = op_txt if op_txt else _VOID_BLANK
    ws["F9"].font = f_val if op_txt else Font(name="Calibri", size=9.5, bold=True, color="64748B")
    ws["F9"].alignment = Alignment(horizontal="left" if op_txt else "center", vertical="center", shrink_to_fit=True)
    for c_idx in range(6, 18):
        ws.cell(9, c_idx).border = b_bottom

    _ensure_merged_range(ws, "S9:V9")
    ws["S9"] = "RELEVO:"
    ws["S9"].font = f_lbl
    ws["S9"].alignment = Alignment(horizontal="right", vertical="center")

    _ensure_merged_range(ws, "W9:AL9")
    rel_txt = _excel_safe_text(hoja.get("relevo") or "")
    ws["W9"] = rel_txt if rel_txt else _VOID_BLANK
    ws["W9"].font = f_val if rel_txt else Font(name="Calibri", size=9.5, bold=True, color="64748B")
    ws["W9"].alignment = Alignment(horizontal="left" if rel_txt else "center", vertical="center", shrink_to_fit=True)
    for c_idx in range(23, 39):
        ws.cell(9, c_idx).border = b_bottom

    # Eliminar fila 11 de PROVEEDOR (AMCOR / OTRO / Especificar proveedor)
    for rng in [str(m) for m in ws.merged_cells.ranges if m.min_row == 11 and m.max_row == 11 and m.max_col <= 24]:
        ws.unmerge_cells(rng)
    for c_idx in range(1, 25):
        cell_11 = ws.cell(11, c_idx)
        cell_11.value = None
        cell_11.border = Border()

    prov_env = (hoja.get("proveedor_envase") or "AMCOR").upper()

    # Bloque derecho: Línea y Presentaciones (sin código de barras Cod.B / números de código)
    linea_num = str(hoja["linea"]).replace("L", "")
    ws["AQ7"] = linea_num
    ws["AQ7"].font = f_lbl
    for r_cod in (7, 8, 9):
        ws.cell(r_cod, 44).value = None  # Columna AR (Cod.B y códigos numéricos eliminados)
        ws.cell(r_cod, 44).border = Border()

    pres_actual = (hoja.get("presentacion") or "").strip()
    pres_items = list(cfg["presentaciones"])
    if pres_actual and not any(p["label"] == pres_actual for p in pres_items):
        pres_items.append({"label": pres_actual, "cod": ""})

    pres_idx = next((idx for idx, p in enumerate(pres_items) if p["label"] == pres_actual), 0)

    ws["AN8"] = _excel_safe_text(pres_items[0]["label"]) if len(pres_items) >= 1 else ""
    ws["AN9"] = _excel_safe_text(pres_items[1]["label"]) if len(pres_items) >= 2 else ""

    if cfg.get("tiene_sabor") or hoja.get("sabor"):
        _ensure_merged_range(ws, "AN10:AP10")
        ws["AN10"] = "Sabor:"
        ws["AN10"].font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        _ensure_merged_range(ws, "AR10:AV10")
        ws["AR10"] = _excel_safe_text(hoja.get("sabor") or "")
        ws["AR10"].font = Font(name="Calibri", size=10, bold=False, color="0F172A")
    else:
        ws["AN10"] = ""
        ws["AR10"] = ""

    ws["AN11"] = ""
    ws["AR11"] = ""

    # Turno en cabecera (fila 13): dejar únicamente el turno actual de la hoja (limpiar T2 y T3)
    turno_actual_hoja = str(hoja.get("turno") or "T1").upper()
    ws["A13"] = turno_actual_hoja
    ws["A13"].font = f_lbl
    ws["E13"] = ""
    ws["I13"] = ""

    # Encabezado unificado de tabla en 2 líneas (filas 16:17), llegando exactamente hasta OBSERVACIÓN (AG:AV), sin columna azul extra
    ws.row_dimensions[16].height = 18.0
    ws.row_dimensions[17].height = 18.0
    for rng in [str(m) for m in ws.merged_cells.ranges if m.min_row <= 17 and m.max_row >= 16]:
        ws.unmerge_cells(rng)
    for r_h in (16, 17):
        for c_h in range(1, 51):
            ch = ws.cell(r_h, c_h)
            ch.value = None
            ch.fill = fill_none
            ch.border = Border()
    header_specs = [
        ("A16:B17", 1, 2, "N°"),
        ("C16:G17", 3, 7, "LOTE SAP"),
        ("H16:L17", 8, 12, "HORA\nDESPALETIZADO"),
        ("M16:V17", 13, 22, "LOTE DE\nPROVEEDOR"),
        ("W16:AB17", 23, 28, "FECHA\nPRODUCCIÓN"),
        ("AC16:AF17", 29, 32, "HORA\nPRODUCCIÓN"),
        ("AG16:AV17", 33, 48, "OBSERVACIÓN"),
    ]
    for rng_str, c1, c2, title in header_specs:
        _ensure_merged_range(ws, rng_str)
        top_cell = ws.cell(16, c1, title)
        top_cell.font = f_hdr
        top_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for rr in (16, 17):
            for cc in range(c1, c2 + 1):
                ws.cell(rr, cc).fill = fill_hdr
        _apply_box_border(ws, 16, c1, 17, c2, s_thin)

    # Tabla: filas 18..55 (1..38) o más si hay > 38 registros
    extra_rows = max(0, len(registros) - 38)
    if extra_rows > 0:
        for merged_rng in [str(m) for m in ws.merged_cells.ranges if m.min_row >= 56]:
            ws.unmerge_cells(merged_rng)
        for r_idx in range(56, 61):
            for c_idx in range(1, 51):
                ws.cell(r_idx, c_idx).value = None
                ws.cell(r_idx, c_idx).fill = fill_none
                ws.cell(r_idx, c_idx).border = Border()
        for off in range(extra_rows):
            new_r = 56 + off
            _copy_row_style(ws, 55, new_r)

    total_rows = 38 + extra_rows
    row_blocks = (
        (1, 2, "A", "B"),
        (3, 7, "C", "G"),
        (8, 12, "H", "L"),
        (13, 22, "M", "V"),
        (23, 28, "W", "AB"),
        (29, 32, "AC", "AF"),
        (33, 48, "AG", "AV"),
    )
    f_void = Font(name="Calibri", size=9.5, bold=True, color="64748B")
    f_sig_ok = Font(name="Calibri", size=7.5, bold=True, color="047857")
    f_sig_warn = Font(name="Calibri", size=7.5, bold=True, color="B45309")

    for idx in range(total_rows):
        excel_row = 18 + idx
        ws.row_dimensions[excel_row].height = 16.0
        for rng_m in [str(m) for m in ws.merged_cells.ranges if m.min_row <= excel_row <= m.max_row]:
            ws.unmerge_cells(rng_m)
        for c_clr in range(1, 51):
            cc = ws.cell(excel_row, c_clr)
            cc.value = None
            cc.fill = fill_none
            cc.border = Border()
        for c1, c2, l1, l2 in row_blocks:
            _ensure_merged_range(ws, f"{l1}{excel_row}:{l2}{excel_row}")
            _apply_box_border(ws, excel_row, c1, excel_row, c2, s_thin)

        reg = registros[idx] if idx < len(registros) else None

        c_num = ws.cell(excel_row, 1, reg["num_item"] if reg else (idx + 1))
        c_num.font = f_data
        c_num.alignment = Alignment(horizontal="center", vertical="center")

        v_lote = _excel_safe_text(reg["lote_sap"]) if reg else ""
        c_lote = ws.cell(excel_row, 3, v_lote if v_lote else _VOID_BLANK)
        c_lote.font = f_mono if v_lote else f_void
        c_lote.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)

        v_hdesp = _excel_safe_text(reg["hora_desp"]) if reg else ""
        c_hdesp = ws.cell(excel_row, 8, v_hdesp if v_hdesp else _VOID_BLANK)
        c_hdesp.font = f_data if v_hdesp else f_void
        c_hdesp.alignment = Alignment(horizontal="center", vertical="center")

        # Lote de Proveedor unificado en UNA celda (M:V) conservando iniciales LT / VL / prefijo (ej. 'LT G3228973')
        lote_prov_str = _excel_safe_text(_format_lote_proveedor(reg.get("prefijo_proveedor"), reg.get("codigo_bull"))) if reg else ""
        c_lp = ws.cell(excel_row, 13, lote_prov_str if lote_prov_str else _VOID_BLANK)
        c_lp.font = f_mono if lote_prov_str else f_void
        c_lp.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)

        v_fprod = _excel_safe_text(format_fecha_prod_dmy(reg["fecha_prod"])) if reg else ""
        c_fprod = ws.cell(excel_row, 23, v_fprod if v_fprod else _VOID_BLANK)
        c_fprod.font = f_data if v_fprod else f_void
        c_fprod.alignment = Alignment(horizontal="center", vertical="center")

        v_hprod = _excel_safe_text(reg["hora_prod"]) if reg else ""
        c_hprod = ws.cell(excel_row, 29, v_hprod if v_hprod else _VOID_BLANK)
        c_hprod.font = f_data if v_hprod else f_void
        c_hprod.alignment = Alignment(horizontal="center", vertical="center")

        v_obs = _excel_safe_text(reg["observacion"]) if reg else ""
        c_obs = ws.cell(excel_row, 33, v_obs if v_obs else _VOID_BLANK)
        c_obs.font = f_data if v_obs else f_void
        c_obs.alignment = Alignment(horizontal="left" if v_obs else "center", vertical="center", shrink_to_fit=True)

    # Pie oficial: Calidad y Producción — solo la celda del turno actual de la hoja (sin T2/T3 extra ni logo inferior)
    foot_r1 = 57 + extra_rows
    foot_r2 = 59 + extra_rows
    ws.row_dimensions[foot_r1].height = 34.0
    ws.row_dimensions[foot_r1 + 1].height = 12.0
    ws.row_dimensions[foot_r2].height = 34.0
    ws.row_dimensions[foot_r2 + 1].height = 12.0

    # Limpiar posibles celdas combinadas y bordes previos en el bloque de firmas (cols J..AE)
    for rng in [
        str(m)
        for m in ws.merged_cells.ranges
        if m.min_row <= foot_r2 + 1 and m.max_row >= foot_r1 and m.min_col >= 10
    ]:
        ws.unmerge_cells(rng)
    for fr in (foot_r1, foot_r1 + 1, foot_r2, foot_r2 + 1):
        for cc in range(10, 35):
            cell_f = ws.cell(fr, cc)
            cell_f.value = None
            cell_f.border = Border()

    turno_lbl = str(hoja.get("turno") or "T1").upper()
    for fr, label in ((foot_r1, "Calidad"), (foot_r2, "Producción")):
        ws.cell(fr, 1, label).font = f_val
        ws.cell(fr, 1).alignment = Alignment(horizontal="left", vertical="bottom")
        ws.cell(fr, 10, turno_lbl).font = f_lbl
        ws.cell(fr, 10).alignment = Alignment(horizontal="center", vertical="bottom")
        _ensure_merged_range(ws, f"J{fr}:K{fr}")

    analista_val = _excel_safe_text(hoja.get("analista_calidad") or hoja.get("firma_analista_por") or "")
    facilitador_val = _excel_safe_text(hoja.get("facilitador") or hoja.get("firma_facilitador_por") or "")
    ana_en = str(hoja.get("firma_analista_en") or "").strip()
    ana_inv = bool(hoja.get("firma_analista_invalida"))
    ana_hash = str(hoja.get("firma_analista_hash") or "").strip()
    ana_png = _decode_sig_png_bytes(hoja.get("firma_analista_img") or "") if (ana_en and not ana_inv) else b""

    fac_en = str(hoja.get("firma_facilitador_en") or "").strip()
    fac_inv = bool(hoja.get("firma_facilitador_invalida"))
    fac_hash = str(hoja.get("firma_facilitador_hash") or "").strip()
    fac_png = _decode_sig_png_bytes(hoja.get("firma_facilitador_img") or "") if (fac_en and not fac_inv) else b""

    signatures_meta: List[Dict[str, Any]] = []
    c_start, c_end = 12, 23  # L..W: espacio único y amplio para la firma del turno actual
    c1_ltr = ws.cell(foot_r1, c_start).column_letter
    c2_ltr = ws.cell(foot_r1, c_end).column_letter
    for fr in (foot_r1, foot_r2):
        _ensure_merged_range(ws, f"{c1_ltr}{fr}:{c2_ltr}{fr}")
        _ensure_merged_range(ws, f"{c1_ltr}{fr + 1}:{c2_ltr}{fr + 1}")
        for cc in range(c_start, c_end + 1):
            ws.cell(fr, cc).border = b_bottom

    c_ana = ws.cell(foot_r1, c_start, analista_val if analista_val else _VOID_BLANK)
    c_ana.font = f_val if analista_val else f_void
    c_ana.alignment = Alignment(horizontal="center", vertical="bottom", shrink_to_fit=True)

    c_fac = ws.cell(foot_r2, c_start, facilitador_val if facilitador_val else _VOID_BLANK)
    c_fac.font = f_val if facilitador_val else f_void
    c_fac.alignment = Alignment(horizontal="center", vertical="bottom", shrink_to_fit=True)

    c_ana_st = ws.cell(foot_r1 + 1, c_start, "")
    c_fac_st = ws.cell(foot_r2 + 1, c_start, "")
    if ana_en and not ana_inv:
        c_ana_st.value = f"Firmado {_format_sig_short_ts(ana_en)} · {ana_hash[:8]}"
        c_ana_st.font = f_sig_ok
        c_ana_st.alignment = Alignment(horizontal="center", vertical="top", shrink_to_fit=True)
        if ana_png:
            signatures_meta.append({
                "tipo": "analista",
                "rid": "rIdSig_analista",
                "png_bytes": ana_png,
                "col_from": c_start - 1,
                "col_to": c_end,
                "row_idx": foot_r1 - 1,
            })
    elif ana_en and ana_inv:
        c_ana_st.value = "Modificada · Re-firmar"
        c_ana_st.font = f_sig_warn
        c_ana_st.alignment = Alignment(horizontal="center", vertical="top", shrink_to_fit=True)

    if fac_en and not fac_inv:
        c_fac_st.value = f"Firmado {_format_sig_short_ts(fac_en)} · {fac_hash[:8]}"
        c_fac_st.font = f_sig_ok
        c_fac_st.alignment = Alignment(horizontal="center", vertical="top", shrink_to_fit=True)
        if fac_png:
            signatures_meta.append({
                "tipo": "facilitador",
                "rid": "rIdSig_facilitador",
                "png_bytes": fac_png,
                "col_from": c_start - 1,
                "col_to": c_end,
                "row_idx": foot_r2 - 1,
            })
    elif fac_en and fac_inv:
        c_fac_st.value = "Modificada · Re-firmar"
        c_fac_st.font = f_sig_warn
        c_fac_st.alignment = Alignment(horizontal="center", vertical="top", shrink_to_fit=True)

    # Configurar vista, márgenes y área de impresión válidos (evita errores de paginación/cierre en Excel 2016)
    if ws.views and ws.views.sheetView:
        sv = ws.views.sheetView[0]
        sv.topLeftCell = "A1"
        if sv.selection:
            sv.selection[0].activeCell = "A1"
            sv.selection[0].sqref = "A1"
    ws.print_area = f"A1:AV{foot_r2 + 2}"
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.45
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.25
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.scale = None
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0 if extra_rows > 0 else 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    return {
        "proveedor_envase": prov_env,
        "turno": hoja["turno"],
        "pres_idx": pres_idx,
        "pres_count": len(pres_items),
        "extra_rows": extra_rows,
        "signatures": signatures_meta,
    }


def generate_cuaderno_excel_bytes(conn: Any, fecha: str, linea: str, turno: str, scope: str = "hoja") -> Tuple[bytes, str]:
    wb = load_workbook(_OFFICIAL_TEMPLATE_PATH)
    if wb.views:
        wb.views[0].firstSheet = 0
        wb.views[0].activeTab = 0
    base_ws = wb.active
    sheet_metas: List[Dict[str, Any]] = []

    if scope == "dia":
        hojas_rows = conn.execute(
            "SELECT * FROM cuaderno_hojas WHERE fecha = ? ORDER BY linea ASC, turno ASC",
            (fecha,),
        ).fetchall()
        hojas_map: Dict[Tuple[str, str], Tuple[Dict[str, Any], List[Dict[str, Any]]]] = {}
        for h in hojas_rows:
            h_dict = dict(h)
            regs = [
                dict(r)
                for r in conn.execute(
                    "SELECT * FROM cuaderno_registros WHERE hoja_id = ? ORDER BY num_item ASC, created_at ASC",
                    (h_dict["id"],),
                ).fetchall()
            ]
            hojas_map[(h_dict["linea"], h_dict["turno"])] = (h_dict, regs)

        for ln in LINEAS_CUADERNO:
            if (ln, turno) not in hojas_map:
                cfg = LINEA_DEFAULTS[ln]
                piz = resolve_pizarra_link(conn, ln, "")
                hojas_map[(ln, turno)] = (
                    {
                        "id": make_hoja_id(fecha, ln, turno),
                        "fecha": fecha,
                        "linea": ln,
                        "turno": turno,
                        "grupo": piz.get("grupo_activo") or "Grupo A",
                        "codigo_linea": cfg["codigo"],
                        "operador": piz.get("operador_sugerido") or "",
                        "operador_auto": 1,
                        "relevo": piz.get("relevo_sugerido") or "",
                        "proveedor_envase": "AMCOR",
                        "proveedor_otro": "",
                        "presentacion": cfg["default_pres"],
                        "sabor": "",
                        "material_sap": "",
                        "analista_calidad": "",
                        "facilitador": "",
                        "firma_facilitador_por": "",
                        "firma_facilitador_en": "",
                        "firma_facilitador_hash": "",
                        "firma_facilitador_img": "",
                        "firma_facilitador_invalida": 0,
                        "firma_analista_por": "",
                        "firma_analista_en": "",
                        "firma_analista_hash": "",
                        "firma_analista_img": "",
                        "firma_analista_invalida": 0,
                    },
                    [],
                )

        ordered_keys = sorted(
            hojas_map.keys(),
            key=lambda k: (
                LINEAS_CUADERNO.index(k[0]) if k[0] in LINEAS_CUADERNO else 99,
                TURNOS_CUADERNO.index(k[1]) if k[1] in TURNOS_CUADERNO else 99,
            ),
        )
        first = True
        for key in ordered_keys:
            h_dict, regs = hojas_map[key]
            ws = base_ws if first else wb.copy_worksheet(base_ws)
            first = False
            ws.title = f"{h_dict['linea']}_{h_dict['turno']}"
            sheet_metas.append(_populate_fo003_worksheet(ws, h_dict, regs))
        fname = f"FO003_Consumo_Envases_{fecha}_Completo.xlsx"
    else:
        payload = build_cuaderno_payload(conn, fecha, linea, turno)
        ws = base_ws
        ws.title = f"{linea}_{turno}"
        sheet_metas.append(_populate_fo003_worksheet(ws, payload["hoja"], payload["registros"]))
        fname = f"FO003_Consumo_Envases_{fecha}_{linea}_{turno}.xlsx"

    out = io.BytesIO()
    wb.save(out)
    final_bytes = _inject_official_drawings(out.getvalue(), sheet_metas)
    return final_bytes, fname


def parse_imported_cuaderno_rows(filename: str, raw_bytes: bytes, target_sheet: str = "") -> List[Dict[str, str]]:
    fname = (filename or "").lower()
    matrix: List[List[str]] = []
    if fname.endswith((".xlsx", ".xlsm")):
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
        try:
            ws = wb[target_sheet] if target_sheet and target_sheet in wb.sheetnames else wb.active
            for row in ws.iter_rows(max_row=1000, max_col=50, values_only=True):
                matrix.append([_strip_void_blank(_clean_str(c, 160)) for c in row])
        finally:
            wb.close()
    else:
        try:
            text = raw_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw_bytes.decode("latin-1", errors="replace")
        sample = text[:2048]
        delim = "\t" if sample.count("\t") > sample.count(",") and sample.count("\t") >= sample.count(";") else (";" if sample.count(";") > sample.count(",") else ",")
        for r_idx, row in enumerate(csv.reader(io.StringIO(text), delimiter=delim)):
            if r_idx >= 2000:
                break
            matrix.append([_strip_void_blank(_clean_str(c, 160)) for c in row[:50]])

    parsed: List[Dict[str, str]] = []
    header_idx = -1
    col_map: Dict[str, int] = {}

    for r_i, row in enumerate(matrix[:30]):
        joined = " ".join(row).lower()
        if ("lote" in joined or "bull" in joined or "lt" in joined or "vl" in joined) and (
            "hora" in joined or "proveedor" in joined or "bull" in joined or "desp" in joined
        ):
            header_idx = r_i
            for c_i, cell in enumerate(row):
                cl = " ".join(cell.lower().split())
                if ("lote sap" in cl or ("lote" in cl and "proveedor" not in cl and "bull" not in cl and "no." not in cl)) and "lote_sap" not in col_map:
                    col_map["lote_sap"] = c_i
                elif ("hora desp" in cl or "despalet" in cl or "desp" in cl) and "hora_desp" not in col_map:
                    col_map["hora_desp"] = c_i
                elif ("lt / vl" in cl or "lt/vl" in cl or "lote de proveedor" in cl or "proveedor" in cl or "bull" in cl or "no. de lote" in cl) and "proveedor" not in col_map:
                    col_map["proveedor"] = c_i
                elif ("fecha prod" in cl or ("fecha" in cl and "prod" in cl)) and "fecha_prod" not in col_map:
                    col_map["fecha_prod"] = c_i
                elif ("hora p" in cl or ("hora" in cl and "prod" in cl)) and "hora_prod" not in col_map:
                    col_map["hora_prod"] = c_i
                elif "observ" in cl and "observacion" not in col_map:
                    col_map["observacion"] = c_i
            break

    is_fo003_15col = (
        header_idx >= 0
        and col_map.get("lote_sap") == 1
        and col_map.get("hora_desp") == 2
        and col_map.get("proveedor") == 3
        and col_map.get("fecha_prod") == 12
    )
    is_fo003_48col = (
        header_idx >= 0
        and col_map.get("lote_sap") == 2
        and col_map.get("hora_desp") == 7
        and col_map.get("proveedor") == 12
        and col_map.get("fecha_prod") == 22
    )

    start_row = header_idx + 1 if header_idx >= 0 else 0
    for row in matrix[start_row:]:
        if not any(row):
            continue
        first_col = (row[0] if len(row) > 0 else "").strip()
        first_low = first_col.lower()
        if first_low.startswith(("analista", "facilitador", "nota")):
            break
        col3_up = (row[3] if len(row) > 3 else "").strip().upper()
        col4_up = (row[4] if len(row) > 4 else "").strip().upper()
        col12_up = (row[12] if len(row) > 12 else "").strip().upper()
        if (
            first_col in ("0", "N°", "Nº", "LT / VL", "D1", "C1")
            or col3_up in ("LT / VL", "LT/VL", "PROVEEDOR")
            or col4_up in ("D1", "C1")
            or col12_up in ("LT / VL", "LT/VL", "PROVEEDOR")
        ):
            continue
        if is_fo003_48col and len(row) >= 22:
            lote = row[2]
            h_desp = row[7]
            seg_bull = "".join(ch for ch in "".join(row[14:22]).upper() if ch.isalnum())[:8]
            if seg_bull:
                pref = _normalize_prefix(row[12], "LT")
                bull = seg_bull
            else:
                info_48 = parse_bull_barcode(row[12])
                pref = info_48["prefijo_proveedor"]
                bull = info_48["codigo_bull"] or _clean_bull_code(row[12])
            f_prod = row[22] if len(row) > 22 else ""
            h_prod = row[28] if len(row) > 28 else ""
            obs = row[32] if len(row) > 32 else ""
        elif is_fo003_15col and len(row) >= 12:
            lote = row[1]
            h_desp = row[2]
            pref = _normalize_prefix(row[3], "LT")
            bull = "".join(ch for ch in "".join(row[4:12]).upper() if ch.isalnum())[:8]
            f_prod = row[12] if len(row) > 12 else ""
            h_prod = row[13] if len(row) > 13 else ""
            obs = row[14] if len(row) > 14 else ""
        elif col_map:
            lote = row[col_map["lote_sap"]] if "lote_sap" in col_map and col_map["lote_sap"] < len(row) else ""
            h_desp = row[col_map["hora_desp"]] if "hora_desp" in col_map and col_map["hora_desp"] < len(row) else ""
            raw_prov = row[col_map["proveedor"]] if "proveedor" in col_map and col_map["proveedor"] < len(row) else ""
            info = parse_bull_barcode(raw_prov)
            pref = info["prefijo_proveedor"]
            bull = info["codigo_bull"] or _clean_bull_code(raw_prov)
            f_prod = row[col_map["fecha_prod"]] if "fecha_prod" in col_map and col_map["fecha_prod"] < len(row) else ""
            h_prod = row[col_map["hora_prod"]] if "hora_prod" in col_map and col_map["hora_prod"] < len(row) else ""
            obs = row[col_map["observacion"]] if "observacion" in col_map and col_map["observacion"] < len(row) else ""
        else:
            joined_row = " ".join(row)
            info = parse_bull_barcode(joined_row)
            if not info["codigo_bull"]:
                continue
            lote = row[1] if len(row) > 1 else ""
            h_desp = row[2] if len(row) > 2 else ""
            pref = info["prefijo_proveedor"]
            bull = info["codigo_bull"]
            f_prod = info["fecha_prod"]
            h_prod = info["hora_prod"]
            obs = row[-1] if len(row) > 4 else ""

        if not bull and not lote and not obs:
            continue
        if bull in ("91916156", "83505072", "G3228973") and "falla" in obs.lower() and first_col == "0":
            continue
        parsed.append(
            {
                "lote_sap": lote[:40],
                "hora_desp": h_desp[:16] or plant_now().strftime("%H:%M:%S"),
                "prefijo_proveedor": _normalize_prefix(pref, "LT"),
                "codigo_bull": bull[:8],
                "fecha_prod": f_prod[:20],
                "hora_prod": h_prod[:16],
                "observacion": obs[:180],
            }
        )
    return parsed


def create_cuaderno_blueprint(
    db_lock: threading.RLock,
    ensure_ready_fn: Callable[[], None],
    broadcast_fn: Callable[[str, Dict[str, Any]], None],
    actor_fn: Callable[[Optional[Dict[str, Any]]], str],
) -> Blueprint:
    bp = Blueprint("cuaderno", __name__)

    def _resolve_params(source: Optional[Dict[str, Any]] = None) -> Tuple[Optional[Tuple[str, str, str]], Optional[str]]:
        src = source or {}
        fecha = str(src.get("fecha") or request.args.get("fecha") or _today_ymd()).strip()
        ok_f, err_f = validar_fecha_logica(fecha)
        if not ok_f:
            return None, err_f or "Fecha inválida."
        linea = str(src.get("linea") or request.args.get("linea") or "L1").strip().upper()
        if linea not in LINEAS_CUADERNO:
            return None, "Línea inválida. Usa L1, L2, L3 o L4."
        turno = str(src.get("turno") or request.args.get("turno") or _infer_current_turno()).strip().upper()
        if turno not in TURNOS_CUADERNO:
            return None, "Turno inválido. Usa T1, T2 o T3."
        return (fecha, linea, turno), None

    def _broadcast_sheet(payload: Dict[str, Any]) -> None:
        invalidate_cuaderno_cache()
        broadcast_fn(
            "cuaderno_actualizado",
            {
                "hoja": payload["hoja"],
                "registros": payload["registros"],
                "pizarra": payload["pizarra"],
                "resumen": payload["resumen"],
                "sap_catalogo": payload.get("sap_catalogo") or {},
                "turno_actual": payload.get("turno_actual") or _infer_current_turno(),
                "turno_abierto": payload.get("turno_abierto"),
                "today": payload.get("today") or _today_ymd(),
                "server_time": payload["server_time"],
                "hora_planta": payload["hora_planta"],
            },
        )

    @bp.route("/cuaderno", methods=["GET"])
    def serve_cuaderno():
        ensure_ready_fn()
        params, err = _resolve_params()
        if err or not params:
            fecha, linea, turno = _today_ymd(), "L1", _infer_current_turno()
        else:
            fecha, linea, turno = params

        actor = actor_fn(None)
        user = session.get("user") or {}
        rol = str(user.get("rol") or "supervisor").strip().lower()
        can_admin = rol in ROLES_CUADERNO_ADMIN
        can_manage_all_firmas = rol in ("admin", "gerencia")
        can_view_pizarra = rol != "escaner"
        is_read_only = rol == "tv"

        with get_db() as conn:
            initial_payload = build_cuaderno_payload(conn, fecha, linea, turno, actor)
            saved_sig = get_user_signature(conn, str(user.get("id") or "")) if can_admin and user.get("id") else ""
            if not saved_sig and can_admin and user.get("nombre"):
                _, saved_sig = _get_supervisor_signature(conn, str(user.get("nombre") or ""))

        login_ts = session.get("login_ts", 0)
        expira_en_s = max(0, int(SESION_MAX_S - (time.time() - login_ts))) if login_ts else 0

        initial_payload["current_user"] = user
        initial_payload["actor_name"] = actor
        initial_payload["can_admin_cuaderno"] = can_admin
        initial_payload["can_manage_all_firmas"] = can_manage_all_firmas
        initial_payload["can_view_pizarra"] = can_view_pizarra
        initial_payload["is_read_only"] = is_read_only
        initial_payload["has_mi_firma"] = bool(saved_sig)
        initial_payload["expira_en_s"] = expira_en_s
        initial_payload["csrf_token"] = get_csrf_token()

        ssr_json = (
            json.dumps(initial_payload, ensure_ascii=False, separators=(",", ":"))
            .replace("<", "\\u003c")
            .replace(">", "\\u003e")
            .replace("&", "\\u0026")
        )
        nonce = get_csp_nonce()
        html = render_template(
            "cuaderno.html",
            csp_nonce=nonce,
            csrf_token=get_csrf_token(),
            can_admin=can_admin,
            can_view_pizarra=can_view_pizarra,
            is_read_only=is_read_only,
        )
        html = html.replace(
            f'<script id="ssr-cuaderno-state" type="application/json" nonce="{nonce}">{{}}</script>',
            f'<script id="ssr-cuaderno-state" type="application/json" nonce="{nonce}">{ssr_json}</script>',
            1,
        )
        resp = Response(html, mimetype="text/html; charset=utf-8")
        resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        resp.headers["Pragma"] = "no-cache"
        resp.headers["Permissions-Policy"] = (
            "camera=(self), geolocation=(), microphone=(), payment=(), usb=()"
        )
        return resp

    @bp.route("/api/cuaderno/hoja", methods=["GET"])
    def api_get_hoja():
        ensure_ready_fn()
        params, err = _resolve_params()
        if err or not params:
            return jsonify({"error": err}), 400
        fecha, linea, turno = params
        actor = actor_fn(None)
        cache_key = f"hoja:{fecha}:{linea}:{turno}:{plant_now().strftime('%Y-%m-%d_%H:%M')}"
        hit, payload, etag = _cuaderno_cache.get(cache_key)
        if not hit:
            ver_before = _cuaderno_cache.version
            with get_db() as conn:
                payload = build_cuaderno_payload(conn, fecha, linea, turno, actor)
            etag_basis = {
                "hoja": payload["hoja"],
                "registros": payload["registros"],
                "pizarra": payload["pizarra"],
                "resumen": payload["resumen"],
                "turno_actual": payload["turno_actual"],
                "today": payload["today"],
            }
            etag = compute_etag(
                json.dumps(etag_basis, ensure_ascii=False, separators=(",", ":"), sort_keys=True).encode("utf-8"),
                prefix="cuad",
            )
            _cuaderno_cache.set_if_version(cache_key, payload, expected_version=ver_before, etag=etag, ttl_s=15.0)
        if etag_matches(request.headers.get("If-None-Match"), etag):
            resp = Response(status=304)
            resp.headers["ETag"] = etag
            resp.headers["Cache-Control"] = "private, no-cache, must-revalidate"
            return resp
        resp = jsonify(payload)
        resp.headers["ETag"] = etag
        resp.headers["Cache-Control"] = "private, no-cache, must-revalidate"
        return resp

    @bp.route("/api/cuaderno/hoja", methods=["POST", "PATCH"])
    def api_save_hoja():
        ensure_ready_fn()
        data = request.get_json(silent=True) or {}
        params, err = _resolve_params(data)
        if err or not params:
            return jsonify({"error": err}), 400
        fecha, linea, turno = params
        actor = actor_fn(data)
        rol = str(((session.get("user") or {}).get("rol")) or "").strip().lower()
        if rol == "escaner" and (fecha != _today_ymd() or turno != _infer_current_turno()):
            return jsonify({"error": "El rol escáner solo puede actualizar encabezados del turno activo actual.", "turno_bloqueado": True}), 403
        sync_from_pizarra = bool(data.get("sincronizar_pizarra"))

        with db_lock:
            with get_db() as conn:
                hoja, pizarra_info = _ensure_or_load_hoja(conn, fecha, linea, turno, actor, create_if_missing=True)
                grupo_prev = hoja["grupo"] or ""
                grupo = _clean_str(data.get("grupo", grupo_prev), 40)
                grupo_changed = ("grupo" in data) and (grupo != grupo_prev)

                if sync_from_pizarra or grupo_changed:
                    pizarra_info = resolve_pizarra_link(conn, linea, grupo)
                    operador = pizarra_info["operador_sugerido"]
                    relevo = pizarra_info["relevo_sugerido"] or _clean_str(data.get("relevo", hoja["relevo"]), 80)
                    operador_auto = 1
                    if not grupo and pizarra_info["grupo_activo"]:
                        grupo = pizarra_info["grupo_activo"]
                else:
                    operador = _clean_str(data.get("operador", hoja["operador"]), 80)
                    relevo = _clean_str(data.get("relevo", hoja["relevo"]), 80)
                    if "operador_auto" in data:
                        operador_auto = 1 if bool(data.get("operador_auto")) else 0
                    elif "operador" in data and operador != (hoja["operador"] or ""):
                        pizarra_info = resolve_pizarra_link(conn, linea, grupo)
                        operador_auto = 1 if operador == pizarra_info["operador_sugerido"] else 0
                    else:
                        operador_auto = int(hoja.get("operador_auto", 1))

                codigo_linea = _clean_str(data.get("codigo_linea", hoja["codigo_linea"]), 24)
                prov = _clean_str(data.get("proveedor_envase", hoja["proveedor_envase"]), 20).upper()
                if prov not in ("AMCOR", "OTRO"):
                    prov = "AMCOR"
                prov_otro = _clean_str(data.get("proveedor_otro", hoja["proveedor_otro"]), 60) if prov == "OTRO" else ""
                presentacion = _clean_str(data.get("presentacion", hoja["presentacion"]), 30)
                sabor = _clean_str(data.get("sabor", hoja["sabor"]), 40)
                material_sap = _clean_str(data.get("material_sap", hoja["material_sap"]), 30)
                if rol in ROLES_CUADERNO_ADMIN:
                    analista_calidad = _clean_str(data.get("analista_calidad", hoja.get("analista_calidad", "")), 80)
                    facilitador = _clean_str(data.get("facilitador", hoja.get("facilitador", "")), 80)
                else:
                    analista_calidad = hoja.get("analista_calidad", "") or ""
                    facilitador = hoja.get("facilitador", "") or ""

                clear_fac_sig = bool(
                    (hoja.get("firma_facilitador_en") or "").strip()
                    and _normalize_supervisor_key(facilitador) != _normalize_supervisor_key(hoja.get("firma_facilitador_por") or "")
                )
                clear_ana_sig = bool(
                    (hoja.get("firma_analista_en") or "").strip()
                    and _normalize_supervisor_key(analista_calidad) != _normalize_supervisor_key(hoja.get("firma_analista_por") or "")
                )

                conn.execute(
                    """
                    UPDATE cuaderno_hojas
                    SET grupo = ?, codigo_linea = ?, operador = ?, operador_auto = ?, relevo = ?,
                        proveedor_envase = ?, proveedor_otro = ?, presentacion = ?,
                        sabor = ?, material_sap = ?, analista_calidad = ?, facilitador = ?,
                        firma_facilitador_por = CASE WHEN ? = 1 THEN '' ELSE firma_facilitador_por END,
                        firma_facilitador_en = CASE WHEN ? = 1 THEN '' ELSE firma_facilitador_en END,
                        firma_facilitador_hash = CASE WHEN ? = 1 THEN '' ELSE firma_facilitador_hash END,
                        firma_facilitador_img = CASE WHEN ? = 1 THEN '' ELSE firma_facilitador_img END,
                        firma_facilitador_invalida = CASE WHEN ? = 1 THEN 0 ELSE firma_facilitador_invalida END,
                        firma_analista_por = CASE WHEN ? = 1 THEN '' ELSE firma_analista_por END,
                        firma_analista_en = CASE WHEN ? = 1 THEN '' ELSE firma_analista_en END,
                        firma_analista_hash = CASE WHEN ? = 1 THEN '' ELSE firma_analista_hash END,
                        firma_analista_img = CASE WHEN ? = 1 THEN '' ELSE firma_analista_img END,
                        firma_analista_invalida = CASE WHEN ? = 1 THEN 0 ELSE firma_analista_invalida END,
                        updated_at = ?, updated_by = ?
                    WHERE id = ?
                    """,
                    (
                        grupo,
                        codigo_linea,
                        operador,
                        operador_auto,
                        relevo,
                        prov,
                        prov_otro,
                        presentacion,
                        sabor,
                        material_sap,
                        analista_calidad,
                        facilitador,
                        1 if clear_fac_sig else 0,
                        1 if clear_fac_sig else 0,
                        1 if clear_fac_sig else 0,
                        1 if clear_fac_sig else 0,
                        1 if clear_fac_sig else 0,
                        1 if clear_ana_sig else 0,
                        1 if clear_ana_sig else 0,
                        1 if clear_ana_sig else 0,
                        1 if clear_ana_sig else 0,
                        1 if clear_ana_sig else 0,
                        _now_iso(),
                        actor,
                        hoja["id"],
                    ),
                )
                payload = build_cuaderno_payload(conn, fecha, linea, turno, actor)

        _broadcast_sheet(payload)
        return jsonify(payload)

    @bp.route("/api/cuaderno/registros", methods=["POST"])
    def api_add_registro():
        ensure_ready_fn()
        data = request.get_json(silent=True) or {}
        params, err = _resolve_params(data)
        if err or not params:
            return jsonify({"error": err}), 400
        fecha, linea, turno = params
        orig_linea = linea
        actor = actor_fn(data)

        # Bloqueo estricto por turno activo: cada escaneo solo se registra en el turno y fecha actual
        today_now = _today_ymd()
        turno_now = _infer_current_turno()
        if fecha != today_now or turno != turno_now:
            return jsonify(
                {
                    "error": f"El turno {turno} ({fecha}) está bloqueado para escaneo. Solo se puede escanear en el turno activo ({turno_now} · {today_now}).",
                    "turno_bloqueado": True,
                    "turno_actual": turno_now,
                    "fecha_actual": today_now,
                }
            ), 400

        raw_barcode = _clean_str(data.get("raw_barcode", ""), 600)
        lote_sap = _clean_str(data.get("lote_sap", ""), 40)
        hora_desp = _clean_str(data.get("hora_desp", ""), 16) or plant_now().strftime("%H:%M:%S")
        observacion = _clean_str(data.get("observacion", ""), 180)
        foto_etiqueta_raw = str(data.get("foto_etiqueta") or "").strip()
        auto_detect_linea = bool(data.get("auto_detect_linea"))

        if foto_etiqueta_raw:
            _raw_bytes, msg_img = decode_and_validate_label_data_url(foto_etiqueta_raw)
            if msg_img:
                return jsonify({"error": msg_img}), 400
        foto_etiqueta = ""
        foto_etiqueta_thumb = ""

        reg_id = uuid.uuid4().hex[:12]
        with db_lock:
            with get_db() as conn:
                parsed_pre = parse_bull_barcode(raw_barcode) if raw_barcode else {}
                sap_cat = _build_sap_catalogo(conn)
                sap_code_raw = _clean_str(data.get("material_sap") or parsed_pre.get("material_sap") or "", 30)
                sap_code = _resolve_known_sap(sap_code_raw, sap_cat) if sap_code_raw else ""
                sap_entry = sap_cat.get(sap_code, {}) if sap_code else {}
                explicit_det_ln = str(data.get("linea_detectada") or "").strip().upper()
                if auto_detect_linea:
                    # Priorizar catálogo SAP conocido sobre texto OCR ruidoso
                    det_ln = (
                        sap_entry.get("linea")
                        or parsed_pre.get("linea_detectada")
                        or (explicit_det_ln if explicit_det_ln in LINEAS_CUADERNO else "")
                    )
                    # Guardia anti-confusión 600ml -> 500ml: desde L2 solo redirigir a L4 con evidencia fuerte
                    if linea == "L2" and det_ln == "L4":
                        has_strong_l4 = bool(
                            sap_entry.get("linea") == "L4"
                            or _L4_STRONG_MARKER_RE.search(raw_barcode)
                            or _clean_str(data.get("sabor_detectado") or "", 40)
                            or "1000" in raw_barcode.upper()
                            or "1000" in str(data.get("presentacion_detectada") or "")
                        )
                        if not has_strong_l4:
                            det_ln = "L2"
                    if det_ln in LINEAS_CUADERNO:
                        linea = det_ln

                bull_explicit_pre = _clean_str(data.get("codigo_bull", ""), 20)
                pre_bull = _clean_bull_code(bull_explicit_pre or parsed_pre.get("codigo_bull") or "")
                if not pre_bull and not raw_barcode:
                    return jsonify({"error": "Escanea o ingresa el No. de Lote / Bull de la etiqueta (ej. LTG3228973, VLG2853755 u OTRO)."}), 400
                if pre_bull:
                    early_dup = _find_duplicate_bull_error(conn, pre_bull, fecha, linea, turno)
                    if early_dup:
                        return jsonify({"error": early_dup, "duplicado": True}), 409

                hoja, _ = _ensure_or_load_hoja(conn, fecha, linea, turno, actor)
                hoja_id = hoja["id"]
                default_pref = "VL" if (hoja.get("proveedor_envase") or "").upper() == "OTRO" else "LT"
                parsed = parse_bull_barcode(raw_barcode, default_pref=default_pref) if raw_barcode else {
                    "prefijo_proveedor": default_pref,
                    "codigo_bull": "",
                    "fecha_prod": "",
                    "hora_prod": "",
                    "material_sap": "",
                    "linea_detectada": "",
                    "presentacion_detectada": "",
                    "proveedor_detectado": "",
                    "proveedor_otro_detectado": "",
                    "sabor_detectado": "",
                    "cantidad_detectada": "",
                    "operador_detectado": "",
                    "origen_planta": "",
                }

                if auto_detect_linea:
                    det_pres = _clean_str(sap_entry.get("presentacion") or parsed.get("presentacion_detectada") or data.get("presentacion_detectada") or "", 30)
                    if linea == "L2" and det_pres == "500 ml" and sap_entry.get("linea") != "L4":
                        det_pres = "600 ml"
                    det_prov = _clean_str(data.get("proveedor_detectado") or parsed.get("proveedor_detectado") or sap_entry.get("proveedor_envase") or "", 20).upper()
                    det_prov_otro = _clean_str(data.get("proveedor_otro_detectado") or parsed.get("proveedor_otro_detectado") or sap_entry.get("proveedor_otro") or "", 60)
                    det_sabor = _clean_str(data.get("sabor_detectado") or parsed.get("sabor_detectado") or sap_entry.get("sabor") or "", 40)
                    upd_pres = det_pres or hoja.get("presentacion") or ""
                    upd_prov = det_prov if det_prov in ("AMCOR", "OTRO") else (hoja.get("proveedor_envase") or "AMCOR")
                    upd_otro = det_prov_otro if upd_prov == "OTRO" else (hoja.get("proveedor_otro") if upd_prov == "OTRO" else "")
                    upd_sap = sap_code or hoja.get("material_sap") or ""
                    upd_sabor = det_sabor or hoja.get("sabor") or ""
                    if (
                        upd_pres != (hoja.get("presentacion") or "")
                        or upd_prov != (hoja.get("proveedor_envase") or "")
                        or upd_otro != (hoja.get("proveedor_otro") or "")
                        or upd_sap != (hoja.get("material_sap") or "")
                        or upd_sabor != (hoja.get("sabor") or "")
                    ):
                        conn.execute(
                            """
                            UPDATE cuaderno_hojas
                            SET presentacion = ?, proveedor_envase = ?, proveedor_otro = ?, material_sap = ?, sabor = ?, updated_at = ?, updated_by = ?
                            WHERE id = ?
                            """,
                            (upd_pres, upd_prov, upd_otro or "", upd_sap, upd_sabor, _now_iso(), actor, hoja_id),
                        )
                        hoja, _ = _ensure_or_load_hoja(conn, fecha, linea, turno, actor)

                pref = _normalize_prefix(data.get("prefijo_proveedor") or parsed["prefijo_proveedor"], default_pref)

                bull_explicit = _clean_str(data.get("codigo_bull", ""), 20)
                if bull_explicit:
                    if bull_explicit.upper().startswith(("LT", "VL", "OT")) and len(bull_explicit) >= 8:
                        pref = bull_explicit[:2].upper()
                    codigo_bull = _clean_bull_code(bull_explicit)
                else:
                    codigo_bull = _clean_bull_code(parsed["codigo_bull"])

                if not codigo_bull:
                    return jsonify({"error": "Escanea o ingresa el No. de Lote / Bull de la etiqueta (ej. LTG3228973, VLG2853755 u OTRO)."}), 400

                fecha_prod = _clean_str(data.get("fecha_prod") or parsed["fecha_prod"], 20)
                hora_prod = _clean_str(data.get("hora_prod") or parsed["hora_prod"], 16)
                cantidad = _clean_str(data.get("cantidad") or parsed.get("cantidad_detectada"), 12)
                operador_proveedor = _clean_str(data.get("operador_proveedor") or parsed.get("operador_detectado"), 40).upper()
                material_sap_reg = _clean_str(data.get("material_sap") or parsed["material_sap"], 30)

                dup_msg = _find_duplicate_bull_error(conn, codigo_bull, fecha, linea, turno)
                if dup_msg:
                    return jsonify({"error": dup_msg, "duplicado": True}), 409

                max_row = conn.execute(
                    "SELECT COALESCE(MAX(num_item), 0) AS m FROM cuaderno_registros WHERE hoja_id = ?",
                    (hoja_id,),
                ).fetchone()
                next_num = int((max_row["m"] if max_row and max_row["m"] is not None else 0)) + 1

                # Resolver proveedor específico de ESTA paleta (soporta varios proveedores simultáneos en la misma línea: PROPET + AMCOR + EIC)
                req_prov = _clean_str(data.get("proveedor_detectado") or "", 20).upper()
                req_prov_otro = _clean_str(data.get("proveedor_otro_detectado") or "", 60)
                parsed_prov = _clean_str(parsed.get("proveedor_detectado") or "", 20).upper()
                parsed_prov_otro = _clean_str(parsed.get("proveedor_otro_detectado") or "", 60)

                if req_prov in ("AMCOR", "OTRO"):
                    pal_prov = req_prov
                    pal_prov_otro = req_prov_otro if req_prov == "OTRO" else ""
                elif req_prov in ("PROPET", "PRY"):
                    pal_prov = "OTRO"
                    pal_prov_otro = "PROPET"
                elif req_prov in ("EIC", "ENVASES INDUSTRIALES DEL CENTRO"):
                    pal_prov = "OTRO"
                    pal_prov_otro = "ENVASES INDUSTRIALES DEL CENTRO"
                elif parsed_prov in ("AMCOR", "OTRO"):
                    pal_prov = parsed_prov
                    pal_prov_otro = parsed_prov_otro if parsed_prov == "OTRO" else ""
                elif sap_entry.get("proveedor_envase"):
                    pal_prov = str(sap_entry.get("proveedor_envase")).upper()
                    pal_prov_otro = str(sap_entry.get("proveedor_otro") or "") if pal_prov == "OTRO" else ""
                elif pref in ("LT", "VL") and codigo_bull.startswith("G"):
                    pal_prov = "AMCOR"
                    pal_prov_otro = ""
                else:
                    pal_prov = str(hoja.get("proveedor_envase") or "AMCOR").upper()
                    pal_prov_otro = str(hoja.get("proveedor_otro") or "") if pal_prov == "OTRO" else ""

                if not lote_sap:
                    lote_sap = build_lote_sap(fecha_prod, pal_prov, pal_prov_otro)

                if not lote_sap:
                    prev_lote_row = conn.execute(
                        "SELECT lote_sap FROM cuaderno_registros WHERE hoja_id = ? AND lote_sap != '' ORDER BY num_item DESC LIMIT 1",
                        (hoja_id,),
                    ).fetchone()
                    if prev_lote_row:
                        lote_sap = prev_lote_row["lote_sap"] or ""

                if foto_etiqueta_raw:
                    foto_etiqueta, foto_etiqueta_thumb, _foto_size, store_err = store_cuaderno_label_photo(
                        reg_id, fecha, linea, foto_etiqueta_raw
                    )
                    if store_err:
                        return jsonify({"error": store_err}), 400

                now_s = _now_iso()
                conn.execute(
                    """
                    INSERT INTO cuaderno_registros (
                        id, hoja_id, num_item, lote_sap, hora_desp, prefijo_proveedor, codigo_bull,
                        fecha_prod, hora_prod, observacion, raw_barcode, foto_etiqueta, foto_etiqueta_thumb,
                        cantidad, operador_proveedor, material_sap, created_at, created_by
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        reg_id,
                        hoja_id,
                        next_num,
                        lote_sap,
                        hora_desp,
                        pref,
                        codigo_bull,
                        fecha_prod,
                        hora_prod,
                        observacion,
                        raw_barcode,
                        foto_etiqueta,
                        foto_etiqueta_thumb,
                        cantidad,
                        operador_proveedor,
                        material_sap_reg,
                        now_s,
                        actor,
                    ),
                )
                new_sap = material_sap_reg if (material_sap_reg and not hoja.get("material_sap")) else (hoja.get("material_sap") or "")
                new_fac = hoja.get("facilitador") or (actor if actor and actor != "Sistema" else "")
                conn.execute(
                    "UPDATE cuaderno_hojas SET material_sap = ?, facilitador = ?, updated_at = ?, updated_by = ? WHERE id = ?",
                    (new_sap, new_fac, now_s, actor, hoja_id),
                )
                _invalidate_hoja_signatures(conn, hoja_id, actor, ip=ip_cliente(), ruta=request.path)
                payload = build_cuaderno_payload(conn, fecha, linea, turno, actor)

        _broadcast_sheet(payload)
        payload["registro_creado_id"] = reg_id
        if linea != orig_linea:
            payload["redirigido_desde_linea"] = orig_linea
        return jsonify(payload), 201

    @bp.route("/api/cuaderno/registros/<reg_id>", methods=["PATCH"])
    def api_edit_registro(reg_id: str):
        ensure_ready_fn()
        if not is_valid_op_id(reg_id):
            return jsonify({"error": "ID de registro inválido."}), 400
        data = request.get_json(silent=True) or {}
        actor = actor_fn(data)
        rol = str(((session.get("user") or {}).get("rol")) or "").strip().lower()

        with db_lock:
            with get_db() as conn:
                reg = conn.execute("SELECT * FROM cuaderno_registros WHERE id = ?", (reg_id,)).fetchone()
                if not reg:
                    return jsonify({"error": "Registro de paleta no encontrado."}), 404
                if rol == "escaner" and (not (reg["created_by"] or "").strip() or reg["created_by"] != actor):
                    return jsonify({"error": "Solo un supervisor puede editar registros cargados por otro usuario."}), 403

                hoja = conn.execute("SELECT * FROM cuaderno_hojas WHERE id = ?", (reg["hoja_id"],)).fetchone()
                if not hoja:
                    return jsonify({"error": "Hoja asociada no encontrada."}), 404
                if rol == "escaner" and (hoja["fecha"] != _today_ymd() or hoja["turno"] != _infer_current_turno()):
                    return jsonify({"error": "No puedes editar registros de turnos ya cerrados.", "turno_bloqueado": True}), 403

                pref = _normalize_prefix(data.get("prefijo_proveedor", reg["prefijo_proveedor"]), "LT")
                bull_raw = _clean_str(data.get("codigo_bull", reg["codigo_bull"]), 20)
                codigo_bull = _clean_bull_code(bull_raw)
                if not codigo_bull:
                    return jsonify({"error": "El código Bull no puede quedar vacío."}), 400
                dup_msg = _find_duplicate_bull_error(conn, codigo_bull, hoja["fecha"], hoja["linea"], hoja["turno"], exclude_reg_id=reg_id)
                if dup_msg:
                    return jsonify({"error": dup_msg, "duplicado": True}), 409

                lote_sap = _clean_str(data.get("lote_sap", reg["lote_sap"]), 40)
                hora_desp = _clean_str(data.get("hora_desp", reg["hora_desp"]), 16)
                fecha_prod = _clean_str(data.get("fecha_prod", reg["fecha_prod"]), 20)
                hora_prod = _clean_str(data.get("hora_prod", reg["hora_prod"]), 16)
                if not lote_sap and fecha_prod:
                    lote_sap = build_lote_sap(fecha_prod, hoja["proveedor_envase"] or "AMCOR", hoja["proveedor_otro"] or "")
                observacion = _clean_str(data.get("observacion", reg["observacion"]), 180)
                reg_keys = reg.keys() if hasattr(reg, "keys") else []
                cantidad = _clean_str(data.get("cantidad", reg["cantidad"] if "cantidad" in reg_keys else ""), 12)
                operador_proveedor = _clean_str(
                    data.get("operador_proveedor", reg["operador_proveedor"] if "operador_proveedor" in reg_keys else ""), 40
                ).upper()
                material_sap_reg = _clean_str(data.get("material_sap", reg["material_sap"] if "material_sap" in reg_keys else ""), 30)

                conn.execute(
                    """
                    UPDATE cuaderno_registros
                    SET lote_sap = ?, hora_desp = ?, prefijo_proveedor = ?, codigo_bull = ?,
                        fecha_prod = ?, hora_prod = ?, observacion = ?,
                        cantidad = ?, operador_proveedor = ?, material_sap = ?
                    WHERE id = ?
                    """,
                    (
                        lote_sap, hora_desp, pref, codigo_bull, fecha_prod, hora_prod, observacion,
                        cantidad, operador_proveedor, material_sap_reg, reg_id,
                    ),
                )
                conn.execute(
                    "UPDATE cuaderno_hojas SET updated_at = ?, updated_by = ? WHERE id = ?",
                    (_now_iso(), actor, hoja["id"]),
                )
                _invalidate_hoja_signatures(conn, hoja["id"], actor, ip=ip_cliente(), ruta=request.path)
                payload = build_cuaderno_payload(conn, hoja["fecha"], hoja["linea"], hoja["turno"], actor)

        _broadcast_sheet(payload)
        return jsonify(payload)

    @bp.route("/api/cuaderno/registros/<reg_id>", methods=["DELETE"])
    def api_delete_registro(reg_id: str):
        ensure_ready_fn()
        if not is_valid_op_id(reg_id):
            return jsonify({"error": "ID de registro inválido."}), 400
        actor = actor_fn(None)
        rol = str(((session.get("user") or {}).get("rol")) or "").strip().lower()

        with db_lock:
            with get_db() as conn:
                reg = conn.execute("SELECT * FROM cuaderno_registros WHERE id = ?", (reg_id,)).fetchone()
                if not reg:
                    return jsonify({"error": "Registro no encontrado."}), 404
                if rol == "escaner" and (not (reg["created_by"] or "").strip() or reg["created_by"] != actor):
                    return jsonify({"error": "Solo un supervisor puede eliminar paletas registradas por otro operador."}), 403

                hoja = conn.execute("SELECT * FROM cuaderno_hojas WHERE id = ?", (reg["hoja_id"],)).fetchone()
                if rol == "escaner" and hoja and (hoja["fecha"] != _today_ymd() or hoja["turno"] != _infer_current_turno()):
                    return jsonify({"error": "No puedes eliminar registros de turnos ya cerrados.", "turno_bloqueado": True}), 403
                conn.execute("DELETE FROM cuaderno_registros WHERE id = ?", (reg_id,))
                with _tag_photo_lock:
                    _tag_photo_cache.pop(reg_id, None)
                reg_thumb_del = reg["foto_etiqueta_thumb"] if "foto_etiqueta_thumb" in reg.keys() else ""
                delete_cuaderno_label_photo(reg["foto_etiqueta"] or "", reg_thumb_del or "")
                _reindex_hoja_items(conn, reg["hoja_id"])
                if not hoja:
                    invalidate_cuaderno_cache()
                    return jsonify({"ok": True})
                conn.execute(
                    "UPDATE cuaderno_hojas SET updated_at = ?, updated_by = ? WHERE id = ?",
                    (_now_iso(), actor, hoja["id"]),
                )
                _invalidate_hoja_signatures(conn, hoja["id"], actor, ip=ip_cliente(), ruta=request.path)
                payload = build_cuaderno_payload(conn, hoja["fecha"], hoja["linea"], hoja["turno"], actor)

        _broadcast_sheet(payload)
        return jsonify(payload)

    @bp.route("/api/cuaderno/registros/<reg_id>/foto", methods=["GET"])
    def api_get_registro_foto(reg_id: str):
        if not is_valid_op_id(reg_id):
            return jsonify({"error": "ID inválido."}), 400
        req_v = (request.args.get("v") or "").strip()
        want_thumb = (request.args.get("size") or "").strip().lower() == "thumb"
        if not want_thumb:
            with _tag_photo_lock:
                cached = _tag_photo_cache.get(reg_id)
        else:
            cached = None
        if not cached or (req_v and cached[0] != req_v):
            ensure_ready_fn()
            with get_db() as conn:
                row = conn.execute(
                    "SELECT foto_etiqueta, foto_etiqueta_thumb FROM cuaderno_registros WHERE id = ?",
                    (reg_id,),
                ).fetchone()
            if not row or not (row["foto_etiqueta"] or "").strip():
                return jsonify({"error": "Foto no disponible."}), 404
            raw_main = (row["foto_etiqueta"] or "").strip()
            raw_thumb = (row["foto_etiqueta_thumb"] or "").strip() if "foto_etiqueta_thumb" in row.keys() else ""
            chosen = (raw_thumb if (want_thumb and raw_thumb) else raw_main)
            if chosen.startswith("https://"):
                sb_origin = get_supabase_storage_origin()
                if sb_origin and chosen.startswith(f"{sb_origin}/storage/v1/object/public/"):
                    return redirect(chosen, code=302)
                return jsonify({"error": "Origen de foto no autorizado."}), 403
            if chosen.startswith("local://cuaderno/"):
                img_bytes = read_local_cuaderno_photo(chosen)
                if not img_bytes:
                    return jsonify({"error": "Foto no disponible."}), 404
                ver_hash = hashlib.sha1(raw_main.encode("utf-8")).hexdigest()[:12]
                etag = f'"bullfoto-{reg_id}-{"t" if want_thumb else "f"}-{ver_hash}"'
                if etag_matches(request.headers.get("If-None-Match"), etag):
                    resp = Response(status=304)
                    resp.headers["ETag"] = etag
                    return resp
                resp = Response(img_bytes, mimetype="image/webp")
                resp.headers["ETag"] = etag
                resp.headers["Cache-Control"] = "private, max-age=31536000, immutable" if req_v == ver_hash else "private, no-cache"
                return resp
            ver = _cache_tag_photo(reg_id, raw_main)
            if not ver:
                return jsonify({"error": "Foto inválida."}), 404
            with _tag_photo_lock:
                cached = _tag_photo_cache.get(reg_id)
        if not cached:
            return jsonify({"error": "Foto no disponible."}), 404
        ver_hash, mime, img_bytes, etag = cached
        if etag_matches(request.headers.get("If-None-Match"), etag):
            resp = Response(status=304)
            resp.headers["ETag"] = etag
            return resp
        resp = Response(img_bytes, mimetype=mime)
        resp.headers["ETag"] = etag
        resp.headers["Cache-Control"] = "private, max-age=31536000, immutable" if req_v == ver_hash else "private, no-cache"
        return resp

    @bp.route("/api/cuaderno/exportar", methods=["GET"])
    def api_exportar_excel():
        ensure_ready_fn()
        params, err = _resolve_params()
        if err or not params:
            return jsonify({"error": err}), 400
        fecha, linea, turno = params
        scope = (request.args.get("scope") or "hoja").strip().lower()
        with get_db() as conn:
            raw_xlsx, fname = generate_cuaderno_excel_bytes(conn, fecha, linea, turno, scope=scope)

        etag = compute_etag(raw_xlsx, prefix="fo003")
        if etag_matches(request.headers.get("If-None-Match"), etag):
            resp = Response(status=304)
            resp.headers["ETag"] = etag
            return resp
        resp = send_file(
            io.BytesIO(raw_xlsx),
            as_attachment=True,
            download_name=fname,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        resp.headers["ETag"] = etag
        resp.headers["Cache-Control"] = "private, no-cache, must-revalidate"
        return resp

    @bp.route("/api/cuaderno/importar", methods=["POST"])
    def api_importar_excel():
        ensure_ready_fn()
        modo = str(request.form.get("modo") or request.args.get("modo") or "agregar").strip().lower()
        if modo not in ("agregar", "reemplazar"):
            modo = "agregar"
        form_dict = {
            "fecha": request.form.get("fecha"),
            "linea": request.form.get("linea"),
            "turno": request.form.get("turno"),
        }
        params, err = _resolve_params(form_dict)
        if err or not params:
            return jsonify({"error": err}), 400
        fecha, linea, turno = params
        actor = actor_fn(None)

        if "file" not in request.files or not request.files["file"].filename:
            return jsonify({"error": "Selecciona un archivo Excel (.xlsx) o CSV para importar."}), 400
        f_obj = request.files["file"]
        fname = f_obj.filename or ""
        raw_bytes = f_obj.read()
        ok_f, err_f = validar_archivo_importacion(fname, raw_bytes)
        if not ok_f:
            return jsonify({"error": err_f or "Archivo inválido."}), 400

        try:
            rows_in = parse_imported_cuaderno_rows(fname, raw_bytes, target_sheet=f"{linea}_{turno}")
        except Exception:
            return jsonify({"error": "No se pudo leer el archivo. Verifica que sea un .xlsx o .csv válido."}), 400

        if not rows_in:
            return jsonify({"error": "No se encontraron filas válidas de consumo de envases en el archivo."}), 400

        with db_lock:
            with get_db() as conn:
                hoja, _ = _ensure_or_load_hoja(conn, fecha, linea, turno, actor)
                hoja_id = hoja["id"]
                if modo == "reemplazar":
                    conn.execute("DELETE FROM cuaderno_registros WHERE hoja_id = ?", (hoja_id,))
                    next_num = 1
                else:
                    m_row = conn.execute(
                        "SELECT COALESCE(MAX(num_item), 0) AS m FROM cuaderno_registros WHERE hoja_id = ?",
                        (hoja_id,),
                    ).fetchone()
                    next_num = int((m_row["m"] if m_row and m_row["m"] is not None else 0)) + 1

                now_s = _now_iso()
                batch_rows = []
                for item in rows_in[:500]:
                    batch_rows.append(
                        (
                            uuid.uuid4().hex[:12],
                            hoja_id,
                            next_num,
                            item["lote_sap"],
                            item["hora_desp"],
                            item["prefijo_proveedor"],
                            item["codigo_bull"],
                            item["fecha_prod"],
                            item["hora_prod"],
                            item["observacion"],
                            "",
                            "",
                            now_s,
                            actor,
                        )
                    )
                    next_num += 1

                if batch_rows:
                    conn.executemany(
                        """
                        INSERT INTO cuaderno_registros (
                            id, hoja_id, num_item, lote_sap, hora_desp, prefijo_proveedor, codigo_bull,
                            fecha_prod, hora_prod, observacion, raw_barcode, foto_etiqueta, created_at, created_by
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        batch_rows,
                    )
                conn.execute(
                    "UPDATE cuaderno_hojas SET updated_at = ?, updated_by = ? WHERE id = ?",
                    (now_s, actor, hoja_id),
                )
                _invalidate_hoja_signatures(conn, hoja_id, actor, ip=ip_cliente(), ruta=request.path)
                payload = build_cuaderno_payload(conn, fecha, linea, turno, actor)

        _broadcast_sheet(payload)
        payload["importados"] = len(batch_rows)
        return jsonify(payload)

    @bp.route("/api/cuaderno/mi-firma", methods=["GET"])
    def api_get_mi_firma():
        ensure_ready_fn()
        user = session.get("user") or {}
        uid = str(user.get("id") or "").strip()
        if not uid:
            return jsonify({"has_firma": False, "firma_png": ""})
        with get_db() as conn:
            sig = get_user_signature(conn, uid)
            if not sig and user.get("nombre"):
                _, sig = _get_supervisor_signature(conn, str(user.get("nombre") or ""))
        return jsonify({"has_firma": bool(sig), "firma_png": sig})

    @bp.route("/api/cuaderno/mi-firma", methods=["POST"])
    def api_save_mi_firma():
        ensure_ready_fn()
        user = session.get("user") or {}
        uid = str(user.get("id") or "").strip()
        if not uid:
            return jsonify({"error": "Debes iniciar sesión con un usuario válido para guardar tu firma."}), 401
        data = request.get_json(silent=True) or {}
        norm_png, err_png = _normalize_signature_png_data_url(data.get("firma_png") or "")
        if err_png or not norm_png:
            return jsonify({"error": err_png or "Firma inválida."}), 400
        actor = actor_fn(data)
        with db_lock:
            with get_db() as conn:
                set_user_signature(conn, uid, norm_png)
                registrar_auditoria(
                    evento="FIRMA_USUARIO_ACTUALIZADA",
                    usuario=actor,
                    rol=str(user.get("rol") or ""),
                    ip=ip_cliente(),
                    ruta=request.path,
                    metodo="POST",
                    detalle=f"Usuario {user.get('username') or uid} guardó su firma digital predeterminada.",
                )
        return jsonify({"ok": True, "has_firma": True, "firma_png": norm_png})

    @bp.route("/api/cuaderno/mi-firma", methods=["DELETE"])
    def api_delete_mi_firma():
        ensure_ready_fn()
        user = session.get("user") or {}
        uid = str(user.get("id") or "").strip()
        if not uid:
            return jsonify({"error": "Sesión inválida."}), 401
        actor = actor_fn(None)
        with db_lock:
            with get_db() as conn:
                set_user_signature(conn, uid, "")
                registrar_auditoria(
                    evento="FIRMA_USUARIO_ELIMINADA",
                    usuario=actor,
                    rol=str(user.get("rol") or ""),
                    ip=ip_cliente(),
                    ruta=request.path,
                    metodo="DELETE",
                    detalle=f"Usuario {user.get('username') or uid} eliminó su firma digital guardada.",
                )
        return jsonify({"ok": True, "has_firma": False, "firma_png": ""})

    @bp.route("/api/cuaderno/pendientes-firma", methods=["GET"])
    def api_pendientes_firma():
        ensure_ready_fn()
        fecha_req = str(request.args.get("fecha") or "").strip()
        today_now = _today_ymd()
        fecha = fecha_req if (fecha_req and validar_fecha_logica(fecha_req)[0]) else today_now
        cache_key = f"pend:{fecha}:{plant_now().strftime('%Y-%m-%d_%H:%M')}"
        hit, payload, _etag = _cuaderno_cache.get(cache_key)
        if hit and payload is not None:
            return jsonify(payload)
        ver_before = _cuaderno_cache.version
        with get_db() as conn:
            pendientes = _get_pendientes_firma_dia(conn, fecha)
        payload = {
            "fecha": fecha,
            "today": today_now,
            "turno_actual": _infer_current_turno(),
            "pendientes": pendientes,
            "total_pendientes": len(pendientes),
        }
        _cuaderno_cache.set_if_version(cache_key, payload, expected_version=ver_before, etag="", ttl_s=15.0)
        return jsonify(payload)

    @bp.route("/api/cuaderno/firmas-supervisores", methods=["GET"])
    def api_get_firmas_supervisores():
        ensure_ready_fn()
        with get_db() as conn:
            items = _list_supervisores_con_firmas(conn, include_png=True)
        return jsonify({"supervisores": items})

    @bp.route("/api/cuaderno/firmas-supervisores", methods=["POST"])
    def api_save_firma_supervisor():
        ensure_ready_fn()
        user = session.get("user") or {}
        data = request.get_json(silent=True) or {}
        nombre = _clean_str(data.get("nombre") or "", 80)
        if not nombre:
            return jsonify({"error": "Selecciona o escribe el nombre del supervisor."}), 400
        puesto = _clean_str(data.get("puesto") or "", 60)
        norm_png, err_png = _normalize_signature_png_data_url(data.get("firma_png") or "")
        if err_png or not norm_png:
            return jsonify({"error": err_png or "Firma inválida."}), 400
        actor = actor_fn(data)
        with db_lock:
            with get_db() as conn:
                if not puesto:
                    row_op = conn.execute(
                        "SELECT puesto FROM operadores WHERE LOWER(nombre) = LOWER(?) LIMIT 1",
                        (nombre,),
                    ).fetchone()
                    if row_op and row_op["puesto"]:
                        puesto = _clean_str(row_op["puesto"], 60)
                _set_supervisor_signature(conn, nombre, puesto or "Supervisor", norm_png, actor)
                registrar_auditoria(
                    evento="FIRMA_SUPERVISOR_ACTUALIZADA",
                    usuario=actor,
                    rol=str(user.get("rol") or ""),
                    ip=ip_cliente(),
                    ruta=request.path,
                    metodo="POST",
                    detalle=f"Firma digital guardada para supervisor/facilitador '{nombre}'.",
                )
                items = _list_supervisores_con_firmas(conn, include_png=True)
        return jsonify({"ok": True, "nombre": nombre, "firma_png": norm_png, "supervisores": items})

    @bp.route("/api/cuaderno/firmas-supervisores", methods=["DELETE"])
    def api_delete_firma_supervisor():
        ensure_ready_fn()
        user = session.get("user") or {}
        data = request.get_json(silent=True) or {}
        nombre = _clean_str(data.get("nombre") or request.args.get("nombre") or "", 80)
        if not nombre:
            return jsonify({"error": "Indica el nombre del supervisor cuya firma deseas eliminar."}), 400
        actor = actor_fn(data)
        with db_lock:
            with get_db() as conn:
                _set_supervisor_signature(conn, nombre, "", "", actor)
                registrar_auditoria(
                    evento="FIRMA_SUPERVISOR_ELIMINADA",
                    usuario=actor,
                    rol=str(user.get("rol") or ""),
                    ip=ip_cliente(),
                    ruta=request.path,
                    metodo="DELETE",
                    detalle=f"Firma digital eliminada para supervisor/facilitador '{nombre}'.",
                )
                items = _list_supervisores_con_firmas(conn, include_png=True)
        return jsonify({"ok": True, "nombre": nombre, "supervisores": items})

    @bp.route("/api/cuaderno/firmar", methods=["POST"])
    def api_firmar_hoja():
        ensure_ready_fn()
        user = session.get("user") or {}
        uid = str(user.get("id") or "").strip()
        data = request.get_json(silent=True) or {}
        params, err = _resolve_params(data)
        if err or not params:
            return jsonify({"error": err}), 400
        fecha, linea, turno = params

        tipo = str(data.get("tipo") or "facilitador").strip().lower()
        if tipo not in ("facilitador", "analista"):
            return jsonify({"error": "Tipo de firma inválido. Usa 'facilitador' o 'analista'."}), 400

        actor = actor_fn(data)
        # La firma siempre está estrictamente casada con el usuario de la sesión iniciada
        firmante_nombre = _clean_str(user.get("nombre") or user.get("username") or actor, 80) or actor
        raw_png = str(data.get("firma_png") or "").strip()
        guardar_como_mi_firma = bool(data.get("guardar_como_mi_firma"))

        if raw_png:
            sig_png, err_png = _normalize_signature_png_data_url(raw_png)
            if err_png or not sig_png:
                return jsonify({"error": err_png or "Imagen de firma inválida."}), 400
        else:
            sig_png = ""
            with get_db() as conn:
                if uid:
                    sig_png = get_user_signature(conn, uid)
                if not sig_png and firmante_nombre:
                    canon_name, sup_png = _get_supervisor_signature(conn, firmante_nombre)
                    if sup_png:
                        sig_png = sup_png
                        if canon_name:
                            firmante_nombre = canon_name
            if not sig_png:
                return jsonify({
                    "error": f"Tu usuario ({firmante_nombre}) aún no tiene una firma guardada. Dibújala o súbela ahora.",
                    "needs_signature": True,
                }), 400

        with db_lock:
            with get_db() as conn:
                if guardar_como_mi_firma and raw_png:
                    if uid:
                        set_user_signature(conn, uid, sig_png)
                    if firmante_nombre:
                        _set_supervisor_signature(conn, firmante_nombre, str(user.get("cargo") or "Supervisor"), sig_png, actor)
                hoja, _ = _ensure_or_load_hoja(conn, fecha, linea, turno, actor, create_if_missing=True)
                hoja_id = hoja["id"]
                regs = [
                    dict(r)
                    for r in conn.execute(
                        """
                        SELECT num_item, lote_sap, hora_desp, prefijo_proveedor, codigo_bull,
                               fecha_prod, hora_prod, observacion
                        FROM cuaderno_registros
                        WHERE hoja_id = ?
                        ORDER BY num_item ASC, created_at ASC
                        """,
                        (hoja_id,),
                    ).fetchall()
                ]
                sig_hash = _compute_hoja_signature_hash(hoja, regs)
                now_s = _now_iso()

                if tipo == "facilitador":
                    fac_name = firmante_nombre
                    conn.execute(
                        """
                        UPDATE cuaderno_hojas
                        SET facilitador = ?,
                            firma_facilitador_por = ?,
                            firma_facilitador_en = ?,
                            firma_facilitador_hash = ?,
                            firma_facilitador_img = ?,
                            firma_facilitador_invalida = 0,
                            updated_at = ?,
                            updated_by = ?
                        WHERE id = ?
                        """,
                        (fac_name, firmante_nombre, now_s, sig_hash, sig_png, now_s, actor, hoja_id),
                    )
                else:
                    ana_name = firmante_nombre
                    conn.execute(
                        """
                        UPDATE cuaderno_hojas
                        SET analista_calidad = ?,
                            firma_analista_por = ?,
                            firma_analista_en = ?,
                            firma_analista_hash = ?,
                            firma_analista_img = ?,
                            firma_analista_invalida = 0,
                            updated_at = ?,
                            updated_by = ?
                        WHERE id = ?
                        """,
                        (ana_name, firmante_nombre, now_s, sig_hash, sig_png, now_s, actor, hoja_id),
                    )

                registrar_auditoria(
                    evento="HOJA_FIRMADA",
                    usuario=actor,
                    rol=str(user.get("rol") or ""),
                    ip=ip_cliente(),
                    ruta=request.path,
                    metodo="POST",
                    detalle=f"Hoja {hoja_id} firmada como {tipo} por {firmante_nombre} (hash {sig_hash}, {len(regs)} paletas).",
                )
                payload = build_cuaderno_payload(conn, fecha, linea, turno, actor)

        _broadcast_sheet(payload)
        payload["firma_tipo"] = tipo
        payload["firma_hash"] = sig_hash
        payload["has_mi_firma"] = True if (guardar_como_mi_firma and uid) else None
        return jsonify(payload)

    return bp
