"""
storage_supabase.py — Optimización automática WebP (EXIF + 1400px + miniatura 480px)
y almacenamiento persistente en Supabase Storage REST API con validación Anti-SSRF
y fallback automático a disco local en desarrollo.

Solo se utiliza para las fotos de etiquetas escaneadas del Cuaderno Digital;
las imágenes existentes en BD (avatares de personal, firmas o registros previos en Base64)
permanecen intactas y 100% compatibles.
"""

from __future__ import annotations

import base64
import binascii
import io
import ipaddress
import logging
import os
import re
import socket
import urllib.error
import urllib.parse
import urllib.request
from typing import Dict, Optional, Tuple

try:
    from PIL import Image, ImageOps
except Exception:  # pragma: no cover
    Image = None  # type: ignore
    ImageOps = None  # type: ignore

logger = logging.getLogger("pizarra.storage")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOCAL_UPLOADS_ROOT = os.path.join(BASE_DIR, "uploads", "cuaderno")

_DATA_URL_RX = re.compile(r"^data:(image/(?:png|jpeg|jpg|webp));base64,([A-Za-z0-9+/=]+)$")
_SUPABASE_HOST_RX = re.compile(r"^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.supabase\.co$")
_SAFE_SEGMENT_RX = re.compile(r"^[A-Za-z0-9_-]{1,64}$")
_SAFE_BUCKET_RX = re.compile(r"^[a-z0-9][a-z0-9._-]{0,62}$")

# Límites de entrada para fotos crudas desde móvil antes de optimizar
MAX_RAW_LABEL_PHOTO_BYTES = 8 * 1024 * 1024  # 8 MB
MAX_RAW_LABEL_PIXEL_SIDE = 10_000
MAX_RAW_LABEL_TOTAL_PIXELS = 25_000_000

# Parámetros de salida optimizada en WebP
MAIN_MAX_WIDTH = 1400
MAIN_WEBP_QUALITY = 82
THUMB_MAX_WIDTH = 480
THUMB_WEBP_QUALITY = 76
CACHE_CONTROL_IMMUTABLE = "max-age=31536000"
STORAGE_TIMEOUT_S = 15


def _is_forbidden_ip(ip_obj: ipaddress._BaseAddress) -> bool:
    return bool(
        ip_obj.is_private
        or ip_obj.is_loopback
        or ip_obj.is_link_local
        or ip_obj.is_multicast
        or ip_obj.is_reserved
        or ip_obj.is_unspecified
    )


def validate_supabase_url(raw_url: str, resolve_dns: bool = True) -> Tuple[bool, str]:
    """
    Valida estrictamente que SUPABASE_URL sea https://*.supabase.co
    y bloquea IPs privadas/reservadas (Anti-SSRF).
    """
    url = (raw_url or "").strip().rstrip("/")
    if not url or len(url) > 256:
        return False, "SUPABASE_URL vacío o demasiado largo."

    parsed = urllib.parse.urlparse(url)
    if parsed.scheme.lower() != "https":
        return False, "SUPABASE_URL debe usar HTTPS."
    if parsed.username or parsed.password:
        return False, "SUPABASE_URL no puede incluir credenciales embebidas."
    if parsed.port not in (None, 443):
        return False, "SUPABASE_URL solo permite el puerto HTTPS estándar (443)."
    if parsed.path not in ("", "/") or parsed.query or parsed.fragment:
        return False, "SUPABASE_URL debe contener solo el origen base (https://<proyecto>.supabase.co)."

    host = (parsed.hostname or "").strip().lower()
    if not host or not _SUPABASE_HOST_RX.match(host):
        return False, "SUPABASE_URL debe pertenecer al dominio https://*.supabase.co."

    try:
        ip_lit = ipaddress.ip_address(host)
        if _is_forbidden_ip(ip_lit):
            return False, "IP privada o reservada bloqueada (Anti-SSRF)."
    except ValueError:
        pass

    if resolve_dns:
        try:
            infos = socket.getaddrinfo(host, 443, type=socket.SOCK_STREAM)
            if not infos:
                return False, "No se pudo resolver DNS para SUPABASE_URL."
            for _fam, _type, _proto, _canon, sockaddr in infos:
                ip_res = ipaddress.ip_address(sockaddr[0])
                if _is_forbidden_ip(ip_res):
                    return False, "SUPABASE_URL resuelve a una IP privada o reservada (Anti-SSRF)."
        except OSError:
            return False, "No se pudo resolver el host de SUPABASE_URL."

    return True, f"https://{host}"


def get_supabase_storage_config() -> Tuple[str, str, str]:
    """Devuelve (supabase_url, storage_key, bucket) desde variables de entorno."""
    url = (os.environ.get("SUPABASE_URL") or "").strip().rstrip("/")
    key = (
        os.environ.get("SUPABASE_STORAGE_KEY")
        or os.environ.get("SUPABASE_SERVICE_ROLE_KEY")
        or ""
    ).strip()
    bucket = (os.environ.get("SUPABASE_STORAGE_BUCKET") or "cuaderno-etiquetas").strip()
    return url, key, bucket


def get_supabase_storage_origin() -> str:
    """
    Devuelve el origen validado (https://<proyecto>.supabase.co) para CSP img-src
    sin bloquear en DNS durante el renderizado de respuestas HTTP.
    """
    url, _key, _bucket = get_supabase_storage_config()
    if not url:
        return ""
    ok, normalized = validate_supabase_url(url, resolve_dns=False)
    return normalized if ok else ""


def is_supabase_storage_configured() -> bool:
    url, key, bucket = get_supabase_storage_config()
    return bool(url and key and bucket and _SAFE_BUCKET_RX.match(bucket))


def build_supabase_auth_headers(api_key: str) -> Dict[str, str]:
    """
    Construye cabeceras compatibles con ambos formatos de claves de Supabase:
    - Claves nuevas (`sb_secret_...`): SOLO cabecera `apikey` (sin `Authorization: Bearer`).
    - Claves legacy JWT (`eyJ...`): `apikey` y `Authorization: Bearer <key>`.
    """
    clean_key = (api_key or "").strip()
    if clean_key.startswith("sb_secret_"):
        return {"apikey": clean_key}
    return {
        "apikey": clean_key,
        "Authorization": f"Bearer {clean_key}",
    }


def _verify_image_magic_bytes(fmt: str, raw_bytes: bytes) -> Tuple[bool, Optional[str]]:
    if fmt == "png":
        if not raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
            return False, "Magic bytes inválidos para imagen PNG."
    elif fmt in ("jpeg", "jpg"):
        if not raw_bytes.startswith(b"\xff\xd8\xff"):
            return False, "Magic bytes inválidos para imagen JPEG."
    elif fmt == "webp":
        if len(raw_bytes) < 12 or raw_bytes[:4] != b"RIFF" or raw_bytes[8:12] != b"WEBP":
            return False, "Magic bytes inválidos para imagen WEBP."
    else:
        return False, "Formato de imagen no permitido. Solo PNG, JPG o WEBP."
    return True, None


def decode_and_validate_label_data_url(raw_data_url: str) -> Tuple[Optional[bytes], Optional[str]]:
    """Valida data:image/(png|jpeg|jpg|webp) verificando MIME, magic bytes y tamaño máximo."""
    s = (raw_data_url or "").strip()
    if not s:
        return None, None
    # Límite aproximado en caracteres base64 (~1.37x de 8 MB)
    if len(s) > int(MAX_RAW_LABEL_PHOTO_BYTES * 1.4) + 128:
        return None, "La foto de etiqueta excede el tamaño máximo permitido (8 MB)."
    m = _DATA_URL_RX.match(s)
    if not m:
        return None, "Formato de foto inválido. Solo se permiten PNG, JPG o WEBP."
    mime = m.group(1).lower()
    fmt = mime.split("/", 1)[1]
    try:
        raw_bytes = base64.b64decode(m.group(2), validate=True)
    except (binascii.Error, ValueError):
        return None, "Datos base64 de imagen inválidos."
    if not raw_bytes or len(raw_bytes) > MAX_RAW_LABEL_PHOTO_BYTES:
        return None, "La foto decodificada excede el tamaño máximo permitido (8 MB)."

    ok_magic, err_magic = _verify_image_magic_bytes(fmt, raw_bytes)
    if not ok_magic:
        return None, err_magic
    return raw_bytes, None


def _resize_by_max_width(img: "Image.Image", max_width: int) -> "Image.Image":
    w, h = img.size
    if w <= max_width:
        return img.copy()
    ratio = max_width / float(w)
    new_h = max(1, int(round(h * ratio)))
    return img.resize((max_width, new_h), Image.Resampling.LANCZOS)


def optimize_label_image_bytes(raw_bytes: bytes) -> Tuple[Optional[bytes], Optional[bytes], Optional[str]]:
    """
    Optimiza una foto de etiqueta:
    1. Corrige orientación EXIF (fotos verticales desde móvil).
    2. Redimensiona proporcionalmente a máx. 1400px de ancho (principal) y 480px (miniatura).
    3. Convierte y comprime a WebP (82% principal, 76% miniatura).
    """
    if Image is None:
        return None, None, "Pillow no está disponible para optimizar imágenes."

    prev_limit = Image.MAX_IMAGE_PIXELS
    try:
        Image.MAX_IMAGE_PIXELS = MAX_RAW_LABEL_TOTAL_PIXELS
        with Image.open(io.BytesIO(raw_bytes)) as probe_img:
            pw, ph = probe_img.size
            if (
                pw <= 0
                or ph <= 0
                or pw > MAX_RAW_LABEL_PIXEL_SIDE
                or ph > MAX_RAW_LABEL_PIXEL_SIDE
                or (pw * ph) > MAX_RAW_LABEL_TOTAL_PIXELS
            ):
                return None, None, "Las dimensiones de la imagen exceden el límite permitido."

        with Image.open(io.BytesIO(raw_bytes)) as img:
            if ImageOps is not None:
                img = ImageOps.exif_transpose(img)
            if img.mode in ("RGBA", "LA", "P"):
                rgba = img.convert("RGBA")
                bg = Image.new("RGB", rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[3])
                img = bg
            elif img.mode != "RGB":
                img = img.convert("RGB")

            main_img = _resize_by_max_width(img, MAIN_MAX_WIDTH)
            thumb_img = _resize_by_max_width(main_img, THUMB_MAX_WIDTH)

            main_buf = io.BytesIO()
            main_img.save(main_buf, format="WEBP", quality=MAIN_WEBP_QUALITY, method=6)
            main_bytes = main_buf.getvalue()

            thumb_buf = io.BytesIO()
            thumb_img.save(thumb_buf, format="WEBP", quality=THUMB_WEBP_QUALITY, method=6)
            thumb_bytes = thumb_buf.getvalue()

            return main_bytes, thumb_bytes, None
    except Exception:
        return None, None, "Imagen corrupta o no se pudo procesar."
    finally:
        Image.MAX_IMAGE_PIXELS = prev_limit


def _upload_bytes_to_supabase(
    base_url: str,
    api_key: str,
    bucket: str,
    object_path: str,
    data: bytes,
    content_type: str = "image/webp",
) -> str:
    encoded_path = urllib.parse.quote(object_path.lstrip("/"), safe="/")
    endpoint = f"{base_url}/storage/v1/object/{bucket}/{encoded_path}"
    headers = build_supabase_auth_headers(api_key)
    headers.update(
        {
            "Content-Type": content_type,
            "x-upsert": "true",
            "Cache-Control": CACHE_CONTROL_IMMUTABLE,
        }
    )
    req = urllib.request.Request(endpoint, data=data, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=STORAGE_TIMEOUT_S) as resp:
        status = getattr(resp, "status", 200)
        if status < 200 or status >= 300:
            raise RuntimeError(f"Supabase Storage respondió HTTP {status}")
    return f"{base_url}/storage/v1/object/public/{bucket}/{encoded_path}"


def _write_local_fallback(rel_path: str, data: bytes) -> str:
    clean_rel = rel_path.lstrip("/").replace("\\", "/")
    abs_path = os.path.abspath(os.path.join(LOCAL_UPLOADS_ROOT, clean_rel))
    root_abs = os.path.abspath(LOCAL_UPLOADS_ROOT)
    if os.path.commonpath([root_abs, abs_path]) != root_abs:
        raise ValueError("Ruta local fuera del directorio de uploads.")
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)
    with open(abs_path, "wb") as fh:
        fh.write(data)
    return f"local://cuaderno/{clean_rel}"


def read_local_cuaderno_photo(ref: str) -> Optional[bytes]:
    """Lee un archivo guardado en el fallback local `local://cuaderno/...` de forma segura."""
    s = (ref or "").strip()
    if not s.startswith("local://cuaderno/"):
        return None
    rel = s[len("local://cuaderno/") :].lstrip("/").replace("\\", "/")
    if not rel or ".." in rel.split("/"):
        return None
    root_abs = os.path.abspath(LOCAL_UPLOADS_ROOT)
    abs_path = os.path.abspath(os.path.join(root_abs, rel))
    if os.path.commonpath([root_abs, abs_path]) != root_abs:
        return None
    if not os.path.isfile(abs_path):
        return None
    try:
        with open(abs_path, "rb") as fh:
            return fh.read()
    except OSError:
        return None


def store_cuaderno_label_photo(
    reg_id: str,
    fecha: str,
    linea: str,
    raw_data_url: str,
) -> Tuple[str, str, int, Optional[str]]:
    """
    Valida, optimiza (EXIF + WebP 1400px + miniatura 480px) y guarda la foto de etiqueta:
    - Si SUPABASE_URL + SUPABASE_STORAGE_KEY están configurados y pasan validación Anti-SSRF,
      sube ambas versiones a Supabase Storage y devuelve sus URLs públicas.
    - Si no están configurados (desarrollo local) o falla el envío remoto, hace fallback
      automático a disco local (`local://cuaderno/...`).

    Retorna: (main_ref, thumb_ref, main_size_bytes, error_msg)
    """
    if not (raw_data_url or "").strip():
        return "", "", 0, None

    raw_bytes, err = decode_and_validate_label_data_url(raw_data_url)
    if err or not raw_bytes:
        return "", "", 0, err or "Foto de etiqueta inválida."

    main_bytes, thumb_bytes, opt_err = optimize_label_image_bytes(raw_bytes)
    if opt_err or not main_bytes or not thumb_bytes:
        return "", "", 0, opt_err or "No se pudo optimizar la foto de etiqueta."

    safe_reg = reg_id if _SAFE_SEGMENT_RX.match(reg_id or "") else "etiqueta"
    safe_linea = linea if _SAFE_SEGMENT_RX.match(linea or "") else "L1"
    ym_match = re.match(r"^(\d{4})-(\d{2})", (fecha or "").strip())
    year_s, month_s = (ym_match.group(1), ym_match.group(2)) if ym_match else ("sin-fecha", "00")

    rel_main = f"etiquetas/{year_s}/{month_s}/{safe_linea}/{safe_reg}.webp"
    rel_thumb = f"etiquetas/{year_s}/{month_s}/{safe_linea}/{safe_reg}_thumb.webp"

    if is_supabase_storage_configured():
        raw_url, api_key, bucket = get_supabase_storage_config()
        ok_url, clean_or_err = validate_supabase_url(raw_url, resolve_dns=True)
        if ok_url:
            try:
                main_url = _upload_bytes_to_supabase(clean_or_err, api_key, bucket, rel_main, main_bytes)
                thumb_url = _upload_bytes_to_supabase(clean_or_err, api_key, bucket, rel_thumb, thumb_bytes)
                return main_url, thumb_url, len(main_bytes), None
            except Exception as exc:
                logger.warning("Fallo subiendo etiqueta %s a Supabase Storage (%s); usando fallback local.", safe_reg, exc)
        else:
            logger.warning("SUPABASE_URL rechazada por validación Anti-SSRF (%s); usando fallback local.", clean_or_err)

    try:
        main_ref = _write_local_fallback(rel_main, main_bytes)
        thumb_ref = _write_local_fallback(rel_thumb, thumb_bytes)
        return main_ref, thumb_ref, len(main_bytes), None
    except Exception as exc:
        logger.warning("Fallo escribiendo fallback local para %s (%s); usando data URL WebP.", safe_reg, exc)
        b64_main = "data:image/webp;base64," + base64.b64encode(main_bytes).decode("ascii")
        b64_thumb = "data:image/webp;base64," + base64.b64encode(thumb_bytes).decode("ascii")
        return b64_main, b64_thumb, len(main_bytes), None


def delete_cuaderno_label_photo(main_ref: str, thumb_ref: str = "") -> None:
    """Elimina en best-effort los archivos de una foto de etiqueta al borrar el registro."""
    refs = [r.strip() for r in (main_ref, thumb_ref) if (r or "").strip()]
    if not refs:
        return

    raw_url, api_key, bucket = get_supabase_storage_config()
    sb_base = ""
    if is_supabase_storage_configured():
        ok_url, clean = validate_supabase_url(raw_url, resolve_dns=True)
        if ok_url:
            sb_base = clean

    for ref in refs:
        if ref.startswith("local://cuaderno/"):
            rel = ref[len("local://cuaderno/") :].lstrip("/").replace("\\", "/")
            if rel and ".." not in rel.split("/"):
                root_abs = os.path.abspath(LOCAL_UPLOADS_ROOT)
                abs_path = os.path.abspath(os.path.join(root_abs, rel))
                if os.path.commonpath([root_abs, abs_path]) == root_abs and os.path.isfile(abs_path):
                    try:
                        os.remove(abs_path)
                    except OSError:
                        pass
        elif sb_base and ref.startswith(f"{sb_base}/storage/v1/object/public/{bucket}/"):
            obj_path = ref[len(f"{sb_base}/storage/v1/object/public/{bucket}/") :]
            endpoint = f"{sb_base}/storage/v1/object/{bucket}/{obj_path}"
            headers = build_supabase_auth_headers(api_key)
            req = urllib.request.Request(endpoint, headers=headers, method="DELETE")
            try:
                with urllib.request.urlopen(req, timeout=STORAGE_TIMEOUT_S):
                    pass
            except Exception:
                pass
