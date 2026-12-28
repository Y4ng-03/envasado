"""
seguridad.py — Endurecimiento integral OWASP/SAST (Minalba / Polar)

Incluye:
  1. Autenticación obligatoria en tablero, APIs y stream SSE; rutas legales públicas (/terminos, /privacidad, /cookies).
  2. Clave secreta desde entorno (.env / Render) o archivo local protegido; cero secretos en código/navegador.
  3. Sesión con expiración absoluta, timeout de inactividad, rotación periódica de SID,
     cookies HttpOnly/SameSite=Lax/Secure, y /logout con Clear-Site-Data completo ("cookies", "storage", "cache").
  4. Rate limiting anti-spoofing (ProxyFix solo cuando TRUST_PROXY_COUNT > 0).
  5. Anti-CSRF estricto: Fetch Metadata (Sec-Fetch-Site) + Origin/Referer + token CSRF de sesión.
  6. Control de roles en servidor (RBAC) + anti-IDOR en rutas de recursos y trabajos.
  7. Validación estricta de tipos, rangos, fechas/timestamps, subida de archivos por magic bytes y anti-SSRF.
  8. Cabeceras CSP (nonce por petición), HSTS, COOP, CORP, Permissions-Policy, Referrer-Policy, X-Content-Type-Options, X-Frame-Options.
"""

import base64
import binascii
import hashlib
import io
import ipaddress
import os
import re
import secrets
import socket
import threading
import time
import zipfile
from collections import deque
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import urlparse, urlsplit

try:
    from PIL import Image as _PILImage
except Exception:
    _PILImage = None

try:
    import webauthn as _webauthn
    from webauthn.helpers import base64url_to_bytes, bytes_to_base64url, options_to_json
    from webauthn.helpers.structs import (
        AuthenticatorAttachment,
        AuthenticatorSelectionCriteria,
        PublicKeyCredentialDescriptor,
        ResidentKeyRequirement,
        UserVerificationRequirement,
    )
except Exception:  # pragma: no cover
    _webauthn = None
    base64url_to_bytes = None
    bytes_to_base64url = None
    options_to_json = None
    AuthenticatorAttachment = None
    AuthenticatorSelectionCriteria = None
    PublicKeyCredentialDescriptor = None
    ResidentKeyRequirement = None
    UserVerificationRequirement = None

from flask import (
    current_app,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    session,
    url_for,
)
from flask.sessions import SecureCookieSessionInterface
from flask_cors import CORS
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import generate_password_hash

from db_compat import (
    BASE_DIR,
    PASSWORD_HASH_METHOD,
    bump_user_session_version,
    delete_user_passkey,
    ensure_auth_tables_ready,
    flush_auditoria,
    get_db,
    get_passkey_with_user,
    get_user_auth_state,
    invalidate_user_auth_cache,
    list_passkey_ids_for_username,
    list_user_passkeys,
    registrar_auditoria,
    save_user_passkey,
    update_passkey_usage,
    verificar_usuario,
)
from observabilidad import record_timing
from storage_supabase import decode_and_validate_label_data_url, get_supabase_storage_origin

# ── Parámetros configurables mediante .env / Render Environment Variables ───────
SESION_MAX_S = max(300, int(os.environ.get("SESION_MAX_SEGUNDOS", 2 * 60 * 60)))
SESION_INACTIVA_S = max(300, min(SESION_MAX_S, int(os.environ.get("SESION_INACTIVA_SEGUNDOS", 60 * 60))))
SESION_ROTACION_S = max(120, int(os.environ.get("SESION_ROTACION_SEGUNDOS", 15 * 60)))

LOGIN_MAX_FALLOS_IP = int(os.environ.get("LOGIN_MAX_FALLOS_IP", 8))
LOGIN_MAX_FALLOS_USUARIO = int(os.environ.get("LOGIN_MAX_FALLOS_USUARIO", 15))
LOGIN_VENTANA_S = int(os.environ.get("LOGIN_VENTANA_SEGUNDOS", 300))
API_MAX_POR_MIN_IP = int(os.environ.get("API_MAX_POR_MIN_IP", 3000))
API_MAX_POR_MIN_USUARIO = int(os.environ.get("API_MAX_POR_MIN_USUARIO", 3000))
ESCRITURAS_MAX_POR_MIN_USUARIO = int(os.environ.get("ESCRITURAS_MAX_POR_MIN_USUARIO", 300))
BURST_VENTANA_S = max(1, int(os.environ.get("BURST_VENTANA_SEGUNDOS", 5)))
BURST_GET_MAX = max(10, int(os.environ.get("BURST_GET_MAX", 60)))
BURST_MUTACIONES_MAX = max(5, int(os.environ.get("BURST_MUTACIONES_MAX", 18)))
DEDUP_MUTACION_VENTANA_S = max(0.3, float(os.environ.get("DEDUP_MUTACION_VENTANA_S", "1.5")))
DEDUP_IDEMPOTENCY_VENTANA_S = max(2.0, float(os.environ.get("DEDUP_IDEMPOTENCY_VENTANA_S", "10.0")))

TRUST_PROXY_COUNT = int(os.environ.get("TRUST_PROXY_COUNT", "1" if os.environ.get("RENDER") else "0"))
TRUST_CLOUDFLARE = os.environ.get("TRUST_CLOUDFLARE", "").strip().lower() in ("1", "true", "yes")
CLOUDFLARE_ORIGIN_SECRET = os.environ.get("CLOUDFLARE_ORIGIN_SECRET", "").strip()
ENFORCE_CLOUDFLARE_ORIGIN = os.environ.get("ENFORCE_CLOUDFLARE_ORIGIN", "").strip().lower() in ("1", "true", "yes")
CANONICAL_PUBLIC_URL = os.environ.get("CANONICAL_PUBLIC_URL", "").strip().rstrip("/")

JSON_MAX_BYTES = 512 * 1024
JSON_MAX_BYTES_GRANDE = 10 * 1024 * 1024
MAX_UPLOAD_EXCEL_BYTES = 10 * 1024 * 1024
MAX_ZIP_UNCOMPRESSED_BYTES = 50 * 1024 * 1024
MAX_ZIP_ENTRIES = 500
MAX_FOTO_DECODED_BYTES = 350 * 1024
MAX_FOTO_PIXEL_SIDE = 4096
MAX_FOTO_TOTAL_PIXELS = 4_000_000
MAX_CAMPO_TEXTO = 4000
MAX_BUCKETS_MEMORIA = 2000
FECHA_MINIMA = date(2024, 1, 1)

RUTAS_JSON_GRANDES = (
    "/api/importar/preview",
    "/api/importar/aplicar",
    "/api/cuaderno/registros",
    "/api/cuaderno/importar",
    "/api/cuaderno/mi-firma",
    "/api/cuaderno/firmas-supervisores",
    "/api/cuaderno/firmar",
)
CAMPOS_BASE64_FOTO = {"foto_url", "foto_etiqueta", "firma_png"}
CAMPOS_NO_AUDITAR = {"foto_url", "foto_etiqueta", "firma_png", "password", "clave_actual", "clave_nueva", "confirmar_clave", "csrf_token"}
_PHOTO_DATA_URL_RE = re.compile(r"^data:image/(png|jpeg|jpg|webp);base64,([A-Za-z0-9+/=]+)$")
_OP_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,64}$")

ROLES_ADMIN = {"admin", "gerencia"}
ROLES_LINEAS = {"admin", "gerencia", "supervisor"}
ROLES_SUPERVISOR = {"admin", "gerencia", "supervisor", "supervision", "mantenimiento", "coordinador"}
ROLES_CUADERNO_ADMIN = {"admin", "gerencia", "supervisor", "supervision", "coordinador"}
ROLES_CUADERNO_ESCRITURA = {"admin", "gerencia", "supervisor", "supervision", "coordinador", "escaner"}
ROLES_PIZARRA_LECTURA = {"admin", "gerencia", "supervisor", "supervision", "mantenimiento", "coordinador", "tv"}
ROLES_PASSKEY = ROLES_CUADERNO_ESCRITURA | ROLES_PIZARRA_LECTURA


def allowed_tipos_for_role(rol: str) -> set:
    r = str(rol or "").strip().lower()
    if r in ("admin", "gerencia", "supervisor"):
        return {"operador", "supervision", "mantenimiento"}
    if r == "coordinador":
        return {"supervision", "mantenimiento"}
    if r == "supervision":
        return {"supervision"}
    if r == "mantenimiento":
        return {"mantenimiento"}
    return set()


def role_allows_tipo(rol: str, tipo_personal: str) -> bool:
    return str(tipo_personal or "operador").strip().lower() in allowed_tipos_for_role(rol)


PERMISOS = [
    ("POST", r"^/api/tablero/vaciar$", ROLES_ADMIN),
    ("POST", r"^/api/operadores/deduplicar$", ROLES_ADMIN),
    ("GET", r"^/api/auditoria$", ROLES_ADMIN),
    ("GET", r"^/api/usuarios$", ROLES_ADMIN),
    ("POST", r"^/api/usuarios$", ROLES_ADMIN),
    ("POST", r"^/api/usuarios/.+$", ROLES_ADMIN),
    ("PATCH", r"^/api/usuarios/.+$", ROLES_ADMIN),
    ("DELETE", r"^/api/usuarios/.+$", ROLES_ADMIN),
    ("DELETE", r"^/api/operadores/.+$", ROLES_ADMIN),
    ("GET", r"^/api/auth/passkeys$", ROLES_PASSKEY),
    ("POST", r"^/api/auth/passkeys/register/(options|verify)$", ROLES_PASSKEY),
    ("DELETE", r"^/api/auth/passkeys/.+$", ROLES_PASSKEY),
    ("POST", r"^/api/auth/cambiar-clave$", ROLES_PASSKEY),
    ("GET", r"^/api/(tablero|operadores|historial)(/.*)?$", ROLES_PIZARRA_LECTURA),
    ("GET", r"^/api/cuaderno/exportar$", ROLES_CUADERNO_ADMIN),
    ("POST", r"^/api/cuaderno/importar$", ROLES_CUADERNO_ADMIN),
    ("GET", r"^/api/cuaderno/mi-firma$", ROLES_CUADERNO_ADMIN),
    ("POST", r"^/api/cuaderno/mi-firma$", ROLES_CUADERNO_ADMIN),
    ("DELETE", r"^/api/cuaderno/mi-firma$", ROLES_CUADERNO_ADMIN),
    ("GET", r"^/api/cuaderno/pendientes-firma$", ROLES_CUADERNO_ADMIN),
    ("GET", r"^/api/cuaderno/firmas-supervisores$", ROLES_ADMIN),
    ("POST", r"^/api/cuaderno/firmas-supervisores$", ROLES_ADMIN),
    ("DELETE", r"^/api/cuaderno/firmas-supervisores$", ROLES_ADMIN),
    ("POST", r"^/api/cuaderno/firmar$", ROLES_CUADERNO_ADMIN),
    ("POST", r"^/api/cuaderno/.+$", ROLES_CUADERNO_ESCRITURA),
    ("PATCH", r"^/api/cuaderno/.+$", ROLES_CUADERNO_ESCRITURA),
    ("DELETE", r"^/api/cuaderno/.+$", ROLES_CUADERNO_ESCRITURA),
    ("POST", r"^/api/importar/.+$", ROLES_LINEAS),
    ("POST", r"^/api/tablero/(limpiar_lineas|reset)$", ROLES_LINEAS),
    ("POST", r"^/api/.+$", ROLES_SUPERVISOR),
    ("PUT", r"^/api/.+$", ROLES_SUPERVISOR),
    ("PATCH", r"^/api/.+$", ROLES_SUPERVISOR),
    ("DELETE", r"^/api/.+$", ROLES_ADMIN),
]
PERMISOS = [(m, re.compile(rx), roles) for m, rx, roles in PERMISOS]

_RUTAS_AUDITABLES = re.compile(
    r"^/api/(asignaciones/|operadores|usuarios|cuaderno/|importar/aplicar|tablero/(limpiar_lineas|reset|vaciar))"
)

_RUTAS_PUBLICAS = {
    "/login",
    "/healthz",
    "/favicon.ico",
    "/api/auth/me",
    "/api/auth/passkeys/login/options",
    "/api/auth/passkeys/login/verify",
    "/terminos",
    "/privacidad",
    "/cookies",
    "/api/contadores_lineas",
}

_lock = threading.Lock()
_login_fallos_ip: Dict[str, List[float]] = {}
_login_fallos_user: Dict[str, List[float]] = {}
_ventanas: Dict[Tuple[str, str], deque] = {}
_mutaciones_recientes: Dict[str, float] = {}


def reset_security_state_for_tests() -> None:
    """Limpia contadores en memoria (exclusivo para pruebas automatizadas)."""
    with _lock:
        _login_fallos_ip.clear()
        _login_fallos_user.clear()
        _ventanas.clear()
        _mutaciones_recientes.clear()
    invalidate_user_auth_cache(None)


def cargar_secret_key() -> str:
    """Obtiene FLASK_SECRET_KEY desde .env/entorno; nunca usa una clave fija en código."""
    env_key = os.environ.get("FLASK_SECRET_KEY", "").strip()
    if env_key:
        return env_key

    if os.environ.get("RENDER"):
        print("[SEGURIDAD ADVERTENCIA] FLASK_SECRET_KEY no configurada en Render; usando clave efímera de proceso.")
        return secrets.token_hex(32)

    data_dir = os.path.join(BASE_DIR, "data")
    ruta = os.path.join(data_dir, ".flask_secret")
    try:
        if os.path.isfile(ruta):
            with open(ruta, "r", encoding="utf-8") as fh:
                val = fh.read().strip()
            if len(val) >= 32:
                return val
        os.makedirs(data_dir, exist_ok=True)
        val = secrets.token_hex(32)
        flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC
        fd = os.open(ruta, flags, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(val)
        return val
    except OSError:
        return secrets.token_hex(32)


def _get_cf_origin_secret() -> str:
    return (os.environ.get("CLOUDFLARE_ORIGIN_SECRET") or CLOUDFLARE_ORIGIN_SECRET or "").strip()


def _get_canonical_public_url() -> str:
    raw = (os.environ.get("CANONICAL_PUBLIC_URL") or CANONICAL_PUBLIC_URL or "").strip().rstrip("/")
    if not raw:
        return ""
    parsed = urlsplit(raw)
    if parsed.scheme != "https" or not parsed.netloc or parsed.path or parsed.query or parsed.fragment:
        return ""
    return f"https://{parsed.netloc}"


def _has_valid_cf_origin_secret() -> bool:
    secret = _get_cf_origin_secret()
    if not secret:
        return False
    supplied = (request.headers.get("X-Origin-Secret") or "").strip()
    return bool(supplied) and secrets.compare_digest(supplied, secret)


def _trust_cloudflare_enabled() -> bool:
    env_val = os.environ.get("TRUST_CLOUDFLARE")
    if env_val is not None:
        return env_val.strip().lower() in ("1", "true", "yes")
    return TRUST_CLOUDFLARE


def _enforce_cloudflare_origin_enabled() -> bool:
    env_val = os.environ.get("ENFORCE_CLOUDFLARE_ORIGIN")
    if env_val is not None:
        return env_val.strip().lower() in ("1", "true", "yes")
    return ENFORCE_CLOUDFLARE_ORIGIN


def ip_cliente() -> str:
    """Devuelve IP válida del cliente sin permitir spoofing de cabeceras cuando no hay proxy confiable."""
    remota = request.remote_addr or "0.0.0.0"
    secret = _get_cf_origin_secret()
    cf_verified = _has_valid_cf_origin_secret() if secret else (TRUST_PROXY_COUNT > 0)
    if _trust_cloudflare_enabled() and cf_verified and request.headers.get("Cf-Ray"):
        cf = (request.headers.get("Cf-Connecting-Ip") or "").strip()
        if cf:
            try:
                return str(ipaddress.ip_address(cf))
            except ValueError:
                pass
    try:
        return str(ipaddress.ip_address(remota))
    except ValueError:
        return "0.0.0.0"


_COMMON_WEAK_PASSWORDS = frozenset({
    "12345678", "123456789", "1234567890", "00000000", "11111111", "87654321",
    "password", "password1", "password123", "qwerty123", "qwertyuiop",
    "admin123", "admin1234", "minalba123", "polar123", "envasado123",
    "changeme", "letmein123", "welcome1", "abc12345",
})


def validar_password_segura(password: str, username: str = "", rol: str = "") -> Tuple[bool, Optional[str]]:
    """Valida fortaleza mínima de contraseñas (OWASP ASVS / NIST 800-63B)."""
    pwd = str(password or "")
    rol_norm = str(rol or "").strip().lower()
    min_len = 10 if rol_norm in ROLES_ADMIN else 8
    if len(pwd) < min_len or len(pwd) > 128:
        return False, f"La contraseña debe tener entre {min_len} y 128 caracteres."
    low = pwd.lower()
    if low in _COMMON_WEAK_PASSWORDS or len(set(low)) < 4:
        return False, "Contraseña demasiado débil o común. Usa una combinación más segura."
    uname = str(username or "").strip().lower()
    if uname and (low == uname or (len(uname) >= 4 and uname in low and len(pwd) < 12)):
        return False, "La contraseña no debe coincidir ni contener fácilmente el nombre de usuario."
    classes = sum((
        any(c.islower() for c in pwd),
        any(c.isupper() for c in pwd),
        any(c.isdigit() for c in pwd),
        any(not c.isalnum() for c in pwd),
    ))
    min_classes = 3 if rol_norm in ROLES_ADMIN else 2
    if classes < min_classes:
        return False, (
            "La contraseña debe combinar al menos 3 tipos de caracteres (mayúsculas, minúsculas, números o símbolos)."
            if min_classes == 3
            else "La contraseña debe combinar al menos 2 tipos de caracteres (ej. letras y números)."
        )
    return True, None


def next_url_seguro(destino: str) -> str:
    """Solo permite redirecciones relativas internas (anti open-redirect y control-char bypass)."""
    d = (destino or "").strip()
    if not d or len(d) > 512:
        return "/"
    if any(ord(c) < 32 or ord(c) == 127 for c in d):
        return "/"
    if not d.startswith("/") or d.startswith("//") or "\\" in d or "@" in d.split("?")[0]:
        return "/"
    parsed = urlsplit(d)
    if parsed.scheme or parsed.netloc:
        return "/"
    path_low = (parsed.path or "").lower()
    if path_low in ("/logout", "/login") or path_low.startswith("/api/"):
        return "/"
    return d


def is_valid_op_id(op_id: str) -> bool:
    return bool(_OP_ID_RE.match(str(op_id or "")))


def is_strict_int(val: Any) -> bool:
    return isinstance(val, int) and not isinstance(val, bool)


def validar_fecha_logica(fecha_val: Any) -> Tuple[bool, Optional[str]]:
    if fecha_val is None:
        return True, None
    s = str(fecha_val).strip()
    if not s:
        return True, None
    if len(s) > 10 or not re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return False, "Formato de fecha inválido. Use YYYY-MM-DD."
    try:
        dt = datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return False, "Fecha de calendario inexistente."
    fecha_max = date(datetime.now().year + 2, 12, 31)
    if dt < FECHA_MINIMA or dt > fecha_max:
        return False, f"Fecha fuera de rango permitido ({FECHA_MINIMA.isoformat()} a {fecha_max.isoformat()})."
    return True, None


def validar_imagen_data_url(raw_val: str) -> Tuple[bool, Optional[str]]:
    """Valida URL data:image/(png|jpeg|webp) decodificando base64 y verificando magic bytes reales."""
    s = (raw_val or "").strip()
    if not s:
        return True, None
    if len(s) > 480000:
        return False, "La foto excede el límite permitido."
    m = _PHOTO_DATA_URL_RE.match(s)
    if not m:
        return False, "Formato de foto inválido. Solo se permiten PNG, JPG o WEBP."
    fmt = m.group(1).lower()
    b64_data = m.group(2)
    try:
        raw_bytes = base64.b64decode(b64_data, validate=True)
    except (binascii.Error, ValueError):
        return False, "Datos base64 de imagen inválidos."
    if len(raw_bytes) == 0 or len(raw_bytes) > MAX_FOTO_DECODED_BYTES:
        return False, "La foto decodificada excede el tamaño máximo permitido (350 KB)."

    if fmt == "png":
        if not raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
            return False, "Magic bytes inválidos para imagen PNG."
    elif fmt in ("jpeg", "jpg"):
        if not raw_bytes.startswith(b"\xff\xd8\xff"):
            return False, "Magic bytes inválidos para imagen JPEG."
    elif fmt == "webp":
        if len(raw_bytes) < 12 or raw_bytes[:4] != b"RIFF" or raw_bytes[8:12] != b"WEBP":
            return False, "Magic bytes inválidos para imagen WEBP."

    # Protección anti decompression-bomb: validar dimensiones de píxeles sin expandir imagen completa
    if _PILImage is not None:
        prev_limit = _PILImage.MAX_IMAGE_PIXELS
        try:
            _PILImage.MAX_IMAGE_PIXELS = MAX_FOTO_TOTAL_PIXELS
            with _PILImage.open(io.BytesIO(raw_bytes)) as im:
                w, h = im.size
                if w <= 0 or h <= 0 or w > MAX_FOTO_PIXEL_SIDE or h > MAX_FOTO_PIXEL_SIDE or (w * h) > MAX_FOTO_TOTAL_PIXELS:
                    return False, "Las dimensiones de la imagen exceden el límite permitido."
        except Exception:
            return False, "Imagen corrupta o dimensiones excesivas no permitidas."
        finally:
            _PILImage.MAX_IMAGE_PIXELS = prev_limit
    return True, None


_BINARY_FORBIDDEN_MAGICS = (
    b"PK\x03\x04",
    b"\x7fELF",
    b"MZ",
    b"%PDF-",
    b"\x89PNG\r\n\x1a\n",
    b"\xff\xd8\xff",
    b"\x1f\x8b\x08",
)


def validar_archivo_importacion(filename: str, raw_bytes: bytes) -> Tuple[bool, Optional[str]]:
    """Valida extensión, tamaño y magic bytes reales del archivo Excel/CSV antes de procesarlo."""
    fname = os.path.basename(filename or "").strip().lower()
    if not fname:
        return False, "Nombre de archivo inválido."
    if len(raw_bytes) == 0:
        return False, "El archivo enviado está vacío."
    if len(raw_bytes) > MAX_UPLOAD_EXCEL_BYTES:
        return False, "El archivo excede el límite de 10 MB."

    if fname.endswith((".xlsx", ".xlsm")):
        if not raw_bytes.startswith((b"PK\x03\x04", b"PK\x05\x06")):
            return False, "Archivo Excel inválido: la firma binaria (magic bytes) no corresponde a un .xlsx válido."
        try:
            with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
                infos = zf.infolist()
                if len(infos) > MAX_ZIP_ENTRIES:
                    return False, "Archivo Excel sospechoso: demasiadas entradas internas."
                total_uncompressed = sum(max(0, info.file_size) for info in infos)
                if total_uncompressed > MAX_ZIP_UNCOMPRESSED_BYTES:
                    return False, "Archivo Excel excede el tamaño descomprimido seguro (50 MB)."
                names = {info.filename for info in infos}
                if "[Content_Types].xml" not in names or not any(n.startswith("xl/") for n in names):
                    return False, "Estructura interna de libro Excel inválida."
        except zipfile.BadZipFile:
            return False, "El archivo .xlsx está corrupto o no es un paquete OOXML válido."
        return True, None

    if fname.endswith(".xls"):
        return False, "Formato .xls antiguo detectado. Guárdalo en Excel como .xlsx o .csv, o copia y pega las celdas en la pestaña 'Pegar desde Excel'."

    if fname.endswith((".csv", ".tsv", ".txt")):
        if b"\x00" in raw_bytes[:8192]:
            return False, "Archivo de texto inválido: contiene bytes nulos binarios."
        head = raw_bytes[:16]
        for sig in _BINARY_FORBIDDEN_MAGICS:
            if head.startswith(sig):
                return False, "El archivo declarado como CSV/texto contiene una cabecera binaria incompatible."
        return True, None

    return False, "Extensión no permitida. Usa .xlsx, .xlsm, .csv, .tsv o .txt."


def es_url_externa_segura(url: str) -> Tuple[bool, Optional[str]]:
    """Valida URLs externas contra SSRF bloqueando esquemas inseguros, metadatos e IPs privadas."""
    raw = (url or "").strip()
    if not raw or len(raw) > 2048:
        return False, "URL vacía o demasiado larga."
    parsed = urlparse(raw)
    if parsed.scheme.lower() not in ("http", "https"):
        return False, "Esquema de URL no permitido (solo http/https)."
    if parsed.username or parsed.password:
        return False, "Credenciales embebidas en URL no permitidas."
    host = (parsed.hostname or "").strip().lower()
    if not host:
        return False, "Host inválido en URL."
    if host in ("localhost", "metadata.google.internal", "metadata", "169.254.169.254"):
        return False, "Destino interno o de metadatos bloqueado (anti-SSRF)."

    def _ip_prohibida(ip_obj: Any) -> bool:
        return bool(
            ip_obj.is_private
            or ip_obj.is_loopback
            or ip_obj.is_link_local
            or ip_obj.is_multicast
            or ip_obj.is_reserved
            or ip_obj.is_unspecified
        )

    try:
        ip_lit = ipaddress.ip_address(host)
        if _ip_prohibida(ip_lit):
            return False, "Dirección IP privada o reservada bloqueada (anti-SSRF)."
        return True, None
    except ValueError:
        pass

    try:
        infos = socket.getaddrinfo(host, parsed.port or (443 if parsed.scheme == "https" else 80), type=socket.SOCK_STREAM)
        for _fam, _type, _proto, _canon, sockaddr in infos:
            ip_resolved = ipaddress.ip_address(sockaddr[0])
            if _ip_prohibida(ip_resolved):
                return False, "El dominio resuelve a una IP interna o reservada (anti-SSRF)."
    except OSError:
        return False, "No se pudo resolver el dominio de destino."
    return True, None


def _exceso(clave: Tuple[str, str], limite: int, ventana_s: int = 60) -> bool:
    ahora = time.time()
    with _lock:
        dq = _ventanas.get(clave)
        if dq is None:
            if len(_ventanas) >= 5000:
                for k in [k for k, v in _ventanas.items() if not v or ahora - v[-1] > ventana_s]:
                    _ventanas.pop(k, None)
                while len(_ventanas) >= 5000:
                    _ventanas.pop(next(iter(_ventanas)), None)
            dq = _ventanas[clave] = deque()
        while dq and ahora - dq[0] > ventana_s:
            dq.popleft()
        if len(dq) >= limite:
            return True
        dq.append(ahora)
        return False


def _es_mutacion_duplicada(clave: str, ventana_s: float) -> bool:
    """Bloquea envíos repetidos idénticos (doble clic / spam) dentro de la ventana."""
    ahora = time.monotonic()
    with _lock:
        if len(_mutaciones_recientes) >= MAX_BUCKETS_MEMORIA:
            umbral = max(DEDUP_MUTACION_VENTANA_S, DEDUP_IDEMPOTENCY_VENTANA_S) * 2.0
            for k in [k for k, ts in _mutaciones_recientes.items() if ahora - ts > umbral]:
                _mutaciones_recientes.pop(k, None)
            while len(_mutaciones_recientes) >= MAX_BUCKETS_MEMORIA:
                _mutaciones_recientes.pop(next(iter(_mutaciones_recientes)), None)
        prev = _mutaciones_recientes.get(clave)
        if prev is not None and (ahora - prev) < ventana_s:
            return True
        _mutaciones_recientes[clave] = ahora
        return False


def _fallos_recientes(tabla: Dict[str, List[float]], clave: str) -> int:
    ahora = time.time()
    with _lock:
        if len(tabla) > MAX_BUCKETS_MEMORIA:
            for k in [k for k, v in tabla.items() if not v or ahora - v[-1] >= LOGIN_VENTANA_S]:
                tabla.pop(k, None)
        v = [t for t in tabla.get(clave, []) if ahora - t < LOGIN_VENTANA_S]
        if v:
            tabla[clave] = v
        else:
            tabla.pop(clave, None)
        return len(v)


def _registrar_fallo(tabla: Dict[str, List[float]], clave: str) -> None:
    ahora = time.time()
    with _lock:
        if len(tabla) > MAX_BUCKETS_MEMORIA and clave not in tabla:
            for k in [k for k, v in tabla.items() if not v or ahora - v[-1] >= LOGIN_VENTANA_S]:
                tabla.pop(k, None)
            if len(tabla) > MAX_BUCKETS_MEMORIA:
                tabla.pop(next(iter(tabla)), None)
        tabla.setdefault(clave, []).append(ahora)


def _sanear_y_validar(valor: Any, clave: str = "", profundidad: int = 0) -> Optional[str]:
    if profundidad > 12:
        return "Profundidad JSON excedida"
    if isinstance(valor, str):
        if clave == "foto_etiqueta":
            if valor.strip():
                _raw_b, msg_img = decode_and_validate_label_data_url(valor)
                if msg_img:
                    return msg_img
            return None
        if clave in CAMPOS_BASE64_FOTO:
            ok_img, msg_img = validar_imagen_data_url(valor)
            if not ok_img:
                return msg_img
            return None
        if len(valor) > MAX_CAMPO_TEXTO:
            return f"El campo '{clave or 'texto'}' excede el límite de {MAX_CAMPO_TEXTO} caracteres."
        if clave in ("vacaciones_inicio", "vacaciones_fin", "ausencia_inicio", "ausencia_fin") and valor.strip():
            ok, msg = validar_fecha_logica(valor)
            if not ok:
                return msg
        return None
    if isinstance(valor, list):
        if len(valor) > 2500:
            return "Lista demasiado grande en la solicitud."
        for i, v in enumerate(valor):
            if isinstance(v, str):
                if len(v) > MAX_CAMPO_TEXTO:
                    return f"Elemento de texto excede {MAX_CAMPO_TEXTO} caracteres."
                valor[i] = v.replace("<", "\u2039").replace(">", "\u203a")
            else:
                err = _sanear_y_validar(v, clave=clave, profundidad=profundidad + 1)
                if err:
                    return err
        return None
    if isinstance(valor, dict):
        if len(valor) > 500:
            return "Demasiados campos en el objeto JSON."
        for k in list(valor.keys()):
            v = valor[k]
            err = _sanear_y_validar(v, clave=str(k), profundidad=profundidad + 1)
            if err:
                return err
            if isinstance(v, str) and str(k) not in CAMPOS_BASE64_FOTO:
                valor[k] = v.replace("<", "\u2039").replace(">", "\u203a")
        return None
    return None


def get_csrf_token() -> str:
    """Devuelve (o inicializa) el token CSRF ligado a la sesión actual."""
    tok = session.get("csrf_token")
    if not tok or not isinstance(tok, str) or len(tok) < 16:
        tok = secrets.token_urlsafe(24)
        session["csrf_token"] = tok
    return tok


def _sesion_vigente() -> Optional[Dict[str, Any]]:
    u = session.get("user")
    ts = session.get("login_ts")
    if not u or not isinstance(ts, (int, float)):
        return None
    now = time.time()
    if now - ts > SESION_MAX_S or ts > now + 60:
        session.clear()
        return None
    last_seen = session.get("last_seen", ts)
    if isinstance(last_seen, (int, float)) and (now - last_seen > SESION_INACTIVA_S):
        session.clear()
        return None

    # Revocación real en servidor: verificar usuario activo, rol vigente y session_version
    uid = u.get("id")
    if uid is None:
        session.clear()
        return None
    live_user = get_user_auth_state(uid)
    if not live_user or not int(live_user.get("activo") or 0):
        session.clear()
        return None
    sess_sv = session.get("sv")
    live_sv = int(live_user.get("session_version") or 1)
    if sess_sv is None or int(sess_sv) != live_sv:
        session.clear()
        return None

    # Sincronizar cambios de rol/nombre en caliente sin esperar expiración de cookie
    if u.get("rol") != live_user.get("rol") or u.get("nombre") != live_user.get("nombre"):
        u = dict(u)
        u["rol"] = live_user["rol"]
        u["nombre"] = live_user["nombre"]
        u["cargo"] = live_user.get("cargo", "")
        session["user"] = u
        session.modified = True

    rotated_at = session.get("rotated_at", ts)
    if not isinstance(rotated_at, (int, float)) or (now - rotated_at >= SESION_ROTACION_S) or not session.get("sid"):
        session["sid"] = secrets.token_urlsafe(16)
        session["rotated_at"] = int(now)
        session["last_seen"] = int(now)
        session.modified = True
    elif not isinstance(last_seen, (int, float)) or (now - last_seen >= 60):
        session["last_seen"] = int(now)
        session.modified = True
    return u


class _SesionSegura(SecureCookieSessionInterface):
    def get_cookie_secure(self, app):
        try:
            return request.is_secure or request.headers.get("X-Forwarded-Proto") == "https"
        except RuntimeError:
            return False


def _is_https_request() -> bool:
    return bool(request.is_secure or request.headers.get("X-Forwarded-Proto") == "https")


def get_csp_nonce() -> str:
    nonce = getattr(g, "csp_nonce", "")
    if not nonce:
        nonce = secrets.token_urlsafe(16)
        g.csp_nonce = nonce
    return nonce


def init_seguridad(app) -> None:
    app.secret_key = cargar_secret_key()
    if TRUST_PROXY_COUNT > 0:
        app.wsgi_app = ProxyFix(
            app.wsgi_app,
            x_for=TRUST_PROXY_COUNT,
            x_proto=TRUST_PROXY_COUNT,
            x_host=TRUST_PROXY_COUNT,
        )
    app.session_interface = _SesionSegura()
    app.config["SESSION_COOKIE_NAME"] = "envasado_session"
    app.config["SESSION_COOKIE_HTTPONLY"] = True
    app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
    app.config["SESSION_COOKIE_PATH"] = "/"
    app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(seconds=SESION_MAX_S)
    app.config["SESSION_REFRESH_EACH_REQUEST"] = False
    app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

    raw_origins = os.environ.get("ORIGENES_PERMITIDOS", "") or os.environ.get("DASHBOARD_ORIGENES_PERMITIDOS", "")
    origenes = [o.strip() for o in raw_origins.split(",") if o.strip() and o.strip() != "*"]
    if origenes:
        CORS(
            app,
            origins=origenes,
            supports_credentials=True,
            methods=["GET", "POST", "PATCH", "DELETE", "OPTIONS"],
            allow_headers=["Content-Type", "X-CSRF-Token", "X-Idempotency-Key"],
        )

    @app.before_request
    def _control_acceso():
        auth_t0 = time.perf_counter()
        try:
            p = request.path
            metodo = request.method

            # -1) Protección estricta de origen detrás de Cloudflare (solo cuando ENFORCE_CLOUDFLARE_ORIGIN=true)
            # En modo híbrido (NetPolar + Cloudflare), CLOUDFLARE_ORIGIN_SECRET igual protege contra spoofing
            # de Cf-Connecting-Ip sin bloquear a las PCs de planta cuyo proxy corporativo bloquea *.workers.dev.
            if _enforce_cloudflare_origin_enabled() and _get_cf_origin_secret() and p != "/healthz":
                if not _has_valid_cf_origin_secret():
                    raw_ip = request.remote_addr or "0.0.0.0"
                    canonical = _get_canonical_public_url()
                    if canonical and metodo in ("GET", "HEAD") and not p.startswith("/api/"):
                        safe_path = next_url_seguro(request.full_path.rstrip("?"))
                        registrar_auditoria(
                            "ORIGIN_DIRECTO_REDIRIGIDO",
                            ip=raw_ip,
                            ruta=p,
                            metodo=metodo,
                            detalle=f"Redirigido a {canonical}{safe_path}",
                        )
                        resp_redir = redirect(f"{canonical}{safe_path}", code=302)
                        resp_redir.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
                        return resp_redir
                    registrar_auditoria(
                        "ORIGIN_DIRECTO_BLOQUEADO",
                        ip=raw_ip,
                        ruta=p,
                        metodo=metodo,
                        detalle="Falta o no coincide X-Origin-Secret de Cloudflare",
                    )
                    payload_err = {"error": "Acceso directo al origen no permitido."}
                    if canonical:
                        payload_err["url_oficial"] = canonical
                    return jsonify(payload_err), 403

            ip = ip_cliente()

            # 0) Fetch Metadata (Resource Isolation) antes de auth
            sec_site = (request.headers.get("Sec-Fetch-Site") or "").strip().lower()
            sec_mode = (request.headers.get("Sec-Fetch-Mode") or "").strip().lower()
            sec_dest = (request.headers.get("Sec-Fetch-Dest") or "").strip().lower()
            origin = request.headers.get("Origin")
            referer = request.headers.get("Referer")

            if sec_site == "cross-site":
                origin_allowed = bool(origin and origin in origenes)
                is_safe_nav = (
                    metodo in ("GET", "HEAD")
                    and sec_mode == "navigate"
                    and sec_dest not in ("object", "embed")
                    and not p.startswith("/api/")
                )
                if not origin_allowed and not is_safe_nav:
                    registrar_auditoria("CSRF_FETCH_META_BLOQUEADO", ip=ip, ruta=p, metodo=metodo, detalle=f"Sec-Fetch-Site={sec_site}")
                    return jsonify({"error": "Solicitud cross-site bloqueada por política de aislamiento."}), 403

            # 1) Anti-CSRF por verificación de Origin/Referer en mutaciones
            if metodo in ("POST", "PUT", "PATCH", "DELETE"):
                if origin:
                    if origin == "null" or (urlparse(origin).netloc != request.host and origin not in origenes):
                        registrar_auditoria("CSRF_ORIGEN_BLOQUEADO", ip=ip, ruta=p, metodo=metodo, detalle=f"Origin={origin}")
                        return jsonify({"error": "Origen no autorizado"}), 403
                elif referer:
                    ref_host = urlparse(referer).netloc
                    if ref_host and ref_host != request.host and not any(urlparse(o).netloc == ref_host for o in origenes):
                        registrar_auditoria("CSRF_REFERER_BLOQUEADO", ip=ip, ruta=p, metodo=metodo, detalle=f"Referer={referer}")
                        return jsonify({"error": "Origen de referencia no autorizado"}), 403

            libre = p in _RUTAS_PUBLICAS or p.startswith("/static/")

            # 2) Rate limiting por IP para /api/
            if p.startswith("/api/") and _exceso(("ip", ip), API_MAX_POR_MIN_IP):
                resp = jsonify({"error": "Demasiadas solicitudes. Intenta en un momento."})
                resp.status_code = 429
                resp.headers["Retry-After"] = "30"
                return resp

            # 3) Login obligatorio (sesión máxima absoluta + inactividad + rotación)
            usuario = _sesion_vigente()
            if not usuario:
                if libre:
                    return None
                if p.startswith("/api/"):
                    return jsonify({"error": "Sesión requerida o vencida", "login": "/login"}), 401
                if p in ("/logout", "/login"):
                    return redirect(url_for("login"))
                destino = request.full_path.rstrip("?")
                return redirect(url_for("login", next=destino))

            # 3b) Verificación estricta de token CSRF en mutaciones autenticadas
            if metodo in ("POST", "PUT", "PATCH", "DELETE") and p != "/login":
                expected_csrf = get_csrf_token()
                supplied_csrf = (
                    request.headers.get("X-CSRF-Token")
                    or request.form.get("csrf_token")
                    or ""
                ).strip()
                if not supplied_csrf or not secrets.compare_digest(supplied_csrf, expected_csrf):
                    registrar_auditoria(
                        "CSRF_TOKEN_INVALIDO",
                        usuario=str(usuario.get("username") or ""),
                        rol=str(usuario.get("rol") or ""),
                        ip=ip,
                        ruta=p,
                        metodo=metodo,
                        detalle="Falta o no coincide X-CSRF-Token",
                    )
                    return jsonify({"error": "Token CSRF inválido o ausente."}), 403

            # 4) Rate limiting y control de ráfagas (throttle) por usuario autenticado
            uid = str(usuario.get("id"))
            uname = str(usuario.get("username") or uid)
            rol = str(usuario.get("rol") or "").lower()
            if p.startswith("/api/"):
                if _exceso(("u", uid), API_MAX_POR_MIN_USUARIO):
                    resp = jsonify({"error": "Demasiadas solicitudes del usuario.", "rate_limited": True})
                    resp.status_code = 429
                    resp.headers["Retry-After"] = "15"
                    return resp
                if metodo == "GET":
                    if _exceso(("bg", uid), BURST_GET_MAX, ventana_s=BURST_VENTANA_S):
                        resp = jsonify({"error": "Demasiadas consultas seguidas. Espera unos segundos.", "rate_limited": True})
                        resp.status_code = 429
                        resp.headers["Retry-After"] = str(BURST_VENTANA_S)
                        return resp
                else:
                    if _exceso(("w", uid), ESCRITURAS_MAX_POR_MIN_USUARIO):
                        resp = jsonify({"error": "Demasiadas operaciones de escritura. Espera un momento.", "rate_limited": True})
                        resp.status_code = 429
                        resp.headers["Retry-After"] = "15"
                        return resp
                    if _exceso(("bw", f"{uid}:{p}"), BURST_MUTACIONES_MAX, ventana_s=BURST_VENTANA_S):
                        registrar_auditoria(
                            "BURST_THROTTLE_429",
                            usuario=uname,
                            rol=rol,
                            ip=ip,
                            ruta=p,
                            metodo=metodo,
                            detalle=f"Ráfaga >{BURST_MUTACIONES_MAX}/{BURST_VENTANA_S}s bloqueada",
                        )
                        resp = jsonify({
                            "error": "Demasiadas peticiones seguidas en este botón. Espera unos segundos.",
                            "rate_limited": True,
                        })
                        resp.status_code = 429
                        resp.headers["Retry-After"] = str(BURST_VENTANA_S)
                        return resp

            # 5) Control de roles en servidor (RBAC: primera regla específica que coincida)
            for m, rx, roles in PERMISOS:
                if m == metodo and rx.match(p):
                    if rol not in roles:
                        registrar_auditoria("ACCESO_DENEGADO_403", usuario=uname, rol=rol, ip=ip, ruta=p, metodo=metodo, detalle="Rol insuficiente")
                        return jsonify({"error": f"Tu rol ({rol or 'sin rol'}) no tiene permiso para realizar esta acción."}), 403
                    break

            # 6) Validación y saneamiento JSON (incluye peticiones Transfer-Encoding: chunked sin Content-Length)
            data = None
            if metodo in ("POST", "PUT", "PATCH") and not (request.mimetype or "").startswith("multipart/"):
                limit_bytes = JSON_MAX_BYTES_GRANDE if (p in RUTAS_JSON_GRANDES or p.startswith("/api/operadores")) else JSON_MAX_BYTES
                cl = request.content_length
                if cl is not None and cl > limit_bytes:
                    return jsonify({"error": "Solicitud demasiado grande."}), 413
                raw_payload = request.get_data(cache=True) or b""
                if len(raw_payload) > limit_bytes:
                    return jsonify({"error": "Solicitud demasiado grande."}), 413
                if raw_payload and request.is_json:
                    data = request.get_json(force=True, silent=True)
                    if data is not None:
                        if not isinstance(data, dict):
                            return jsonify({"error": "El cuerpo debe ser un objeto JSON."}), 400
                        err_val = _sanear_y_validar(data)
                        if err_val:
                            return jsonify({"error": err_val}), 400

            # 6b) Bloqueo de mutaciones duplicadas por sesión (doble clic / reenvío idéntico en ráfaga)
            if p.startswith("/api/") and not p.startswith("/api/auth/") and metodo in ("POST", "PUT", "PATCH", "DELETE"):
                sid = str(session.get("sid") or uid)
                idem_key = (request.headers.get("X-Idempotency-Key") or "").strip()[:120]
                dedup_key = ""
                dedup_win = DEDUP_MUTACION_VENTANA_S
                if idem_key:
                    dedup_key = f"{sid}|{metodo}|{p}|idem:{idem_key}"
                    dedup_win = DEDUP_IDEMPOTENCY_VENTANA_S
                elif p != "/api/asignaciones/intercambiar":
                    raw_body = request.get_data(cache=True) or b""
                    body_sig = hashlib.sha256(raw_body).hexdigest()[:24]
                    dedup_key = f"{sid}|{metodo}|{p}|body:{body_sig}"
                    dedup_win = DEDUP_MUTACION_VENTANA_S
                if dedup_key and _es_mutacion_duplicada(dedup_key, dedup_win):
                    registrar_auditoria(
                        "MUTACION_DUPLICADA_429",
                        usuario=uname,
                        rol=rol,
                        ip=ip,
                        ruta=p,
                        metodo=metodo,
                        detalle="Solicitud duplicada bloqueada",
                    )
                    resp = jsonify({
                        "error": "Solicitud duplicada bloqueada. Espera un instante antes de repetir.",
                        "duplicado_peticion": True,
                    })
                    resp.status_code = 429
                    resp.headers["Retry-After"] = "2"
                    return resp

            # 7) Auditoría de acciones críticas (jamás registrar contraseñas ni binarios)
            if metodo in ("POST", "PATCH", "DELETE") and _RUTAS_AUDITABLES.match(p):
                resumen = ""
                if isinstance(data, dict):
                    resumen = ", ".join(
                        f"{k}={str(v)[:100]}" for k, v in list(data.items())[:10] if k not in CAMPOS_NO_AUDITAR
                    )
                registrar_auditoria("ACCION_CRITICA", usuario=uname, rol=rol, ip=ip, ruta=p, metodo=metodo, detalle=resumen)
            return None
        finally:
            record_timing("auth", (time.perf_counter() - auth_t0) * 1000.0)

    @app.after_request
    def _cabeceras_seguridad(response):
        response.headers.setdefault("X-Content-Type-Options", "nosniff")
        response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
        response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
        response.headers.setdefault("Cross-Origin-Opener-Policy", "same-origin")
        response.headers.setdefault("Cross-Origin-Resource-Policy", "same-origin")
        response.headers.setdefault(
            "Permissions-Policy",
            "camera=(), geolocation=(), microphone=(), payment=(), usb=()",
        )
        response.vary.add("Sec-Fetch-Dest")
        response.vary.add("Sec-Fetch-Mode")
        response.vary.add("Sec-Fetch-Site")

        if "Content-Security-Policy" not in response.headers:
            ctype = (response.mimetype or "").lower()
            if ctype == "text/html":
                nonce = get_csp_nonce()
                sb_origin = get_supabase_storage_origin()
                img_src = f"'self' data: blob: {sb_origin}" if sb_origin else "'self' data: blob:"
                response.headers["Content-Security-Policy"] = (
                    f"default-src 'self'; "
                    f"script-src 'self' 'nonce-{nonce}'; "
                    f"worker-src 'self'; "
                    f"style-src 'self' 'unsafe-inline'; "
                    f"img-src {img_src}; "
                    f"font-src 'self'; "
                    f"connect-src 'self'; "
                    f"object-src 'none'; "
                    f"base-uri 'none'; "
                    f"frame-ancestors 'self'; "
                    f"form-action 'self'"
                )
            elif ctype == "application/json":
                response.headers["Content-Security-Policy"] = "default-src 'none'; frame-ancestors 'none'"

        if not request.path.startswith("/static/") and request.path != "/api/stream" and "Cache-Control" not in response.headers:
            response.headers.setdefault("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
            response.headers.setdefault("Pragma", "no-cache")

        if _is_https_request():
            response.headers.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
        return response

    @app.route("/login", methods=["GET", "POST"])
    def login():
        ensure_auth_tables_ready()
        error = None
        next_url = next_url_seguro(request.form.get("next") or request.args.get("next") or "/")
        if request.method == "POST":
            ip = ip_cliente()
            expected_login_csrf = session.get("login_csrf_token")
            supplied_login_csrf = (request.form.get("csrf_token") or request.headers.get("X-CSRF-Token") or "").strip()
            if not expected_login_csrf or not supplied_login_csrf or not secrets.compare_digest(supplied_login_csrf, str(expected_login_csrf)):
                registrar_auditoria("LOGIN_CSRF_FAIL", ip=ip, ruta="/login", metodo="POST", detalle="Token CSRF ausente o inválido en login")
                login_csrf = secrets.token_urlsafe(24)
                session["login_csrf_token"] = login_csrf
                return (
                    render_template(
                        "login.html",
                        error="Sesión de formulario expirada. Intenta nuevamente.",
                        next_url=next_url,
                        csrf_token=login_csrf,
                        csp_nonce=get_csp_nonce(),
                    ),
                    403,
                )

            username = request.form.get("username", "").strip()
            password = request.form.get("password", "").strip()
            if not username or not password:
                login_csrf = session.get("login_csrf_token") or secrets.token_urlsafe(24)
                session["login_csrf_token"] = login_csrf
                return (
                    render_template(
                        "login.html",
                        error="Debes ingresar usuario y contraseña.",
                        next_url=next_url,
                        csrf_token=login_csrf,
                        csp_nonce=get_csp_nonce(),
                    ),
                    400,
                )
            if len(username) > 120 or len(password) > 128:
                login_csrf = session.get("login_csrf_token") or secrets.token_urlsafe(24)
                session["login_csrf_token"] = login_csrf
                return (
                    render_template(
                        "login.html",
                        error="Longitud de credenciales no permitida.",
                        next_url=next_url,
                        csrf_token=login_csrf,
                        csp_nonce=get_csp_nonce(),
                    ),
                    400,
                )
            ukey = username.lower()[:120]
            if (
                _fallos_recientes(_login_fallos_ip, ip) >= LOGIN_MAX_FALLOS_IP
                or _fallos_recientes(_login_fallos_user, ukey) >= LOGIN_MAX_FALLOS_USUARIO
            ):
                registrar_auditoria("LOGIN_BLOCKED", usuario=ukey, ip=ip, ruta="/login", metodo="POST", detalle="Exceso de intentos fallidos")
                login_csrf = session.get("login_csrf_token") or secrets.token_urlsafe(24)
                session["login_csrf_token"] = login_csrf
                return (
                    render_template(
                        "login.html",
                        error="Demasiados intentos fallidos. Espera unos minutos e intenta de nuevo.",
                        next_url=next_url,
                        csrf_token=login_csrf,
                        csp_nonce=get_csp_nonce(),
                    ),
                    429,
                )

            user = verificar_usuario(username, password)
            if user:
                with _lock:
                    _login_fallos_ip.pop(ip, None)
                    _login_fallos_user.pop(ukey, None)
                now_ts = int(time.time())
                sv = int(user.pop("session_version", 1) or 1)
                session.clear()
                session.permanent = True
                session["user"] = user
                session["sv"] = sv
                session["sid"] = secrets.token_urlsafe(16)
                session["csrf_token"] = secrets.token_urlsafe(24)
                session["login_ts"] = now_ts
                session["last_seen"] = now_ts
                session["rotated_at"] = now_ts
                registrar_auditoria("LOGIN_OK", usuario=user.get("username"), rol=user.get("rol"), ip=ip, ruta="/login", metodo="POST", detalle=f"next={next_url}")
                return redirect(next_url)

            _registrar_fallo(_login_fallos_ip, ip)
            _registrar_fallo(_login_fallos_user, ukey)
            registrar_auditoria("LOGIN_FAIL", usuario=ukey, ip=ip, ruta="/login", metodo="POST", detalle="Credenciales inválidas")
            login_csrf = session.get("login_csrf_token") or secrets.token_urlsafe(24)
            session["login_csrf_token"] = login_csrf
            return (
                render_template(
                    "login.html",
                    error="Credenciales incorrectas. Verifica usuario y contraseña.",
                    next_url=next_url,
                    csrf_token=login_csrf,
                    csp_nonce=get_csp_nonce(),
                ),
                401,
            )

        if _sesion_vigente():
            return redirect(next_url)
        sin_usuarios = False
        try:
            with get_db() as conn:
                sin_usuarios = conn.execute("SELECT COUNT(*) AS c FROM usuarios").fetchone()["c"] == 0
        except Exception:
            pass
        login_csrf = session.get("login_csrf_token")
        if not login_csrf or not isinstance(login_csrf, str) or len(login_csrf) < 16:
            login_csrf = secrets.token_urlsafe(24)
            session["login_csrf_token"] = login_csrf
        return render_template(
            "login.html",
            error=error,
            next_url=next_url,
            sin_usuarios=sin_usuarios,
            csrf_token=login_csrf,
            csp_nonce=get_csp_nonce(),
        )

    @app.route("/logout", methods=["POST"])
    def logout():
        u = session.get("user") or {}
        if u:
            registrar_auditoria("LOGOUT", usuario=u.get("username"), rol=u.get("rol"), ip=ip_cliente(), ruta="/logout", metodo=request.method, detalle="Cierre de sesión")
            uid = u.get("id")
            if uid is not None:
                try:
                    with get_db() as conn:
                        bump_user_session_version(conn, int(uid))
                except Exception:
                    invalidate_user_auth_cache(uid)
        session.clear()
        resp = redirect(url_for("login"))
        resp.delete_cookie(
            current_app.config.get("SESSION_COOKIE_NAME", "envasado_session"),
            path=current_app.config.get("SESSION_COOKIE_PATH", "/"),
            httponly=True,
            samesite="Lax",
            secure=_is_https_request(),
        )
        resp.headers["Clear-Site-Data"] = '"cookies", "storage", "cache"'
        resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        resp.headers["Pragma"] = "no-cache"
        resp.headers["Expires"] = "0"
        return resp

    @app.route("/api/auth/me", methods=["GET"])
    def api_auth_me():
        u = _sesion_vigente()
        if u:
            restante = max(0, int(SESION_MAX_S - (time.time() - session.get("login_ts", 0))))
            return jsonify({
                "authenticated": True,
                "user": u,
                "expira_en_s": restante,
                "csrf_token": get_csrf_token(),
            })
        return jsonify({"authenticated": False, "user": None})

    @app.route("/api/auth/cambiar-clave", methods=["POST"])
    def api_cambiar_mi_clave():
        u = _sesion_vigente()
        if not u:
            return jsonify({"error": "Sesión requerida"}), 401
        data = request.get_json(silent=True) or {}
        clave_actual = str(data.get("clave_actual") or "")
        clave_nueva = str(data.get("clave_nueva") or "")
        confirmar = str(data.get("confirmar_clave") or "")
        if not clave_actual or not clave_nueva:
            return jsonify({"error": "Ingresa tu contraseña actual y la nueva contraseña."}), 400
        if confirmar and clave_nueva != confirmar:
            return jsonify({"error": "La confirmación de la nueva contraseña no coincide."}), 400
        if clave_nueva == clave_actual:
            return jsonify({"error": "La nueva contraseña debe ser diferente a la actual."}), 400

        uname = str(u.get("username") or "").strip().lower()
        rol = str(u.get("rol") or "").strip().lower()
        ok_pwd, err_pwd = validar_password_segura(clave_nueva, username=uname, rol=rol)
        if not ok_pwd:
            return jsonify({"error": err_pwd}), 400

        verified_user = verificar_usuario(uname, clave_actual)
        if not verified_user:
            registrar_auditoria(
                "CLAVE_PROPIA_FALLIDA",
                usuario=uname,
                rol=rol,
                ip=ip_cliente(),
                ruta=request.path,
                metodo="POST",
                detalle="Contraseña actual incorrecta al intentar cambiar clave propia.",
            )
            return jsonify({"error": "La contraseña actual es incorrecta."}), 401

        pw_hash = generate_password_hash(clave_nueva, method=PASSWORD_HASH_METHOD)
        uid = int(u["id"])
        with get_db() as conn:
            conn.execute(
                """
                UPDATE usuarios
                SET password_hash = ?,
                    session_version = COALESCE(session_version, 1) + 1
                WHERE id = ?
                """,
                (pw_hash, uid),
            )
            sv_row = conn.execute(
                "SELECT COALESCE(session_version, 1) AS sv FROM usuarios WHERE id = ?",
                (uid,),
            ).fetchone()
        invalidate_user_auth_cache(uid)
        if sv_row:
            session["sv"] = int(sv_row["sv"] or 1)
        registrar_auditoria(
            "CLAVE_PROPIA_ACTUALIZADA",
            usuario=uname,
            rol=rol,
            ip=ip_cliente(),
            ruta=request.path,
            metodo="POST",
            detalle="Usuario actualizó su propia contraseña.",
        )
        return jsonify({"ok": True, "mensaje": "Contraseña actualizada correctamente."})

    def _webauthn_rp_info() -> Tuple[str, List[str]]:
        """Determina rp_id y orígenes válidos para WebAuthn (Render/Cloudflare HTTPS y localhost)."""
        host = (request.host or "localhost").strip()
        rp_id = host.split(":")[0].lower() or "localhost"
        scheme = "https" if _is_https_request() else (request.scheme or "http")
        expected_origins = [f"{scheme}://{host}"]
        req_origin = (request.headers.get("Origin") or "").strip().rstrip("/")
        if req_origin:
            parsed_o = urlparse(req_origin)
            if parsed_o.hostname and parsed_o.hostname.lower() == rp_id and req_origin not in expected_origins:
                expected_origins.append(req_origin)
        if CANONICAL_PUBLIC_URL:
            parsed_c = urlparse(CANONICAL_PUBLIC_URL)
            if parsed_c.hostname and parsed_c.hostname.lower() == rp_id and CANONICAL_PUBLIC_URL not in expected_origins:
                expected_origins.append(CANONICAL_PUBLIC_URL)
        return rp_id, expected_origins

    def _infer_device_name(raw_name: str = "") -> str:
        clean = str(raw_name or "").strip()[:80]
        if clean:
            return clean
        ua = (request.headers.get("User-Agent") or "").lower()
        if "iphone" in ua:
            return "iPhone (Face ID / Touch ID)"
        if "ipad" in ua:
            return "iPad (Face ID / Touch ID)"
        if "android" in ua:
            return "Android (Huella / Rostro)"
        if "windows" in ua:
            return "Windows Hello"
        if "mac os" in ua or "macintosh" in ua:
            return "Mac (Touch ID)"
        return "Dispositivo biométrico"

    def _establish_authenticated_session(user: Dict[str, Any], next_url: str, evento: str, ruta: str) -> None:
        now_ts = int(time.time())
        sv = int(user.get("session_version", 1) or 1)
        clean_user = {k: v for k, v in user.items() if k != "session_version"}
        session.clear()
        session.permanent = True
        session["user"] = clean_user
        session["sv"] = sv
        session["sid"] = secrets.token_urlsafe(16)
        session["csrf_token"] = secrets.token_urlsafe(24)
        session["login_ts"] = now_ts
        session["last_seen"] = now_ts
        session["rotated_at"] = now_ts
        registrar_auditoria(
            evento,
            usuario=clean_user.get("username"),
            rol=clean_user.get("rol"),
            ip=ip_cliente(),
            ruta=ruta,
            metodo="POST",
            detalle=f"next={next_url}",
        )

    @app.route("/api/auth/passkeys", methods=["GET"])
    def api_list_my_passkeys():
        u = _sesion_vigente()
        if not u:
            return jsonify({"error": "Sesión requerida"}), 401
        ensure_auth_tables_ready()
        with get_db() as conn:
            items = list_user_passkeys(conn, str(u["id"]))
        return jsonify({"passkeys": items, "webauthn_enabled": bool(_webauthn is not None)})

    @app.route("/api/auth/passkeys/register/options", methods=["POST"])
    def api_passkey_register_options():
        if _webauthn is None:
            return jsonify({"error": "Módulo WebAuthn no disponible en el servidor."}), 503
        u = _sesion_vigente()
        if not u:
            return jsonify({"error": "Sesión requerida"}), 401
        ensure_auth_tables_ready()
        rp_id, _ = _webauthn_rp_info()
        with get_db() as conn:
            existing = list_user_passkeys(conn, str(u["id"]))
        exclude_creds = []
        for item in existing:
            try:
                exclude_creds.append(PublicKeyCredentialDescriptor(id=base64url_to_bytes(item["credential_id"])))
            except Exception:
                continue
        options = _webauthn.generate_registration_options(
            rp_id=rp_id,
            rp_name="Pizarra y Cuaderno de Envasado · Minalba",
            user_id=str(u["id"]).encode("utf-8"),
            user_name=str(u.get("username") or ""),
            user_display_name=str(u.get("nombre") or u.get("username") or ""),
            exclude_credentials=exclude_creds or None,
            authenticator_selection=AuthenticatorSelectionCriteria(
                authenticator_attachment=AuthenticatorAttachment.PLATFORM,
                resident_key=ResidentKeyRequirement.REQUIRED,
                user_verification=UserVerificationRequirement.REQUIRED,
            ),
        )
        session["webauthn_reg_challenge"] = bytes_to_base64url(options.challenge)
        session["webauthn_reg_ts"] = int(time.time())
        return current_app.response_class(options_to_json(options), mimetype="application/json")

    @app.route("/api/auth/passkeys/register/verify", methods=["POST"])
    def api_passkey_register_verify():
        if _webauthn is None:
            return jsonify({"error": "Módulo WebAuthn no disponible en el servidor."}), 503
        u = _sesion_vigente()
        if not u:
            return jsonify({"error": "Sesión requerida"}), 401
        challenge_b64 = str(session.pop("webauthn_reg_challenge", "") or "")
        reg_ts = int(session.pop("webauthn_reg_ts", 0) or 0)
        if not challenge_b64 or (int(time.time()) - reg_ts) > 300:
            return jsonify({"error": "El desafío biométrico expiró. Intenta nuevamente."}), 400
        data = request.get_json(silent=True) or {}
        cred_payload = data.get("credential") if isinstance(data.get("credential"), dict) else data
        device_name = _infer_device_name(data.get("device_name") or "")
        rp_id, expected_origins = _webauthn_rp_info()
        try:
            verified = _webauthn.verify_registration_response(
                credential=cred_payload,
                expected_challenge=base64url_to_bytes(challenge_b64),
                expected_rp_id=rp_id,
                expected_origin=expected_origins,
                require_user_verification=True,
            )
        except Exception as exc:
            registrar_auditoria(
                "PASSKEY_REGISTRO_ERROR",
                usuario=u.get("username"),
                rol=u.get("rol"),
                ip=ip_cliente(),
                ruta=request.path,
                metodo="POST",
                detalle=str(exc)[:180],
            )
            return jsonify({"error": "No se pudo verificar el registro biométrico. Intenta nuevamente."}), 400

        cred_id_b64 = bytes_to_base64url(verified.credential_id)
        pub_key_b64 = bytes_to_base64url(verified.credential_public_key)
        transports = ",".join(
            str(t) for t in ((cred_payload.get("response") or {}).get("transports") or []) if t
        )
        ensure_auth_tables_ready()
        with get_db() as conn:
            save_user_passkey(
                conn,
                user_id=str(u["id"]),
                credential_id=cred_id_b64,
                public_key_b64=pub_key_b64,
                sign_count=int(verified.sign_count or 0),
                transports=transports,
                device_name=device_name,
            )
            items = list_user_passkeys(conn, str(u["id"]))
        registrar_auditoria(
            "PASSKEY_REGISTRADA",
            usuario=u.get("username"),
            rol=u.get("rol"),
            ip=ip_cliente(),
            ruta=request.path,
            metodo="POST",
            detalle=f"Dispositivo biométrico registrado: {device_name}",
        )
        return jsonify({"ok": True, "device_name": device_name, "passkeys": items})

    @app.route("/api/auth/passkeys/<path:cred_id>", methods=["DELETE"])
    def api_delete_my_passkey(cred_id: str):
        u = _sesion_vigente()
        if not u:
            return jsonify({"error": "Sesión requerida"}), 401
        ensure_auth_tables_ready()
        with get_db() as conn:
            deleted = delete_user_passkey(conn, str(u["id"]), cred_id.strip())
            items = list_user_passkeys(conn, str(u["id"]))
        if not deleted:
            return jsonify({"error": "Dispositivo biométrico no encontrado."}), 404
        registrar_auditoria(
            "PASSKEY_ELIMINADA",
            usuario=u.get("username"),
            rol=u.get("rol"),
            ip=ip_cliente(),
            ruta=request.path,
            metodo="DELETE",
            detalle=f"Credencial biométrica eliminada ({cred_id[:16]}...)",
        )
        return jsonify({"ok": True, "passkeys": items})

    @app.route("/api/auth/passkeys/login/options", methods=["POST"])
    def api_passkey_login_options():
        if _webauthn is None:
            return jsonify({"error": "Acceso biométrico no disponible en el servidor."}), 503
        ip = ip_cliente()
        if _fallos_recientes(_login_fallos_ip, ip) >= LOGIN_MAX_FALLOS_IP:
            return jsonify({"error": "Demasiados intentos fallidos. Espera unos minutos."}), 429
        expected_login_csrf = session.get("login_csrf_token") or ""
        supplied_csrf = request.headers.get("X-CSRF-Token") or ""
        if expected_login_csrf and (not supplied_csrf or not secrets.compare_digest(expected_login_csrf, supplied_csrf)):
            return jsonify({"error": "Sesión de formulario expirada. Recarga la página."}), 403
        data = request.get_json(silent=True) or {}
        username = str(data.get("username") or "").strip().lower()[:120]
        rp_id, _ = _webauthn_rp_info()
        allow_creds = None
        if username:
            ensure_auth_tables_ready()
            with get_db() as conn:
                rows = list_passkey_ids_for_username(conn, username)
            if not rows:
                return jsonify({"error": "Este usuario aún no tiene huella/Face ID activado en este navegador. Ingresa con contraseña primero y actívalo."}), 404
            allow_creds = [PublicKeyCredentialDescriptor(id=base64url_to_bytes(r["credential_id"])) for r in rows]
        options = _webauthn.generate_authentication_options(
            rp_id=rp_id,
            allow_credentials=allow_creds,
            user_verification=UserVerificationRequirement.REQUIRED,
        )
        session["webauthn_auth_challenge"] = bytes_to_base64url(options.challenge)
        session["webauthn_auth_ts"] = int(time.time())
        return current_app.response_class(options_to_json(options), mimetype="application/json")

    @app.route("/api/auth/passkeys/login/verify", methods=["POST"])
    def api_passkey_login_verify():
        if _webauthn is None:
            return jsonify({"error": "Acceso biométrico no disponible en el servidor."}), 503
        ip = ip_cliente()
        if _fallos_recientes(_login_fallos_ip, ip) >= LOGIN_MAX_FALLOS_IP:
            return jsonify({"error": "Demasiados intentos fallidos. Espera unos minutos."}), 429
        expected_login_csrf = session.get("login_csrf_token") or ""
        supplied_csrf = request.headers.get("X-CSRF-Token") or ""
        if expected_login_csrf and (not supplied_csrf or not secrets.compare_digest(expected_login_csrf, supplied_csrf)):
            return jsonify({"error": "Sesión de formulario expirada. Recarga la página."}), 403
        challenge_b64 = str(session.pop("webauthn_auth_challenge", "") or "")
        auth_ts = int(session.pop("webauthn_auth_ts", 0) or 0)
        if not challenge_b64 or (int(time.time()) - auth_ts) > 300:
            return jsonify({"error": "El desafío biométrico expiró. Intenta nuevamente."}), 400
        data = request.get_json(silent=True) or {}
        cred_payload = data.get("credential") if isinstance(data.get("credential"), dict) else data
        next_url = next_url_seguro(data.get("next") or "/")
        cred_id_b64 = str(cred_payload.get("id") or cred_payload.get("rawId") or "").strip()
        if not cred_id_b64:
            _registrar_fallo(_login_fallos_ip, ip)
            return jsonify({"error": "Credencial biométrica incompleta."}), 400
        ensure_auth_tables_ready()
        with get_db() as conn:
            rec = get_passkey_with_user(conn, cred_id_b64)
        if not rec:
            _registrar_fallo(_login_fallos_ip, ip)
            return jsonify({"error": "Esta huella/Face ID no está registrada o el usuario está desactivado."}), 401
        rp_id, expected_origins = _webauthn_rp_info()
        try:
            verified = _webauthn.verify_authentication_response(
                credential=cred_payload,
                expected_challenge=base64url_to_bytes(challenge_b64),
                expected_rp_id=rp_id,
                expected_origin=expected_origins,
                credential_public_key=base64url_to_bytes(rec["public_key"]),
                credential_current_sign_count=int(rec["sign_count"] or 0),
                require_user_verification=True,
            )
        except Exception as exc:
            _registrar_fallo(_login_fallos_ip, ip)
            registrar_auditoria(
                "LOGIN_PASSKEY_FAIL",
                usuario=rec["user"].get("username"),
                ip=ip,
                ruta=request.path,
                metodo="POST",
                detalle=str(exc)[:180],
            )
            return jsonify({"error": "Verificación biométrica rechazada. Intenta nuevamente o usa tu contraseña."}), 401

        with get_db() as conn:
            update_passkey_usage(conn, cred_id_b64, int(verified.new_sign_count or 0), rec["user_id"])
        with _lock:
            _login_fallos_ip.pop(ip, None)
            _login_fallos_user.pop(str(rec["user"].get("username") or "").lower(), None)
        _establish_authenticated_session(rec["user"], next_url, "LOGIN_PASSKEY_OK", request.path)
        return jsonify({"ok": True, "redirect": next_url, "user": session.get("user")})

    @app.route("/api/auditoria", methods=["GET"])
    def api_auditoria():
        flush_auditoria()
        try:
            page = min(10000, max(1, int(request.args.get("page", 1))))
            per_page = max(1, min(100, int(request.args.get("per_page", 50))))
        except ValueError:
            return jsonify({"error": "Parámetros de paginación inválidos."}), 400
        evento_f = (request.args.get("evento") or "").strip()[:80]
        offset = (page - 1) * per_page

        t0 = time.perf_counter()
        with get_db() as conn:
            if evento_f:
                total = int(
                    conn.execute(
                        "SELECT COUNT(*) AS c FROM auditoria_seguridad WHERE evento = ?",
                        (evento_f,),
                    ).fetchone()["c"]
                )
                rows = conn.execute(
                    "SELECT id, timestamp, evento, usuario, rol, ip, ruta, metodo, detalle "
                    "FROM auditoria_seguridad WHERE evento = ? ORDER BY id DESC LIMIT ? OFFSET ?",
                    (evento_f, per_page, offset),
                ).fetchall()
            else:
                total = int(conn.execute("SELECT COUNT(*) AS c FROM auditoria_seguridad").fetchone()["c"])
                rows = conn.execute(
                    "SELECT id, timestamp, evento, usuario, rol, ip, ruta, metodo, detalle "
                    "FROM auditoria_seguridad ORDER BY id DESC LIMIT ? OFFSET ?",
                    (per_page, offset),
                ).fetchall()
        record_timing("db", (time.perf_counter() - t0) * 1000.0)
        total_pages = max(1, (total + per_page - 1) // per_page)
        items = [dict(r) for r in rows]
        return jsonify({
            "eventos": items,
            "items": items,
            "page": page,
            "per_page": per_page,
            "total": total,
            "total_pages": total_pages,
            "has_next": page < total_pages,
            "has_prev": page > 1,
        })

    @app.route("/api/auth/sso-verify", methods=["POST"])
    def api_auth_sso_verify():
        """
        Verificación SSO segura (cero exposición de hashes) para que Dashboard 4.0
        pueda autenticar a los mismos usuarios y contraseñas ya registrados en la Pizarra.
        """
        ip = ip_cliente()
        if _fallos_recientes(_login_fallos_ip, ip) >= LOGIN_MAX_FALLOS_IP:
            return jsonify({"ok": False, "error": "Demasiados intentos fallidos."}), 429
        data = request.get_json(silent=True) or {}
        username = str(data.get("username") or "").strip()[:120]
        password = str(data.get("password") or "").strip()[:128]
        if not username or not password:
            return jsonify({"ok": False, "error": "Credenciales incompletas."}), 400
        ukey = username.lower()
        if _fallos_recientes(_login_fallos_user, ukey) >= LOGIN_MAX_FALLOS_USUARIO:
            return jsonify({"ok": False, "error": "Demasiados intentos fallidos."}), 429
        u = verificar_usuario(username, password)
        if not u:
            _registrar_fallo(_login_fallos_ip, ip)
            _registrar_fallo(_login_fallos_user, ukey)
            registrar_auditoria("SSO_LOGIN_FAIL", usuario=ukey, ip=ip, ruta=request.path, metodo="POST", detalle="Dashboard 4.0 SSO")
            return jsonify({"ok": False, "error": "Credenciales inválidas."}), 401
        with _lock:
            _login_fallos_ip.pop(ip, None)
            _login_fallos_user.pop(ukey, None)
        registrar_auditoria("SSO_LOGIN_OK", usuario=u.get("username"), rol=u.get("rol"), ip=ip, ruta=request.path, metodo="POST", detalle="Dashboard 4.0 SSO")
        return jsonify({
            "ok": True,
            "user": {
                "username": u.get("username"),
                "nombre": u.get("nombre") or u.get("username"),
                "rol": u.get("rol") or "supervisor",
                "cargo": u.get("cargo") or "",
            },
        })

    @app.route("/healthz", methods=["GET"])
    def healthz():
        return jsonify({"status": "ok"})
