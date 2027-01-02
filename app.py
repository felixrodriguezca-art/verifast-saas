import os
import io
import re
import csv
import hmac
import time
import uuid
import json
import base64
import hashlib
import datetime
import urllib.parse
import urllib.request
import urllib.error
from http.cookies import SimpleCookie
from http.server import HTTPServer, BaseHTTPRequestHandler
from pypdf import PdfReader
from dotenv import load_dotenv

try:
    from verifast_saas.xlsx_builder import build_aeat_xlsx, classify_account_pgc
except ImportError:
    from xlsx_builder import build_aeat_xlsx, classify_account_pgc

try:
    from verifast_saas.fiscal_classifier import (
        apply_classification_to_invoice,
        detect_multiple_vat_rates,
        detect_pdf_fiscal_signals,
        sanitize_signals,
        summarize_invoices_303,
        EU_FOREIGN_VAT_RE,
        NON_EU_TAX_ID_RE,
    )
except ImportError:
    from fiscal_classifier import (
        apply_classification_to_invoice,
        detect_multiple_vat_rates,
        detect_pdf_fiscal_signals,
        sanitize_signals,
        summarize_invoices_303,
        EU_FOREIGN_VAT_RE,
        NON_EU_TAX_ID_RE,
    )

try:
    from verifast_saas.seo_pages import SEO_PAGES
except ImportError:
    try:
        from seo_pages import SEO_PAGES
    except ImportError:
        SEO_PAGES = {}

try:
    from verifast_saas.legal_pages import LEGAL_PAGES
except ImportError:
    try:
        from legal_pages import LEGAL_PAGES
    except ImportError:
        LEGAL_PAGES = {}

try:
    from verifast_saas.blog_pages import BLOG_PAGES, BLOG_ARTICLE_SLUGS, BLOG_LASTMOD
except ImportError:
    try:
        from blog_pages import BLOG_PAGES, BLOG_ARTICLE_SLUGS, BLOG_LASTMOD
    except ImportError:
        BLOG_PAGES = {}
        BLOG_ARTICLE_SLUGS = []
        BLOG_LASTMOD = "2026-12-26"

# Cargar exclusivamente variables de entorno locales de verifast_saas
load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))

PORT = int(os.getenv("PORT", "8765"))
HOST = os.getenv("HOST", "0.0.0.0" if os.getenv("PORT") else "127.0.0.1")
PUBLIC_URL = os.getenv("RENDER_EXTERNAL_URL", "https://verifast.es")
GOOGLE_SITE_VERIFICATION = os.getenv("GOOGLE_SITE_VERIFICATION", "")

# Sal efímera por proceso únicamente como respaldo para anti-abuso de prueba gratuita si falta IP_HASH_SALT/LICENSE_SALT
_EPHEMERAL_PROCESS_SALT = os.urandom(16).hex()

STRIPE_PAYMENT_URLS = {
    "trimestral": "https://buy.stripe.com/dRm6oJcrhc8N5bm1Xr3ZK00",
    "anual": "https://buy.stripe.com/28E00l76X2yd47i8lP3ZK03",
    "gestoria": "https://buy.stripe.com/28EeVf2QH3Ch1Za0Tn3ZK04",
}

PLAN_LABELS = {
    "19": "Pase Trimestral Express (19 €)",
    "49": "Autónomo Pro Anual (49 €)",
    "99": "Licencia Gestoría / Agencia (99 €)",
    "pilot_4t": "Piloto 4T",
}

MAX_FREE_REAL_PDFS = 3
MAX_FREE_REAL_EXPORTS = 1
MAX_FREE_DEMO_EXPORTS = 2
MAX_BATCH_INVOICES = 60  # Tope técnico por lote/exportación para proteger los 512 MB de RAM en Render
PLAN_19_MAX_INVOICES = 150
MAX_POST_PAYLOAD_BYTES = 16 * 1024 * 1024      # 16 MB máx. por petición POST (subidas PDF / export)
MAX_CLASSIFY_PAYLOAD_BYTES = 256 * 1024        # 256 KB máx. en POST /api/classify-invoices
CLASSIFY_MAX_REQUESTS = 60                     # Máx. 60 reclasificaciones/min por IP hash
CLASSIFY_WINDOW_SECONDS = 60
EXTRACTED_SIGNALS_CACHE_MAX = 4000

# Almacenes en memoria RAM (sin base de datos; sin almacenar datos personales de facturas)
QUOTA_STORE = {}              # Cuotas de prueba gratuita (por IP hash / cookie vf_sid)
LICENSE_USAGE_STORE = {}      # Contadores de uso por licencia/sesión (sub = session_id o id de clave manual)
AUTH_RATE_LIMIT = {}          # Rate-limit por IP hash para /api/unlock, verificación Stripe y /api/classify-invoices
EXTRACTED_SIGNALS_CACHE = {}  # Solo señales fiscales no personales (ej. importacion_dua, foreign_eu, multi_vat) indexadas por extract_id/huella

UNLOCK_MAX_FAILURES = 8
UNLOCK_WINDOW_SECONDS = 900
STRIPE_VERIFY_MAX_ATTEMPTS = 15
STRIPE_VERIFY_WINDOW_SECONDS = 900


def _now_utc() -> datetime.datetime:
    return datetime.datetime.now(datetime.timezone.utc)


def _parse_iso_utc(iso_str: str):
    if not iso_str or not isinstance(iso_str, str):
        return None
    try:
        s = iso_str.strip()
        if s.endswith("Z"):
            s = s[:-1] + "+00:00"
        dt = datetime.datetime.fromisoformat(s)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=datetime.timezone.utc)
        return dt.astimezone(datetime.timezone.utc)
    except Exception:
        return None


def _is_cookie_secure() -> bool:
    """Secure=True por defecto (producción HTTPS). Solo desactivable por entorno para tests HTTP locales."""
    raw = os.getenv("COOKIE_SECURE", "").strip().lower()
    if raw in ("0", "false", "no"):
        return False
    return True


def _get_session_secret() -> str:
    return os.getenv("SESSION_SECRET", "").strip()


def _get_license_salt() -> str:
    return os.getenv("LICENSE_SALT", "").strip()


def _get_ip_hash_salt() -> str:
    """Lee IP_HASH_SALT, o deriva de LICENSE_SALT. Nunca usa una sal fija hardcodeada."""
    return (
        os.getenv("IP_HASH_SALT", "").strip()
        or _get_license_salt()
        or _EPHEMERAL_PROCESS_SALT
    )


def hash_license_key(raw_key: str, salt: str) -> str:
    normalized = str(raw_key or "").strip().upper()
    return hashlib.sha256(f"{salt}:{normalized}".encode("utf-8")).hexdigest()


def _b64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _b64url_decode(s: str) -> bytes:
    pad = "=" * (-len(s) % 4)
    return base64.urlsafe_b64decode(s + pad)


def sign_session_token(subject_id: str, plan: str, expires_at_iso: str, max_invoices) -> str:
    """Firma una sesión de licencia con HMAC-SHA256 usando SESSION_SECRET. Falla cerrado si falta el secreto."""
    secret = _get_session_secret()
    if not secret:
        return ""
    payload = {
        "sub": str(subject_id),
        "plan": str(plan),
        "expires_at": str(expires_at_iso),
        "max_invoices": int(max_invoices) if max_invoices is not None else None,
        "iat": int(time.time()),
    }
    payload_b64 = _b64url_encode(json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8"))
    sig = hmac.new(secret.encode("utf-8"), payload_b64.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{payload_b64}.{sig}"


def verify_session_token(token: str):
    """Verifica la firma HMAC-SHA256 y la caducidad UTC de la cookie vf_session. Falla cerrado ante cualquier error."""
    secret = _get_session_secret()
    if not secret or not token or "." not in token:
        return None
    try:
        payload_b64, sig = token.split(".", 1)
        expected_sig = hmac.new(secret.encode("utf-8"), payload_b64.encode("ascii"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_sig):
            return None
        payload = json.loads(_b64url_decode(payload_b64).decode("utf-8"))
        sub = str(payload.get("sub", "")).strip()
        plan = str(payload.get("plan", "")).strip()
        expires_at = str(payload.get("expires_at", "")).strip()
        exp_dt = _parse_iso_utc(expires_at)
        if not sub or not plan or not exp_dt:
            return None
        if _now_utc() >= exp_dt:
            return None
        max_inv = payload.get("max_invoices", None)
        if max_inv is not None:
            max_inv = int(max_inv)
        return {
            "sub": sub,
            "plan": plan,
            "plan_label": PLAN_LABELS.get(plan, f"Plan {plan}"),
            "expires_at": exp_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
            "max_invoices": max_inv,
        }
    except Exception:
        return None


def _get_fiscal_token_secret() -> str:
    return _get_session_secret() or _get_ip_hash_salt()


def _sign_fiscal_ctx(extract_id: str, signals: list, motivo_lectura: str, no_text_detected: bool, factura_corregida_ref: str = "") -> str:
    """Firma con HMAC-SHA256 el contexto fiscal extraído en servidor (incluyendo factura_corregida_ref) para evitar manipulación."""
    payload = {
        "eid": str(extract_id or ""),
        "s": sanitize_signals(signals),
        "ml": str(motivo_lectura or ""),
        "nt": bool(no_text_detected),
        "fcr": str(factura_corregida_ref or "").strip().upper(),
    }
    raw = json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
    p_b64 = _b64url_encode(raw)
    sig = hmac.new(_get_fiscal_token_secret().encode("utf-8"), p_b64.encode("ascii"), hashlib.sha256).digest()
    return f"{p_b64}.{_b64url_encode(sig)}"


def _verify_fiscal_ctx(token: str):
    """Verifica el token HMAC de contexto fiscal; devuelve dict si es íntegro o None si fue alterado/inválido."""
    if not token or "." not in token:
        return None
    try:
        p_b64, s_b64 = token.split(".", 1)
        expected = hmac.new(_get_fiscal_token_secret().encode("utf-8"), p_b64.encode("ascii"), hashlib.sha256).digest()
        if not hmac.compare_digest(_b64url_decode(s_b64), expected):
            return None
        data = json.loads(_b64url_decode(p_b64).decode("utf-8"))
        return {
            "eid": str(data.get("eid", "")),
            "signals": sanitize_signals(data.get("s", [])),
            "motivo_lectura": str(data.get("ml", "") or ""),
            "no_text_detected": bool(data.get("nt", False)),
            "factura_corregida_ref": str(data.get("fcr", "") or "").strip().upper(),
        }
    except Exception:
        return None


def _cache_extracted_fiscal_ctx(extract_id: str, huella: str, signals: list, motivo_lectura: str, no_text_detected: bool, factura_corregida_ref: str = ""):
    """Guarda en RAM acotada las señales fiscales extraídas del PDF por extract_id y huella original."""
    entry = {
        "signals": sanitize_signals(signals),
        "motivo_lectura": str(motivo_lectura or ""),
        "no_text_detected": bool(no_text_detected),
        "factura_corregida_ref": str(factura_corregida_ref or "").strip().upper(),
    }
    while len(EXTRACTED_SIGNALS_CACHE) >= EXTRACTED_SIGNALS_CACHE_MAX:
        EXTRACTED_SIGNALS_CACHE.pop(next(iter(EXTRACTED_SIGNALS_CACHE)))
    if extract_id:
        EXTRACTED_SIGNALS_CACHE[f"eid:{extract_id}"] = entry
    if huella:
        EXTRACTED_SIGNALS_CACHE[f"h:{huella}"] = entry


def _restore_server_fiscal_context(inv: dict) -> dict:
    """
    Reconstruye en servidor el contexto fiscal autoritativo de una factura antes de clasificar/exportar:
      - Ignora cualquier clasificación o emparejamiento previo enviado por el cliente.
      - Reutiliza factura_corregida_ref ÚNICAMENTE desde el token HMAC verificado o caché del servidor
        (nunca confía en un factura_corregida_ref falsificado por el cliente).
      - Combina (unión restrictiva) señales del token HMAC, caché del servidor y payload.
    """
    for forged_key in (
        "incluida_303", "clasificacion_303", "motivo_fiscal", "es_abono",
        "emparejada_neto_cero", "emparejada_negativa", "par_tipo", "par_ref",
    ):
        inv.pop(forged_key, None)

    merged_signals = set(sanitize_signals(inv.get("fiscal_signals")))
    motivo_lectura = str(inv.get("motivo_lectura", "") or "").strip()
    no_text = bool(inv.get("no_text_detected", False))
    server_fcr = ""
    had_server_ctx = False

    tok_ctx = _verify_fiscal_ctx(str(inv.get("fiscal_token", "") or ""))
    if tok_ctx:
        had_server_ctx = True
        merged_signals.update(tok_ctx["signals"])
        if tok_ctx["motivo_lectura"] and not motivo_lectura:
            motivo_lectura = tok_ctx["motivo_lectura"]
        if tok_ctx["no_text_detected"]:
            no_text = True
        if tok_ctx["factura_corregida_ref"]:
            server_fcr = tok_ctx["factura_corregida_ref"]

    eid = str(inv.get("extract_id", "") or "").strip()
    huella = str(inv.get("huella_sha256", "") or "").strip()
    for cache_key in (f"eid:{eid}" if eid else "", f"h:{huella}" if huella else ""):
        if not cache_key:
            continue
        cached = EXTRACTED_SIGNALS_CACHE.get(cache_key)
        if cached:
            had_server_ctx = True
            merged_signals.update(cached["signals"])
            if cached["motivo_lectura"] and not motivo_lectura:
                motivo_lectura = cached["motivo_lectura"]
            if cached["no_text_detected"]:
                no_text = True
            if cached.get("factura_corregida_ref") and not server_fcr:
                server_fcr = cached["factura_corregida_ref"]

    inv["fiscal_signals"] = sorted(merged_signals)
    # Solo aceptar factura_corregida_ref avalada por token HMAC o caché del servidor (evita emparejamientos falsificados)
    inv["factura_corregida_ref"] = server_fcr if had_server_ctx else ""
    if motivo_lectura:
        inv["motivo_lectura"] = motivo_lectura
    if no_text:
        inv["no_text_detected"] = True
    if eid or merged_signals or motivo_lectura or no_text or server_fcr:
        inv["fiscal_token"] = _sign_fiscal_ctx(eid, inv["fiscal_signals"], motivo_lectura, no_text, server_fcr)
    return inv


def _check_rate_limit(bucket_key: str, max_attempts: int, window_seconds: int) -> bool:
    """Devuelve True si el cliente está dentro del límite; False si debe devolverse 429."""
    now = time.time()
    timestamps = AUTH_RATE_LIMIT.get(bucket_key, [])
    timestamps = [t for t in timestamps if now - t < window_seconds]
    AUTH_RATE_LIMIT[bucket_key] = timestamps
    return len(timestamps) < max_attempts


def _record_rate_limit_hit(bucket_key: str, window_seconds: int):
    now = time.time()
    timestamps = AUTH_RATE_LIMIT.get(bucket_key, [])
    timestamps = [t for t in timestamps if now - t < window_seconds]
    timestamps.append(now)
    AUTH_RATE_LIMIT[bucket_key] = timestamps


def _load_manual_license_entries() -> list:
    raw = os.getenv("LICENSE_KEYS_JSON", "").strip()
    if not raw:
        return []
    try:
        parsed = json.loads(raw)
        if isinstance(parsed, list):
            return [e for e in parsed if isinstance(e, dict)]
        if isinstance(parsed, dict):
            return [v for v in parsed.values() if isinstance(v, dict)]
    except Exception:
        return []
    return []


def fetch_stripe_checkout_session(session_id: str) -> dict:
    """
    Consulta la API oficial de Stripe (solo lectura) con STRIPE_RESTRICTED_KEY para verificar una Checkout Session.
    """
    api_key = os.getenv("STRIPE_RESTRICTED_KEY", "").strip()
    if not api_key:
        raise RuntimeError("STRIPE_RESTRICTED_KEY_MISSING")
    clean_sid = urllib.parse.quote(str(session_id).strip(), safe="")
    url = f"https://api.stripe.com/v1/checkout/sessions/{clean_sid}?expand[]=line_items"
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Stripe-Version": "2024-06-20",
        },
        method="GET",
    )
    with urllib.request.urlopen(req, timeout=12) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _resolve_plan_from_stripe_session(session: dict) -> str:
    """
    Asigna el plan ('19', '49', '99') únicamente por payment_link (plink_...) o price_id (price_...)
    configurados en variables de entorno. Nunca se apoya solo en amount_total.
    """
    plink_map = {}
    for plan_code, env_name in (("19", "STRIPE_PLINK_19"), ("49", "STRIPE_PLINK_49"), ("99", "STRIPE_PLINK_99")):
        val = os.getenv(env_name, "").strip()
        if val:
            plink_map[val] = plan_code

    price_map = {}
    for plan_code, env_name in (("19", "STRIPE_PRICE_19"), ("49", "STRIPE_PRICE_49"), ("99", "STRIPE_PRICE_99")):
        val = os.getenv(env_name, "").strip()
        if val:
            price_map[val] = plan_code

    raw_plink = session.get("payment_link")
    plink_id = raw_plink.get("id", "") if isinstance(raw_plink, dict) else str(raw_plink or "").strip()
    if plink_id and plink_id in plink_map:
        return plink_map[plink_id]

    line_items = session.get("line_items", {})
    items_data = line_items.get("data", []) if isinstance(line_items, dict) else []
    for item in items_data:
        price_obj = item.get("price") if isinstance(item, dict) else None
        price_id = price_obj.get("id", "") if isinstance(price_obj, dict) else str(price_obj or "").strip()
        if price_id and price_id in price_map:
            return price_map[price_id]

    return ""


def verify_stripe_session_for_unlock(session_id: str) -> tuple:
    """
    Verifica una Checkout Session de Stripe y devuelve (ok, payload_or_reason_code, message).
    Falla cerrado si falta STRIPE_RESTRICTED_KEY, SESSION_SECRET, si no está pagada/completa o si está caducada.
    """
    sid = str(session_id or "").strip()
    if not sid or not re.match(r"^cs_(?:live|test)_[A-Za-z0-9]+$", sid):
        return False, "invalid_session", "El identificador de pago de Stripe no es válido. Escribe a info@verifast.es con tu justificante."

    if not _get_session_secret():
        return False, "server_config", "La verificación automática no está disponible temporalmente. Escribe a info@verifast.es con tu justificante de Stripe."

    if not os.getenv("STRIPE_RESTRICTED_KEY", "").strip():
        return False, "stripe_not_configured", "La verificación automática con Stripe no está configurada. Escribe a info@verifast.es con tu justificante de pago."

    try:
        sess = fetch_stripe_checkout_session(sid)
    except urllib.error.HTTPError:
        return False, "stripe_rejected", "No pudimos validar esa sesión de pago en Stripe. Escribe a info@verifast.es con tu justificante."
    except Exception:
        return False, "stripe_error", "No pudimos conectar con Stripe para verificar tu pago. Reintenta en unos segundos o escribe a info@verifast.es."

    if not isinstance(sess, dict):
        return False, "stripe_invalid", "Respuesta inválida de Stripe. Escribe a info@verifast.es."

    if sess.get("payment_status") != "paid":
        return False, "not_paid", "El pago todavía no figura como completado en Stripe. Si ya te han cobrado, escribe a info@verifast.es."
    if sess.get("status") != "complete":
        return False, "not_complete", "La sesión de pago no está completada. Si ya te han cobrado, escribe a info@verifast.es."
    if sess.get("mode") != "payment":
        return False, "invalid_mode", "Modo de sesión de Stripe no reconocido. Escribe a info@verifast.es."
    if str(sess.get("currency", "")).lower() != "eur":
        return False, "invalid_currency", "Divisa de pago no válida para esta licencia. Escribe a info@verifast.es."

    plan = _resolve_plan_from_stripe_session(sess)
    if plan not in ("19", "49", "99"):
        return False, "unknown_plan", "No pudimos identificar el plan contratado en Stripe. Escribe a info@verifast.es con tu justificante."

    created_ts = sess.get("created")
    try:
        created_ts = int(created_ts)
    except Exception:
        created_ts = 0
    if created_ts <= 0:
        return False, "invalid_created", "No pudimos determinar la fecha del pago en Stripe. Escribe a info@verifast.es."

    duration_days = 90 if plan == "19" else 365
    created_dt = datetime.datetime.fromtimestamp(created_ts, tz=datetime.timezone.utc)
    expires_dt = created_dt + datetime.timedelta(days=duration_days)
    if _now_utc() >= expires_dt:
        return False, "expired", "Esta licencia de Stripe ya ha caducado. Puedes contratar un nuevo periodo o escribir a info@verifast.es."

    max_invoices = PLAN_19_MAX_INVOICES if plan == "19" else None
    expires_iso = expires_dt.strftime("%Y-%m-%dT%H:%M:%SZ")
    return True, {
        "sub": sid,
        "plan": plan,
        "plan_label": PLAN_LABELS.get(plan, f"Plan {plan}"),
        "expires_at": expires_iso,
        "max_invoices": max_invoices,
    }, "Licencia activada correctamente."

# Telemetría de embudo en tiempo real
FUNNEL_STATS = {
    "started_at": datetime.datetime.now().isoformat(),
    "page_views": 0,
    "seo_page_views": 0,
    "blog_page_views": 0,
    "demo_loads": 0,
    "pdfs_extracted": 0,
    "free_sample_excel_exports": 0,
    "pro_excel_exports": 0,
    "excel_exports": 0,
    "paywall_opens": 0,
    "quota_blocks": 0,
    "stripe_clicks_total": 0,
    "stripe_clicks_by_plan": {
        "trimestral": 0,
        "anual": 0,
        "gestoria": 0,
    },
}

# Directorio de CIFs oficiales de grandes emisores en España (respaldo cuando el CIF va en imagen/logo en el PDF)
KNOWN_CORPORATE_CIFS = {
    "corte ingles": ("A28017895", "EL CORTE INGLÉS, S.A."),
    "corte inglés": ("A28017895", "EL CORTE INGLÉS, S.A."),
    "octopus energy": ("B40563082", "Octopus Energy España, S.L.U."),
    "union fenosa": ("A63222533", "Unión Fenosa Distribución, S.A."),
    "unión fenosa": ("A63222533", "Unión Fenosa Distribución, S.A."),
    "naturgy": ("A08431090", "Naturgy Iberia, S.A."),
    "iberdrola": ("A95758389", "Iberdrola Clientes, S.A.U."),
    "endesa": ("A81948077", "Endesa Energía, S.A.U."),
    "telefonica": ("A82018474", "Telefónica de España, S.A.U."),
    "telefónica": ("A82018474", "Telefónica de España, S.A.U."),
    "movistar": ("A82018474", "Telefónica de España, S.A.U."),
    "o2online": ("A82018474", "Telefónica de España, S.A.U."),
    "tarifa o2": ("A82018474", "Telefónica de España, S.A.U."),
    "vodafone": ("A80907397", "Vodafone España, S.A.U."),
    "orange": ("A81948077", "Orange Espagne, S.A.U."),
    "digi spain": ("B84919760", "DIGI Spain Telecom, S.L.U."),
    "amazon": ("W0185696E", "Amazon Web Services EMEA SARL"),
    "mercadona": ("A46103834", "Mercadona, S.A."),
    "repsol": ("A80298839", "Repsol Comercial de Productos Petrolíferos, S.A."),
    "leroy merlin": ("A78601903", "Leroy Merlin España, S.L.U."),
    "ikea": ("A28812618", "IKEA Ibérica, S.A.U."),
}


def compute_integrity_hash(nif_emisor: str, num_factura: str, fecha: str, cuota_iva: float, total: float, prev_hash: str = "") -> str:
    """
    Calcula la huella digital SHA-256 de control de integridad para el registro contable.
    """
    payload = (
        f"IDEmisorFactura={str(nif_emisor).strip().upper()}&"
        f"NumSerieFactura={str(num_factura).strip()}&"
        f"FechaExpedicionFactura={str(fecha).strip()}&"
        f"TipoFactura=F1&"
        f"CuotaTotal={float(cuota_iva):.2f}&"
        f"ImporteTotal={float(total):.2f}&"
        f"Huella={str(prev_hash).strip()}"
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest().upper()


def extract_text_from_pdf_bytes(pdf_bytes: bytes) -> str:
    text = ""
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    except Exception as e:
        print(f"[!] Error leyendo PDF: {e}", flush=True)
    return text.strip()


def _dedup_doubled_line(line: str) -> str:
    """
    Corrige el artefacto típico de PDFs donde el texto en negrita se duplica en la misma línea
    (ej: 'DATOS DE LA FACTURADATOS DE LA FACTURA' -> 'DATOS DE LA FACTURA').
    """
    s = line.strip()
    n = len(s)
    if n >= 6 and n % 2 == 0 and s[: n // 2].strip() == s[n // 2 :].strip():
        return s[: n // 2].strip()
    return s


def _is_generic_boilerplate_line(line: str) -> bool:
    """Detecta cabeceras o frases genéricas de facturas que NUNCA son la razón social de un proveedor."""
    low = _dedup_doubled_line(line).lower().strip(" .:;-_#*")
    if len(low) < 3:
        return True
    exact_only_labels = (
        "cliente", "receptor", "destinatario", "emisor", "proveedor", "titular",
        "madrid", "barcelona", "valencia", "sevilla", "bilbao", "vigo"
    )
    if low in exact_only_labels:
        return True
    if re.match(r"^(?:cliente|receptor|destinatario|emisor|proveedor|titular)\s*[:.-]", low):
        return True
    boilerplate_prefixes = (
        "factura", "datos de la factura", "datos del cliente", "datos del emisor",
        "datos fiscales", "datos de facturación", "datos de facturacion", "datos del suministro",
        "puedes pagar", "puede pagar", "pago online", "forma de pago", "formas de pago",
        "método de pago", "metodo de pago", "transferencia", "domiciliación",
        "fecha", "número", "numero", "nº", "n.º", "concepto", "descripción", "descripcion",
        "cantidad", "precio", "importe", "base imponible", "subtotal", "total", "iva", "irpf",
        "resumen", "detalle", "página", "pagina", "original", "copia", "duplicado",
        "gracias por", "atención al cliente", "atencion al cliente", "www.", "http",
        "teléfono", "telefono", "tel.", "email", "correo", "dirección", "direccion",
        "código postal", "codigo postal", "iban", "swift", "bic", "vencimiento", "estado",
        "periodo de facturación", "periodo de facturacion", "consumo", "potencia", "energía"
    )
    if low in boilerplate_prefixes:
        return True
    for p in boilerplate_prefixes:
        if low.startswith(p):
            return True
    if not re.search(r"[a-záéíóúñA-ZÁÉÍÓÚÑ]{3,}", low):
        return True
    return False


def _clean_vendor_name(raw_name: str) -> str:
    """
    Limpia la razón social del proveedor:
    - Quita prefijos como 'Comercializadora:', 'Distribuidora:', 'Emisor:', 'Proveedor:'
    - Quita NIFs/CIFs pegados (incluso entre paréntesis) y direcciones tras '|' o 'Calle'/'Avda.'
    - Conserva el punto final en formas societarias (S.L., S.A., S.L.U., S.A.U.) y sufijos útiles (hasta 110 chars).
    """
    name = _dedup_doubled_line(raw_name)
    # Quitar prefijos de etiquetas
    name = re.sub(
        r"^(?:comercializadora|distribuidora|emisor|proveedor|raz[óo]n\s+social|empresa|facturado\s+por|vendedor)\s*[:.-]+\s*",
        "", name, flags=re.IGNORECASE
    )
    # Quitar NIF/CIF pegados (con o sin paréntesis)
    name = re.sub(
        r"\(\s*(?:NIF|CIF|DNI|VAT|N\.I\.F\.|C\.I\.F\.)?\s*[:#.-]?\s*[A-Z0-9-]{8,12}\s*\)",
        "", name, flags=re.IGNORECASE
    )
    name = re.sub(r"\b(?:NIF|CIF|DNI|VAT|N\.I\.F\.|C\.I\.F\.)\s*[:#.-]?\s*[A-Z0-9-]{8,12}\b", "", name, flags=re.IGNORECASE)
    name = re.sub(r"\b([A-HJNP-SUVW][-\s]?\d{7}[-\s]?[0-9A-J]|\d{8}[-\s]?[A-Z]|[XYZ][-\s]?\d{7}[-\s]?[A-Z])\b", "", name, flags=re.IGNORECASE)

    # Cortar frases legales boilerplate largas que a veces siguen a la razón social
    name = re.split(
        r"\s+(?:ha\s+emitido|inscrit[ao]\s+en|con\s+domicilio|domicilio\s+social|registro\s+mercantil)\b",
        name, flags=re.IGNORECASE
    )[0]

    # Cortar antes de marcadores de cliente/receptor que puedan ir pegados en la misma línea (PDFs de 2 columnas)
    name = re.split(
        r"\s+(?:cliente|datos\s+del\s+cliente|facturar\s+a|receptor|destinatario|a\s+la\s+atenci[óo]n\s+de|cif/?nif|n\.?i\.?f\.?|c\.?i\.?f\.?)\b",
        name, flags=re.IGNORECASE
    )[0]

    # Si tras una forma societaria (S.L., SL, S.A., Limited, etc.) viene texto pegado de otra columna
    # (p. ej. el nombre del cliente: "EMPRESA AUTOSUBASTAS SL NOMBRE CLIENTE"), recortar justo tras la forma societaria,
    # conservando únicamente sufijos de sucursal/división precedidos de guión o paréntesis ("- División Galicia", "(España)").
    corp_tail_m = re.search(
        r"\b(S\.L\.U\.|S\.A\.U\.|S\.L\.P\.|S\.L\.|S\.A\.|S\.C\.P\.|S\.COOP\.|S\.A\.R\.L\.|SLU|SAU|SLP|SL|SA|SARL|GMBH|LIMITED|LTD\.?|L\.L\.C\.|LLC|INC\.?)(?=\s+[^\s\-–—(])",
        name, flags=re.IGNORECASE
    )
    if corp_tail_m:
        tail_after = name[corp_tail_m.end():].strip()
        # No cortar si es un complemento societario legítimo tipo "y Cía" o "Unipersonal"
        if not re.match(r"^(?:unipersonal|espa[ñn]a|iberia|europe|eu|emea|y\s+c[ií]a)\b", tail_after, flags=re.IGNORECASE):
            name = name[:corp_tail_m.end()]

    # Si hay separadores de dirección como '|' o 'Calle'/'C/'/'Avda.', cortar antes
    name = name.split("|")[0]
    name = re.split(r"\s+(?:Calle|C/|Avda\.?|Avenida|Paseo|Plaza|Pol[íi]gono)\b", name, flags=re.IGNORECASE)[0]

    name = re.sub(r"\s{2,}", " ", name).strip(" ,:;-|/")
    # Conservar el punto final si termina en forma societaria española (S.L., S.A., S.L.U., S.A.U., S.L.P., S.C., C.B., S.COOP.)
    if name.endswith(".") and not re.search(
        r"\b(?:S\.L\.U\.|S\.A\.U\.|S\.L\.P\.|S\.L\.|S\.A\.|S\.C\.P\.|S\.C\.|C\.B\.|S\.COOP\.|S\.A\.R\.L\.)$",
        name, flags=re.IGNORECASE
    ):
        name = name.rstrip(".").strip()
    return name[:110]


def _extract_vendor_from_filename(filename: str) -> str:
    base = os.path.splitext(os.path.basename(filename))[0]
    base = re.sub(r"(?:factura|fra|fac|recibo|ticket|invoice|202\d|\d+)", " ", base, flags=re.IGNORECASE)
    base = re.sub(r"[_\-.]+", " ", base)
    base = re.sub(r"\s{2,}", " ", base).strip()
    return f"{base.title()} (Editable)" if len(base) >= 3 else "Factura Escaneada (Completar Importe)"


def _split_emitter_and_client_lines(raw_lines: list) -> tuple:
    """
    Separa las líneas pertenecientes al bloque de cliente/receptor frente a las del emisor/proveedor,
    evitando confundir el CIF o razón social del cliente con el del proveedor real.
    Devuelve (explicit_emitter_lines, emitter_lines, client_lines).
    """
    explicit_emitter_re = re.compile(
        r"^(?:emisor|proveedor|datos\s+del\s+emisor|facturado\s+por|vendedor|comercializadora)\s*[:.-]?(?:\s|$)",
        re.IGNORECASE
    )
    client_start_re = re.compile(
        r"^(?:datos\s+del\s+cliente|cliente|receptor|destinatario|facturar\s+a|estimado\s+cliente|a\s+la\s+atenci[óo]n\s+de)\s*[:.-]?(?:\s|$)",
        re.IGNORECASE
    )
    section_break_re = re.compile(
        r"^(?:factura|fra\.?|datos\s+de\s+la\s+factura|concepto|descripci[óo]n|detalle|resumen|base\s+imponible|subtotal|importe|total|cantidad|precio|servicios)\b",
        re.IGNORECASE
    )

    explicit_emitter_lines = []
    emitter_lines = []
    client_lines = []
    in_client_block = False
    client_block_depth = 0

    for ln in raw_lines:
        if explicit_emitter_re.search(ln):
            in_client_block = False
            client_block_depth = 0
            explicit_emitter_lines.append(ln)
            emitter_lines.append(ln)
            continue

        if client_start_re.search(ln):
            in_client_block = True
            client_block_depth = 0
            client_lines.append(ln)
            continue

        if in_client_block:
            if section_break_re.search(ln) or client_block_depth >= 4:
                in_client_block = False
                client_block_depth = 0
                emitter_lines.append(ln)
            else:
                client_lines.append(ln)
                client_block_depth += 1
        else:
            emitter_lines.append(ln)

    return explicit_emitter_lines, emitter_lines, client_lines


def heuristic_parse_spanish_invoice(text: str, filename: str = "factura.pdf") -> dict:
    """
    Analizador determinista de alta precisión para facturas españolas (v5).
    - Separa el bloque de Emisor/Proveedor del bloque de Cliente/Receptor.
    - Soporta formatos 'FACTURA Nº 2026/5512', 'FACTURA N.º 2026/5512', 'FACTURA Nº: 2026-5512', 'FRA. Nº ...'.
    - Detecta operaciones exentas de IVA (seguros, recibos) sin inventar el 21%.
    - Soporta fechas en español con o sin 'de' y espacios de no separación (\xa0).
    - Marca 'REVISAR' si falta un dato clave en lugar de inventarlo.
    """
    norm_text = text.replace("\xa0", " ")
    raw_lines = [_dedup_doubled_line(ln.strip()) for ln in norm_text.splitlines() if ln.strip()]
    low_text = norm_text.lower()

    explicit_emitter_lines, emitter_lines, client_lines = _split_emitter_and_client_lines(raw_lines)
    emitter_text = "\n".join(emitter_lines) if emitter_lines else norm_text
    explicit_emitter_text = "\n".join(explicit_emitter_lines)
    emitter_low = emitter_text.lower()

    # 1. Extraer CIFs/NIFs priorizando el bloque del EMISOR (excluyendo bloque Cliente)
    labeled_cif_pattern = r"(?:C\.?I\.?F\.?|N\.?I\.?F\.?)\s*(?:N[º°.]?)?\s*[:#.-]?\s*([A-HJNP-SUVW][-\s]?\d{7}[-\s]?[0-9A-J])\b"
    corp_cif_pattern = r"\b([A-HJNP-SUVW][-\s]?\d{7}[-\s]?[0-9A-J])\b"
    person_nif_pattern = r"\b(\d{8}[-\s]?[A-Z]|[XYZ][-\s]?\d{7}[-\s]?[A-Z])\b"

    # Descartar códigos que aparezcan justo tras "Recibo nº" o "Póliza"
    recibo_codes = set()
    for m in re.finditer(r"(?:recibo\s*n[º°.]?|p[óo]liza\s*n[º°.]?)\s*[:#.-]?\s*([A-Z0-9-]+)", norm_text, re.IGNORECASE):
        recibo_codes.add(re.sub(r"[-\s]", "", m.group(1).upper()))

    inv_label_prefix_re = re.compile(
        r"(?:n\.?\s*[º°]\.?\s*(?:de\s*)?factura|factura(?:\s+(?:venta|rectificativa|de\s+abono))?|abono\s+venta|fra\.?)\s*[:#.-]?\s*$",
        re.IGNORECASE,
    )

    def _extract_ids_from_text(src: str):
        src_up = src.upper()
        l_cifs = []
        for m in re.finditer(labeled_cif_pattern, src_up):
            c = re.sub(r"[-\s]", "", m.group(1))
            if c not in recibo_codes and c not in l_cifs:
                l_cifs.append(c)
        c_cifs = list(l_cifs)
        for m in re.finditer(corp_cif_pattern, src_up):
            c = re.sub(r"[-\s]", "", m.group(1))
            if c in recibo_codes:
                continue
            # No capturar como CIF un código tipo F+8 dígitos que vaya justo detrás de "Nº factura" / "Factura venta"
            prefix = src[max(0, m.start() - 32):m.start()]
            if inv_label_prefix_re.search(prefix) and c not in l_cifs:
                continue
            if c not in c_cifs:
                c_cifs.append(c)
        if not l_cifs and len(c_cifs) > 1:
            c_cifs.sort(key=lambda c: 0 if c[0] in "ABEJUW" else 1)
        p_nifs = []
        for m in re.finditer(person_nif_pattern, src_up):
            p = re.sub(r"[-\s]", "", m.group(1))
            if p not in p_nifs:
                p_nifs.append(p)
        return c_cifs, p_nifs

    explicit_cifs, explicit_pnifs = _extract_ids_from_text(explicit_emitter_text) if explicit_emitter_text else ([], [])
    emitter_cifs, emitter_pnifs = _extract_ids_from_text(emitter_text)
    client_cifs, client_pnifs = _extract_ids_from_text("\n".join(client_lines)) if client_lines else ([], [])
    all_doc_cifs, all_doc_pnifs = _extract_ids_from_text(norm_text)

    # Detectar señales fiscales (extranjero UE/no-UE, intracomunitaria, ISP, DUA, bien de inversión, exenta)
    fiscal_signals = detect_pdf_fiscal_signals(emitter_text, norm_text)

    # Extraer VAT/Tax ID extranjero del bloque emisor (ej. IE3668997OH, LU26375245, GB..., EIN...)
    foreign_emitter_ids = []
    for fre in (EU_FOREIGN_VAT_RE, NON_EU_TAX_ID_RE):
        for fm in fre.finditer(emitter_text):
            raw_fid = fm.group(0).strip()
            # Extraer solo el código sin etiqueta previa ("VAT ID: IE3668997OH" -> "IE3668997OH")
            code_m = re.search(r"([A-Z]{2,3}[-\s]?[A-Z0-9-]{6,14}|EIN\s*[:#.-]?\s*\d{2}-?\d{7})", raw_fid, re.IGNORECASE)
            if code_m:
                fid = re.sub(r"\s+", " ", code_m.group(1).strip().upper())
                if fid not in foreign_emitter_ids:
                    foreign_emitter_ids.append(fid)

    is_emitter_foreign = ("foreign_eu" in fiscal_signals) or ("foreign_non_eu" in fiscal_signals) or bool(foreign_emitter_ids)

    corp_cifs = explicit_cifs or emitter_cifs
    person_nifs = explicit_pnifs or emitter_pnifs
    # Solo caer al documento completo si NO es emisor extranjero y NO había bloque cliente separado
    if not corp_cifs and not person_nifs and not is_emitter_foreign and not client_lines:
        corp_cifs = all_doc_cifs
        person_nifs = all_doc_pnifs

    all_nifs = list(dict.fromkeys(all_doc_cifs + all_doc_pnifs + foreign_emitter_ids))

    # 2. Extraer Proveedor / Razón Social (priorizando EMISOR explícito y bloque emisor, nunca cliente)
    proveedor = ""
    known_cif_override = ""

    # 2a. Línea etiquetada explícitamente como EMISOR: / PROVEEDOR:
    for ln in explicit_emitter_lines:
        cleaned = _clean_vendor_name(ln)
        if len(cleaned) >= 3 and not _is_generic_boilerplate_line(cleaned):
            proveedor = cleaned
            break

    # 2b. Directorio de grandes emisores en el bloque emisor (solo si el emisor no es extranjero)
    if not proveedor and not is_emitter_foreign:
        for kw, (k_cif, k_name) in KNOWN_CORPORATE_CIFS.items():
            if kw in emitter_low:
                proveedor = k_name
                known_cif_override = k_cif
                break

    corp_regex = re.compile(
        r"\b(?:S\.?L\.?U\.?|S\.?A\.?U\.?|S\.?L\.?P\.?|S\.?L\.?|S\.?A\.?|S\.?C\.?P\.?|S\.?COOP\.?|C\.?B\.?|S\.?A\.?R\.?L\.?|GMBH|LTD|LIMITED|INC\.?|LLC|L\.L\.C\.|CORP\.?|B\.V\.|S\.A\.S\.|S\.R\.L\.)\b",
        re.IGNORECASE
    )

    # 2c. Líneas con forma societaria en el bloque emisor (excluyendo cliente)
    if not proveedor:
        candidates = []
        for ln in emitter_lines:
            cleaned = _clean_vendor_name(ln)
            if corp_regex.search(ln) and len(cleaned) >= 3 and not _is_generic_boilerplate_line(cleaned):
                is_distrib = "distribuidora" in ln.lower()
                candidates.append((1 if is_distrib else 0, cleaned))
        if candidates:
            candidates.sort(key=lambda x: x[0])
            proveedor = candidates[0][1]

    # 2d. Buscar alrededor del NIF/CIF/VAT del emisor (captura autónomos persona física o extranjeros)
    if not proveedor and (corp_cifs or person_nifs or foreign_emitter_ids):
        target_nif = corp_cifs[0] if corp_cifs else (foreign_emitter_ids[0] if foreign_emitter_ids else person_nifs[0])
        target_norm = re.sub(r"[-\s]", "", target_nif.upper())
        for idx, ln in enumerate(emitter_lines):
            if target_norm in re.sub(r"[-\s]", "", ln.upper()):
                same_line = _clean_vendor_name(ln)
                if len(same_line) >= 4 and not _is_generic_boilerplate_line(same_line):
                    proveedor = same_line
                    break
                for back in (1, 2):
                    if idx - back >= 0:
                        prev_ln = _clean_vendor_name(emitter_lines[idx - back])
                        if len(prev_ln) >= 4 and not _is_generic_boilerplate_line(prev_ln):
                            proveedor = prev_ln
                            break
                if proveedor:
                    break

    if not proveedor:
        proveedor = "REVISAR"

    # 3. Asignar NIF/CIF/VAT del Emisor (sin inventar B00000000 ni robar el del cliente)
    if foreign_emitter_ids and not corp_cifs:
        nif_proveedor = foreign_emitter_ids[0]
    elif corp_cifs:
        nif_proveedor = corp_cifs[0]
    elif known_cif_override:
        nif_proveedor = known_cif_override
    elif person_nifs and not corp_regex.search(proveedor):
        nif_proveedor = person_nifs[0]
    elif person_nifs and not is_emitter_foreign:
        nif_proveedor = person_nifs[0]
    else:
        nif_proveedor = "REVISAR"

    # 4. Extraer Fecha de expedición (con o sin "de", y sin inventar la fecha de hoy)
    months_es = {
        "enero": "01", "ene": "01", "febrero": "02", "feb": "02", "marzo": "03", "mar": "03",
        "abril": "04", "abr": "04", "mayo": "05", "may": "05", "junio": "06", "jun": "06",
        "julio": "07", "jul": "07", "agosto": "08", "ago": "08", "septiembre": "09",
        "setiembre": "09", "sep": "09", "octubre": "10", "oct": "10", "noviembre": "11",
        "nov": "11", "diciembre": "12", "dic": "12"
    }
    fecha = "REVISAR"
    date_num_match = re.search(r"\b(\d{2})[/.-](\d{2})[/.-](20[12]\d)\b", norm_text)
    date_iso_match = re.search(r"\b(20[12]\d)[/.-](\d{2})[/.-](\d{2})\b", norm_text)
    date_text_match = re.search(
        r"\b(\d{1,2})\s*(?:de\s+)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\.?\s*(?:de\s+|del\s+)?(20[12]\d)\b",
        norm_text, re.IGNORECASE
    )
    date_mdy_es_match = re.search(
        r"\b(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre|ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)\.?\s+(\d{1,2}),\s*(20[12]\d)\b",
        norm_text, re.IGNORECASE
    )
    if date_num_match:
        d, m, y = date_num_match.groups()
        if 1 <= int(m) <= 12 and 1 <= int(d) <= 31:
            fecha = f"{y}-{m}-{d}"
    elif date_iso_match:
        y, m, d = date_iso_match.groups()
        if 1 <= int(m) <= 12 and 1 <= int(d) <= 31:
            fecha = f"{y}-{m}-{d}"
    elif date_text_match:
        d, m_name, y = date_text_match.groups()
        m = months_es.get(m_name.lower(), "01")
        fecha = f"{y}-{m}-{int(d):02d}"
    elif date_mdy_es_match:
        m_name, d, y = date_mdy_es_match.groups()
        m = months_es.get(m_name.lower(), "01")
        fecha = f"{y}-{m}-{int(d):02d}"

    # 5. Extraer referencia de factura corregida (en abonos/rectificativas) y Nº de factura PROPIO
    num_marker = r"(?:n\.?\s*[º°]\.?|n[úu]m(?:ero)?\.?|no\.|n\.(?!\s*i\.?\s*f\b)|#)"

    factura_corregida_ref = ""
    corr_m = re.search(
        r"(?:n\.?\s*[º°]\.?\s*factura\s+corregida|factura\s+(?:corregida|rectificada)|rectifica\s+a(?:\s+la\s+factura)?)\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{2,26})",
        norm_text, re.IGNORECASE
    )
    if corr_m:
        cand_corr = corr_m.group(1).strip(" .,:;-_/")
        if any(ch.isdigit() for ch in cand_corr):
            factura_corregida_ref = cand_corr.upper()

    is_credit_note_doc = ("abono_rectificativa" in fiscal_signals) or bool(factura_corregida_ref)

    num_factura = ""
    credit_note_num_patterns = [
        r"\babono\s+venta\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{3,26})",
        rf"\b(?:factura\s+rectificativa|nota\s+de\s+abono|factura\s+de\s+abono|credit\s+note)\s*{num_marker}?\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{{2,26}})",
        rf"\babono\s*{num_marker}\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{{2,26}})",
    ]
    standard_inv_num_patterns = [
        rf"\b(?:factura(?:\s+(?:rectificativa|de\s+abono|simplificada))?|nota\s+de\s+abono|fra\.?)\s*{num_marker}\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{{2,26}})",
        rf"(?:n[úu]mero\s+de\s+factura|{num_marker}\s*(?:de\s*)?factura(?!\s+(?:corregida|rectificada))|{num_marker}\s*(?:de\s*)?venta|invoice\s*(?:no\.?|number|#))\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{{2,26}})",
        r"\b(?:factura\s+venta|abono\s+venta)\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{3,26})",
        r"\b(?:factura(?!\s+(?:corregida|rectificada))|fra\.?|serie)\s*[:#.-]?\s+([A-Z0-9][A-Z0-9/_-]{3,26})",
        rf"\brecibo\s*{num_marker}?\s*[:#.-]?\s*([A-Z0-9][A-Z0-9/_-]{{3,24}})",
    ]
    inv_num_patterns = (credit_note_num_patterns + standard_inv_num_patterns) if is_credit_note_doc else standard_inv_num_patterns

    # Solo bloquear CIF/NIF reales del emisor o del cliente (NO descartar números de factura tipo F + 8 dígitos)
    detected_party_ids = {nif_proveedor} | set(client_cifs) | set(client_pnifs) | set(foreign_emitter_ids)
    if nif_proveedor and nif_proveedor != "REVISAR":
        detected_party_ids.add(re.sub(r"[-\s.]", "", nif_proveedor.upper()))
    for cid in list(emitter_cifs) + list(emitter_pnifs):
        if cid and not re.match(r"^F\d{8}$", cid):
            detected_party_ids.add(cid)
    blacklist_tokens = detected_party_ids | {"2020", "2021", "2022", "2023", "2024", "2025", "2026", "2027"}
    if is_credit_note_doc and factura_corregida_ref:
        # En abonos/rectificativas, NUNCA devolver silenciosamente el número de la factura corregida como número propio
        blacklist_tokens.add(factura_corregida_ref)

    for pat in inv_num_patterns:
        for m in re.finditer(pat, norm_text, re.IGNORECASE):
            cand = m.group(1).strip(" .,:;-_/")
            if not any(ch.isdigit() for ch in cand):
                continue
            if cand.upper() in blacklist_tokens or re.sub(r"[-\s.]", "", cand.upper()) in blacklist_tokens:
                continue
            if re.match(r"^\d{2}[/.-]\d{2}[/.-]\d{4}$", cand) or re.match(r"^\d{4}[/.-]\d{2}[/.-]\d{2}$", cand):
                continue
            num_factura = cand.upper()
            break
        if num_factura:
            break

    if not num_factura:
        num_factura = "REVISAR"

    # 6. Extraer importes y detectar correctamente operaciones exentas (0% IVA), mixtas (IVA21 + No sujeto) y abonos
    def parse_euro_floats(s: str) -> list:
        vals = []
        for m in re.finditer(r"(?<!\d)(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})(?!\d)\s*(?!%|€/\s*kWh|€/\s*d[íi]a|kWh)", s, re.IGNORECASE):
            raw_num = m.group(1)
            if "," in raw_num and "." in raw_num:
                cleaned = raw_num.replace(".", "").replace(",", ".") if raw_num.rfind(",") > raw_num.rfind(".") else raw_num.replace(",", "")
            else:
                cleaned = raw_num.replace(",", ".")
            try:
                v = float(cleaned)
                if 0.01 <= v <= 500000.0:
                    vals.append(round(v, 2))
            except ValueError:
                pass
        return vals

    all_amounts = parse_euro_floats(norm_text)

    # Detectar importes negativos explícitos en totales/bases/IVA de factura (abonos / rectificativas),
    # evitando confundir líneas de descuento negativo ('Descuento total: -15,00') o retención IRPF ('IRPF total: -67,50'),
    # y SIN enmascarar un abono real donde base o cuota_iva sí vengan negativos aunque el total haya perdido el signo.
    explicit_invoice_total_matches = re.findall(
        r"(?:total\s+eur\s+iva\s+incl\.?|total\s+factura|total\s+a\s+pagar|importe\s+total|total\s+con\s+iva|total\s+en\s+eur|total\s+eur(?!\s+iva\s+excl)|total\s+euros|total\s*\(?€\)?|a\s+pagar)\s*[:€$]?\s*(-?)\s*(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})",
        norm_text, re.IGNORECASE
    )
    generic_total_matches = []
    for m_tot in re.finditer(
        r"(?<!\w)total\s*[:€$]?\s*(-?)\s*(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})",
        norm_text, re.IGNORECASE
    ):
        prefix_before_total = norm_text[max(0, m_tot.start() - 28):m_tot.start()].lower()
        if re.search(r"(?:descuento|dto\.?|retenci[óo]n|irpf|ahorro|bonificaci[óo]n|iva|cuota)\s*$", prefix_before_total):
            continue
        generic_total_matches.append((m_tot.group(1), m_tot.group(2)))

    signed_total_matches = explicit_invoice_total_matches or generic_total_matches
    has_negative_explicit_total = any(sign == "-" for sign, _ in explicit_invoice_total_matches)
    has_positive_explicit_total = any(sign == "" for sign, _ in explicit_invoice_total_matches)
    has_negative_generic_total = any(sign == "-" for sign, _ in generic_total_matches)
    has_negative_base = bool(re.search(
        r"(?:base\s+imponible|subtotal)\s*[:€$]?\s*-\s*\d{1,3}(?:[.,]\d{3})*[.,]\d{2}",
        norm_text, re.IGNORECASE
    ))
    has_negative_iva = bool(re.search(
        r"(?:cuota\s+iva|importe\s+iva|iva\s*\(?\s*\d{1,2}(?:[.,]00)?\s*%?\)?)\s*[:€$]?\s*-\s*\d{1,3}(?:[.,]\d{3})*[.,]\d{2}",
        norm_text, re.IGNORECASE
    ))
    is_negative_invoice = (
        has_negative_explicit_total
        or has_negative_base
        or has_negative_iva
        or (has_negative_generic_total and not has_positive_explicit_total)
    )
    if is_negative_invoice and "abono_rectificativa" not in fiscal_signals:
        fiscal_signals.append("abono_rectificativa")

    # Detectar facturas con varios tipos de IVA simultáneos (ej. 21 % y 10 % a la vez) o mixtas (IVA21 + No sujeto)
    multi_vat_rates = detect_multiple_vat_rates(norm_text)
    is_multi_vat = len(multi_vat_rates) >= 2
    if is_multi_vat and "multi_vat" not in fiscal_signals:
        fiscal_signals.append("multi_vat")
    is_mixed_no_sujeto = "mixed_vat_no_sujeto" in fiscal_signals

    has_positive_spanish_rate = bool(re.search(r"(?:\b(?:21(?:[.,]00)?|10(?:[.,]00)?|4(?:[.,]00)?)\s*%|\biva\s*(?:21|10|4)\b)", norm_text, re.IGNORECASE))
    has_explicit_zero_or_isp = bool(re.search(
        r"(?:\b(?:exent[ao]|sin\s+iva|no\s+sujet[ao]|reverse\s+charge|inversi[óo]n\s+del\s+sujeto\s+pasivo|"
        r"art[íi]culo\s+196\s+de\s+la\s+directiva|2006/112/cee|p[óo]liza|seguro|recibos?)\b|"
        r"\b(?:iva|i\.v\.a\.|vat)\s*\(?\s*0(?:[.,]00)?\s*%|\b0(?:[.,]00)?\s*%\s*(?:iva|i\.v\.a\.|vat)\b|\(\s*0(?:[.,]00)?\s*%\s*\))",
        norm_text, re.IGNORECASE
    ))
    has_explicit_iva_word = bool(re.search(r"\b(?:iva|i\.v\.a\.)\b", norm_text, re.IGNORECASE))

    if is_multi_vat or is_mixed_no_sujeto:
        # No inventar un único tipo ni un tipo medio cuando coexisten varios tipos de IVA o parte no sujeta
        tipo_iva = 0
    elif has_explicit_zero_or_isp and not has_positive_spanish_rate:
        tipo_iva = 0
    elif not has_positive_spanish_rate and not has_explicit_iva_word:
        tipo_iva = 0
    elif re.search(r"(?:\b21(?:[.,]00)?\s*%|\biva\s*21\b)", norm_text, re.IGNORECASE):
        tipo_iva = 21
    elif re.search(r"(?:\b10(?:[.,]00)?\s*%|\biva\s*10\b)", norm_text, re.IGNORECASE):
        tipo_iva = 10
    elif re.search(r"(?:\b4(?:[.,]00)?\s*%|\biva\s*4\b)", norm_text, re.IGNORECASE):
        tipo_iva = 4
    else:
        tipo_iva = 21

    tipo_irpf = 0
    if re.search(r"(?:irpf|retenci[óo]n).*?\b19(?:[.,]00)?\s*%", norm_text, re.IGNORECASE):
        tipo_irpf = 19
    elif re.search(r"(?:irpf|retenci[óo]n).*?\b15(?:[.,]00)?\s*%", norm_text, re.IGNORECASE):
        tipo_irpf = 15
    elif re.search(r"(?:irpf|retenci[óo]n).*?\b7(?:[.,]00)?\s*%", norm_text, re.IGNORECASE):
        tipo_irpf = 7

    total_candidates = []
    for _, raw_val in signed_total_matches:
        total_candidates.extend(parse_euro_floats(raw_val))

    # Extraer también bloques etiquetados de Base IVA excl. e Importe IVA (p. ej. ERP con "Total EUR IVA excl." / "Importe IVA" / "Total EUR IVA incl.")
    labeled_base_excl = []
    for m in re.finditer(
        r"(?:total\s+eur\s+iva\s+excl\.?|base\s+imponible\s+total|total\s+base\s+imponible)\s*[:€$]?\s*-?\s*(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})",
        norm_text, re.IGNORECASE
    ):
        labeled_base_excl.extend(parse_euro_floats(m.group(1)))

    labeled_iva_amounts = []
    for m in re.finditer(
        r"(?:importe\s+iva|cuota\s+iva|total\s+iva)\s*[:€$]?\s*-?\s*(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})",
        norm_text, re.IGNORECASE
    ):
        labeled_iva_amounts.extend(parse_euro_floats(m.group(1)))

    non_rate_amounts = [v for v in all_amounts if v not in (21.0, 10.0, 4.0, 19.0, 15.0, 7.0)] or all_amounts
    max_doc_amount = max(non_rate_amounts) if non_rate_amounts else 0.0

    matched_triplet = None
    if is_multi_vat:
        # En factura multi-IVA: leer total y sumar bases/cuotas etiquetadas si existen, sin forzar un tipo único
        total = max(total_candidates) if total_candidates else max_doc_amount
        per_rate_bases = []
        for m in re.finditer(r"base(?:\s+imponible)?\s*(?:al\s+)?(?:21|10|4)(?:[.,]00)?\s*%\s*[:€$]?\s*(-?\s*\d{1,3}(?:[.,]\d{3})*[.,]\d{2})", norm_text, re.IGNORECASE):
            per_rate_bases.extend(parse_euro_floats(m.group(1)))
        per_rate_ivas = []
        for m in re.finditer(r"(?:cuota\s+)?iva\s*(?:21|10|4)(?:[.,]00)?\s*%\s*[:€$]?\s*(-?\s*\d{1,3}(?:[.,]\d{3})*[.,]\d{2})", norm_text, re.IGNORECASE):
            per_rate_ivas.extend(parse_euro_floats(m.group(1)))
        base_imponible = round(sum(per_rate_bases), 2) if len(per_rate_bases) >= 2 else 0.0
        cuota_iva = round(sum(per_rate_ivas), 2) if len(per_rate_ivas) >= 2 else 0.0
        cuota_irpf = 0.0
    elif is_mixed_no_sujeto:
        # Factura mixta (parte con IVA21/IVA10/IVA4 + parte No sujeto / Exenta): leer base total, cuota IVA real y total real
        total = max(total_candidates) if total_candidates else max_doc_amount
        found_mixed = None
        for b_c in labeled_base_excl:
            for i_c in labeled_iva_amounts:
                if abs(round(b_c + i_c, 2) - total) <= 0.05:
                    found_mixed = (b_c, i_c, total)
                    break
            if found_mixed:
                break
        if not found_mixed and labeled_iva_amounts and total > 0:
            for i_c in labeled_iva_amounts:
                if 0 < i_c < total:
                    found_mixed = (round(total - i_c, 2), i_c, total)
                    break
        if not found_mixed and labeled_base_excl and total > 0:
            for b_c in labeled_base_excl:
                if 0 < b_c <= total:
                    found_mixed = (b_c, round(total - b_c, 2), total)
                    break
        if found_mixed:
            base_imponible, cuota_iva, total = found_mixed
        else:
            # Fallback por búsqueda de terna (b + i == total) en los importes del documento
            unique_desc = sorted(set(non_rate_amounts), reverse=True)
            base_imponible, cuota_iva = total, 0.0
            for b_c in unique_desc:
                if b_c >= total:
                    continue
                rem = round(total - b_c, 2)
                if any(abs(a - rem) <= 0.02 for a in all_amounts) and rem > 0:
                    base_imponible, cuota_iva = b_c, rem
                    break
        cuota_irpf = 0.0
    else:
        if tipo_iva > 0:
            unique_desc = sorted(set(non_rate_amounts), reverse=True)
            amount_set = set(all_amounts)
            for t_cand in unique_desc:
                if max_doc_amount >= 5.0 and (t_cand < 2.0 or t_cand < max_doc_amount * 0.45):
                    continue
                for rate in (tipo_iva, 21, 10, 4):
                    for b_cand in unique_desc:
                        if b_cand >= t_cand:
                            continue
                        c_expected = round(b_cand * (rate / 100.0), 2)
                        irpf_expected = round(b_cand * (tipo_irpf / 100.0), 2)
                        t_expected = round(b_cand + c_expected - irpf_expected, 2)
                        if abs(t_cand - t_expected) <= 0.02:
                            has_cuota_in_doc = any(abs(a - c_expected) <= 0.02 for a in amount_set)
                            if has_cuota_in_doc or t_cand == max_doc_amount or (total_candidates and t_cand in total_candidates):
                                matched_triplet = (b_cand, rate, round(t_cand - b_cand + irpf_expected, 2), t_cand)
                                break
                    if matched_triplet:
                        break
                if matched_triplet:
                    break

        if matched_triplet:
            base_imponible, tipo_iva, cuota_iva, total = matched_triplet
            cuota_irpf = round(base_imponible * (tipo_irpf / 100.0), 2)
        else:
            if total_candidates and max(total_candidates) >= max_doc_amount * 0.5:
                total = max(total_candidates)
            elif max_doc_amount > 0:
                total = max_doc_amount
            else:
                total = 0.0

            divisor = 1.0 + (tipo_iva / 100.0) - (tipo_irpf / 100.0)
            base_imponible = round(total / divisor, 2) if divisor > 0 else total
            cuota_iva = round(base_imponible * (tipo_iva / 100.0), 2)
            cuota_irpf = round(base_imponible * (tipo_irpf / 100.0), 2)
            diff = round(total - (base_imponible + cuota_iva - cuota_irpf), 2)
            if abs(diff) <= 0.05 and total > 0 and tipo_iva > 0:
                cuota_iva = round(cuota_iva + diff, 2)

    if is_negative_invoice:
        base_imponible = -abs(base_imponible)
        cuota_iva = -abs(cuota_iva)
        cuota_irpf = -abs(cuota_irpf)
        total = -abs(total)

    # Clasificar concepto contable orientativo (621-629) usando las reglas unificadas de xlsx_builder
    concepto = classify_account_pgc(low_text)
    if "importacion_dua" in fiscal_signals and "dua" not in concepto.lower():
        concepto = f"Importación / DUA — {concepto}"

    final_total = round(total, 2) if (is_multi_vat or is_mixed_no_sujeto) else round(base_imponible + cuota_iva - cuota_irpf, 2)

    result = {
        "fecha": fecha,
        "num_factura": num_factura,
        "factura_corregida_ref": factura_corregida_ref,
        "proveedor": proveedor,
        "nif": nif_proveedor,
        "concepto": concepto,
        "base_imponible": base_imponible,
        "tipo_iva": "Mixto" if (is_multi_vat or is_mixed_no_sujeto) else tipo_iva,
        "es_iva_mixto": bool(is_multi_vat or is_mixed_no_sujeto),
        "cuota_iva": cuota_iva,
        "tipo_irpf": tipo_irpf,
        "cuota_irpf": cuota_irpf,
        "total": final_total,
        "categoria_aeat": concepto,
        "deducible_100": True,
        "integrity_status": "Verificado - Huella generada",
        "fiscal_signals": fiscal_signals,
    }
    return apply_classification_to_invoice(result, raw_text=norm_text)


def analyze_invoice_with_ai_or_fallback(text: str, filename: str = "factura.pdf", pdf_bytes: bytes = b"") -> dict:
    """
    Ejecuta el motor determinista fiscal español en memoria RAM sin llamadas a IAs externas.
    """
    heuristic_res = heuristic_parse_spanish_invoice(text, filename)
    return heuristic_res


def _get_quota_bucket(key: str) -> dict:
    if key not in QUOTA_STORE:
        QUOTA_STORE[key] = {"real_pdfs": 0, "free_real_exports": 0, "demo_exports": 0}
    return QUOTA_STORE[key]


def _get_license_usage(subject_id: str) -> int:
    return int(LICENSE_USAGE_STORE.get(subject_id, {}).get("pdfs", 0))


def _increment_license_usage(subject_id: str) -> int:
    if subject_id not in LICENSE_USAGE_STORE:
        LICENSE_USAGE_STORE[subject_id] = {"pdfs": 0}
    LICENSE_USAGE_STORE[subject_id]["pdfs"] += 1
    return LICENSE_USAGE_STORE[subject_id]["pdfs"]


def _build_cookie_header(name: str, value: str, max_age: int) -> str:
    sec = "; Secure" if _is_cookie_secure() else ""
    return f"{name}={value}; Path=/; Max-Age={int(max_age)}; HttpOnly; SameSite=Lax{sec}"


def _build_clear_cookie_header(name: str) -> str:
    sec = "; Secure" if _is_cookie_secure() else ""
    return f"{name}=; Path=/; Max-Age=0; Expires=Thu, 01 Jan 1970 00:00:00 GMT; HttpOnly; SameSite=Lax{sec}"


class VeriFastHandler(BaseHTTPRequestHandler):
    def _parse_cookies(self) -> dict:
        cookie_hdr = self.headers.get("Cookie", "")
        parsed = {}
        if cookie_hdr:
            c = SimpleCookie()
            try:
                c.load(cookie_hdr)
                for k, morsel in c.items():
                    parsed[k] = morsel.value.strip()
            except Exception:
                pass
        return parsed

    def _resolve_client_identity(self):
        xff = self.headers.get("X-Forwarded-For", "")
        raw_ip = xff.split(",")[0].strip() if xff else (self.client_address[0] if self.client_address else "0.0.0.0")
        ip_salt = _get_ip_hash_salt()
        ip_hash = hashlib.sha256(f"{raw_ip}|{ip_salt}".encode("utf-8")).hexdigest()[:16]

        cookies = self._parse_cookies()
        sid = cookies.get("vf_sid", "")
        is_new_sid = False
        if not sid or len(sid) < 8:
            sid = uuid.uuid4().hex[:16]
            is_new_sid = True
        return f"ip:{ip_hash}", f"sid:{sid}", sid, is_new_sid

    def _get_verified_session(self):
        cookies = self._parse_cookies()
        raw_tok = cookies.get("vf_session", "")
        return verify_session_token(raw_tok)

    def _build_session_cookie_for_record(self, rec: dict) -> str:
        exp_dt = _parse_iso_utc(rec["expires_at"])
        remaining_secs = max(60, int((exp_dt - _now_utc()).total_seconds())) if exp_dt else 86400
        tok = sign_session_token(rec["sub"], rec["plan"], rec["expires_at"], rec.get("max_invoices"))
        if not tok:
            return ""
        return _build_cookie_header("vf_session", tok, remaining_secs)

    def _get_usage_counts(self, ip_key: str, sid_key: str) -> dict:
        b_ip = _get_quota_bucket(ip_key)
        b_sid = _get_quota_bucket(sid_key)
        return {
            "real_pdfs": max(b_ip["real_pdfs"], b_sid["real_pdfs"]),
            "free_real_exports": max(b_ip["free_real_exports"], b_sid["free_real_exports"]),
            "demo_exports": max(b_ip["demo_exports"], b_sid["demo_exports"]),
        }

    def _increment_usage(self, ip_key: str, sid_key: str, field: str):
        b_ip = _get_quota_bucket(ip_key)
        b_sid = _get_quota_bucket(sid_key)
        updated = max(b_ip[field], b_sid[field]) + 1
        b_ip[field] = updated
        b_sid[field] = updated

    def _send_json(self, data: dict, status: int = 200, set_sid: str = "", extra_cookies: list = None):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if set_sid:
            self.send_header("Set-Cookie", _build_cookie_header("vf_sid", set_sid, 2592000))
        if extra_cookies:
            for c_hdr in extra_cookies:
                if c_hdr:
                    self.send_header("Set-Cookie", c_hdr)
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html_bytes: bytes, status: int = 200, set_sid: str = "", noindex: bool = False, extra_cookies: list = None):
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(html_bytes)))
        if noindex:
            self.send_header("X-Robots-Tag", "noindex, nofollow, noarchive, nosnippet")
        if set_sid:
            self.send_header("Set-Cookie", _build_cookie_header("vf_sid", set_sid, 2592000))
        if extra_cookies:
            for c_hdr in extra_cookies:
                if c_hdr:
                    self.send_header("Set-Cookie", c_hdr)
        self.end_headers()
        self.wfile.write(html_bytes)

    def _send_redirect(self, location: str, set_sid: str = "", extra_cookies: list = None):
        self.send_response(302)
        self.send_header("Location", location)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Referrer-Policy", "no-referrer")
        if set_sid:
            self.send_header("Set-Cookie", _build_cookie_header("vf_sid", set_sid, 2592000))
        if extra_cookies:
            for c_hdr in extra_cookies:
                if c_hdr:
                    self.send_header("Set-Cookie", c_hdr)
        self.end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_GET(self):
        parsed_url = urllib.parse.urlparse(self.path)
        clean_path = parsed_url.path.rstrip("/") or "/"
        ip_key, sid_key, sid, is_new_sid = self._resolve_client_identity()
        cookie_to_set = sid if is_new_sid else ""

        if clean_path == "/":
            qs = urllib.parse.parse_qs(parsed_url.query)
            stripe_sid = (qs.get("session_id", [""])[0] or "").strip()
            if stripe_sid:
                # Verificación automática en servidor tras retorno desde Stripe Payment Link
                rl_key = f"stripe:{ip_key}"
                if not _check_rate_limit(rl_key, STRIPE_VERIFY_MAX_ATTEMPTS, STRIPE_VERIFY_WINDOW_SECONDS):
                    self._send_redirect("/?stripe_status=error&reason=rate_limited", set_sid=cookie_to_set)
                    return
                _record_rate_limit_hit(rl_key, STRIPE_VERIFY_WINDOW_SECONDS)
                ok, result, _msg = verify_stripe_session_for_unlock(stripe_sid)
                if ok:
                    sess_cookie = self._build_session_cookie_for_record(result)
                    if sess_cookie:
                        self._send_redirect("/?stripe_status=ok", set_sid=cookie_to_set, extra_cookies=[sess_cookie])
                        return
                    self._send_redirect("/?stripe_status=error&reason=server_config", set_sid=cookie_to_set)
                    return
                self._send_redirect(f"/?stripe_status=error&reason={urllib.parse.quote(str(result))}", set_sid=cookie_to_set)
                return

            FUNNEL_STATS["page_views"] += 1
            index_path = os.path.join(os.path.dirname(__file__), "index.html")
            with open(index_path, "rb") as f:
                content = f.read()
            if GOOGLE_SITE_VERIFICATION:
                meta_tag = f'<meta name="google-site-verification" content="{GOOGLE_SITE_VERIFICATION}" />\n  </head>'.encode("utf-8")
                content = content.replace(b"</head>", meta_tag, 1)
            self._send_html(content, 200, set_sid=cookie_to_set)

        elif clean_path.lstrip("/") in SEO_PAGES:
            FUNNEL_STATS["seo_page_views"] += 1
            slug = clean_path.lstrip("/")
            html_str = SEO_PAGES[slug]
            self._send_html(html_str.encode("utf-8"), 200, set_sid=cookie_to_set)

        elif clean_path.lstrip("/") in BLOG_PAGES:
            FUNNEL_STATS["blog_page_views"] += 1
            slug = clean_path.lstrip("/")
            html_str = BLOG_PAGES[slug]
            self._send_html(html_str.encode("utf-8"), 200, set_sid=cookie_to_set)

        elif clean_path.lstrip("/") in LEGAL_PAGES:
            slug = clean_path.lstrip("/")
            html_str = LEGAL_PAGES[slug]
            self._send_html(html_str.encode("utf-8"), 200, set_sid=cookie_to_set, noindex=True)

        elif clean_path == "/api/go-stripe":
            qs = urllib.parse.parse_qs(parsed_url.query)
            plan = (qs.get("plan", ["trimestral"])[0] or "trimestral").strip().lower()
            if plan not in STRIPE_PAYMENT_URLS:
                plan = "trimestral"
            FUNNEL_STATS["stripe_clicks_total"] += 1
            FUNNEL_STATS["stripe_clicks_by_plan"][plan] = FUNNEL_STATS["stripe_clicks_by_plan"].get(plan, 0) + 1
            target_stripe_url = STRIPE_PAYMENT_URLS[plan]
            self._send_redirect(target_stripe_url, set_sid=cookie_to_set)

        elif clean_path == "/api/session":
            usage = self._get_usage_counts(ip_key, sid_key)
            rem_free = max(0, MAX_FREE_REAL_PDFS - usage["real_pdfs"])
            session = self._get_verified_session()
            if session:
                used = _get_license_usage(session["sub"])
                max_inv = session.get("max_invoices")
                rem_inv = max(0, max_inv - used) if max_inv is not None else None
                self._send_json({
                    "ok": True,
                    "authenticated": True,
                    "plan": session["plan"],
                    "plan_label": session["plan_label"],
                    "expires_at": session["expires_at"],
                    "max_invoices": max_inv,
                    "used_invoices": used,
                    "remaining_invoices": rem_inv,
                    "max_batch_invoices": MAX_BATCH_INVOICES,
                    "remaining_free_pdfs": rem_free,
                }, set_sid=cookie_to_set)
            else:
                self._send_json({
                    "ok": True,
                    "authenticated": False,
                    "remaining_free_pdfs": rem_free,
                    "free_real_export_available": usage["free_real_exports"] < MAX_FREE_REAL_EXPORTS,
                    "free_demo_export_available": usage["demo_exports"] < MAX_FREE_DEMO_EXPORTS,
                    "max_batch_invoices": MAX_BATCH_INVOICES,
                }, set_sid=cookie_to_set)

        elif clean_path == "/api/quota":
            usage = self._get_usage_counts(ip_key, sid_key)
            rem_pdfs = max(0, MAX_FREE_REAL_PDFS - usage["real_pdfs"])
            session = self._get_verified_session()
            self._send_json({
                "ok": True,
                "authenticated": bool(session),
                "remaining_free_pdfs": rem_pdfs,
                "free_real_export_available": usage["free_real_exports"] < MAX_FREE_REAL_EXPORTS,
                "free_demo_export_available": usage["demo_exports"] < MAX_FREE_DEMO_EXPORTS,
            }, set_sid=cookie_to_set)

        elif clean_path == "/favicon.ico":
            self.send_response(204)
            self.end_headers()

        elif clean_path == "/robots.txt":
            robots = (
                "User-agent: *\n"
                "Allow: /\n"
                "Disallow: /api/\n"
                "Sitemap: https://verifast.es/sitemap.xml\n"
            ).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Length", str(len(robots)))
            self.end_headers()
            self.wfile.write(robots)

        elif clean_path == "/sitemap.xml":
            today_iso = datetime.date.today().isoformat()
            urls_xml = [
                f"  <url>\n    <loc>https://verifast.es/</loc>\n    <lastmod>{today_iso}</lastmod>\n    <changefreq>daily</changefreq>\n    <priority>1.0</priority>\n  </url>",
                f"  <url>\n    <loc>https://verifast.es/blog</loc>\n    <lastmod>{BLOG_LASTMOD}</lastmod>\n    <changefreq>weekly</changefreq>\n    <priority>0.8</priority>\n  </url>",
            ]
            for blog_slug in BLOG_ARTICLE_SLUGS:
                urls_xml.append(
                    f"  <url>\n    <loc>https://verifast.es/{blog_slug}</loc>\n    <lastmod>{BLOG_LASTMOD}</lastmod>\n    <changefreq>monthly</changefreq>\n    <priority>0.8</priority>\n  </url>"
                )
            for slug in SEO_PAGES.keys():
                urls_xml.append(
                    f"  <url>\n    <loc>https://verifast.es/{slug}</loc>\n    <lastmod>{today_iso}</lastmod>\n    <changefreq>weekly</changefreq>\n    <priority>0.9</priority>\n  </url>"
                )
            sitemap = (
                '<?xml version="1.0" encoding="UTF-8"?>\n'
                '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
                + "\n".join(urls_xml)
                + "\n</urlset>"
            ).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/xml; charset=utf-8")
            self.send_header("Content-Length", str(len(sitemap)))
            self.end_headers()
            self.wfile.write(sitemap)

        elif clean_path == "/api/health":
            self._send_json({
                "status": "ok",
                "service": "VeriFast Fiscal Engine v5.3.5 (EU-Frankfurt)",
                "region": "eu-central-frankfurt",
            })

        elif clean_path == "/api/stats":
            self._send_json({
                "ok": True,
                "funnel": FUNNEL_STATS,
            })
        else:
            self.send_error(404, "Not Found")

    def do_POST(self):
        ip_key, sid_key, sid, is_new_sid = self._resolve_client_identity()
        cookie_to_set = sid if is_new_sid else ""

        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self._send_json({"ok": False, "message": "Content-Length inválido."}, status=400, set_sid=cookie_to_set)
            return

        max_allowed_bytes = MAX_CLASSIFY_PAYLOAD_BYTES if self.path == "/api/classify-invoices" else MAX_POST_PAYLOAD_BYTES
        if length < 0 or length > max_allowed_bytes:
            self._send_json({
                "ok": False,
                "message": f"Tamaño de petición excedido (máximo {max_allowed_bytes // 1024} KB)."
            }, status=413, set_sid=cookie_to_set)
            return

        raw_body = self.rfile.read(length) if length > 0 else b"{}"
        try:
            payload = json.loads(raw_body.decode("utf-8"))
        except Exception:
            payload = {}

        # Validar acceso ÚNICAMENTE contra la cookie firmada HttpOnly (ignorar cualquier license_key enviado en JSON)
        active_session = self._get_verified_session()

        if self.path == "/api/track":
            ev = str(payload.get("event", "")).strip().lower()
            plan = str(payload.get("plan", "")).strip().lower()
            if ev == "paywall_open":
                FUNNEL_STATS["paywall_opens"] += 1
            elif ev == "demo_load":
                FUNNEL_STATS["demo_loads"] += 1
            elif ev == "stripe_click":
                FUNNEL_STATS["stripe_clicks_total"] += 1
                if plan in FUNNEL_STATS["stripe_clicks_by_plan"]:
                    FUNNEL_STATS["stripe_clicks_by_plan"][plan] += 1
            self._send_json({"ok": True}, set_sid=cookie_to_set)

        elif self.path == "/api/unlock":
            rl_key = f"unlock:{ip_key}"
            if not _check_rate_limit(rl_key, UNLOCK_MAX_FAILURES, UNLOCK_WINDOW_SECONDS):
                self._send_json({
                    "ok": False,
                    "message": "Demasiados intentos fallidos. Espera 15 minutos o escribe a info@verifast.es."
                }, status=429, set_sid=cookie_to_set)
                return

            salt = _get_license_salt()
            secret = _get_session_secret()
            entries = _load_manual_license_entries()
            if not salt or not secret or not entries:
                self._send_json({
                    "ok": False,
                    "message": "La activación manual por clave no está habilitada. Si pagaste con Stripe, usa tu enlace de retorno o escribe a info@verifast.es."
                }, status=503, set_sid=cookie_to_set)
                return

            raw_key = str(payload.get("license_key", "")).strip()
            if not raw_key or len(raw_key) < 6:
                _record_rate_limit_hit(rl_key, UNLOCK_WINDOW_SECONDS)
                self._send_json({
                    "ok": False,
                    "message": "Clave no válida. Revisa el código o escribe a info@verifast.es."
                }, status=401, set_sid=cookie_to_set)
                return

            cand_hash = hash_license_key(raw_key, salt)
            matched_entry = None
            for entry in entries:
                stored_hash = str(entry.get("key_hash", "")).strip().lower()
                if stored_hash and hmac.compare_digest(cand_hash, stored_hash):
                    matched_entry = entry
                    break

            if not matched_entry:
                _record_rate_limit_hit(rl_key, UNLOCK_WINDOW_SECONDS)
                self._send_json({
                    "ok": False,
                    "message": "Clave no válida. Si completaste el pago en Stripe, vuelve desde tu enlace de confirmación o escribe a info@verifast.es."
                }, status=401, set_sid=cookie_to_set)
                return

            exp_dt = _parse_iso_utc(str(matched_entry.get("expires_at", "")))
            if not exp_dt or _now_utc() >= exp_dt:
                self._send_json({
                    "ok": False,
                    "message": "Esta clave ha caducado. Puedes contratar un nuevo periodo o escribir a info@verifast.es."
                }, status=403, set_sid=cookie_to_set)
                return

            plan = str(matched_entry.get("plan", "19")).strip()
            sub_id = str(matched_entry.get("id", "")).strip() or f"lic_{cand_hash[:12]}"
            max_inv = matched_entry.get("max_invoices", PLAN_19_MAX_INVOICES if plan == "19" else None)
            if max_inv is not None:
                max_inv = int(max_inv)
            expires_iso = exp_dt.strftime("%Y-%m-%dT%H:%M:%SZ")

            rec = {
                "sub": sub_id,
                "plan": plan,
                "plan_label": PLAN_LABELS.get(plan, f"Plan {plan}"),
                "expires_at": expires_iso,
                "max_invoices": max_inv,
            }
            sess_cookie = self._build_session_cookie_for_record(rec)
            if not sess_cookie:
                self._send_json({"ok": False, "message": "Error interno de sesión."}, status=503, set_sid=cookie_to_set)
                return

            used = _get_license_usage(sub_id)
            rem_inv = max(0, max_inv - used) if max_inv is not None else None
            self._send_json({
                "ok": True,
                "authenticated": True,
                "plan": plan,
                "plan_label": rec["plan_label"],
                "expires_at": expires_iso,
                "max_invoices": max_inv,
                "used_invoices": used,
                "remaining_invoices": rem_inv,
                "max_batch_invoices": MAX_BATCH_INVOICES,
            }, status=200, set_sid=cookie_to_set, extra_cookies=[sess_cookie])

        elif self.path == "/api/logout":
            clear_hdr = _build_clear_cookie_header("vf_session")
            self._send_json({"ok": True, "authenticated": False}, status=200, set_sid=cookie_to_set, extra_cookies=[clear_hdr])

        elif self.path == "/api/classify-invoices":
            rl_key = f"classify:{ip_key}"
            if not _check_rate_limit(rl_key, CLASSIFY_MAX_REQUESTS, CLASSIFY_WINDOW_SECONDS):
                self._send_json({
                    "ok": False,
                    "message": "Demasiadas peticiones de clasificación. Espera unos segundos."
                }, status=429, set_sid=cookie_to_set)
                return
            _record_rate_limit_hit(rl_key, CLASSIFY_WINDOW_SECONDS)

            invoices = payload.get("invoices", [])
            if not isinstance(invoices, list):
                self._send_json({"ok": False, "message": "Formato de lista de facturas no válido."}, status=400, set_sid=cookie_to_set)
                return

            max_rows = MAX_BATCH_INVOICES if active_session else MAX_FREE_REAL_PDFS
            if len(invoices) > max_rows:
                if not active_session:
                    self._send_json({
                        "ok": False,
                        "limit_reached": True,
                        "message": f"La versión gratuita permite clasificar hasta {MAX_FREE_REAL_PDFS} facturas. Activa un plan para lotes de hasta {MAX_BATCH_INVOICES} facturas."
                    }, status=403, set_sid=cookie_to_set)
                else:
                    self._send_json({
                        "ok": False,
                        "message": f"Máximo {MAX_BATCH_INVOICES} facturas por lote para proteger la memoria del servidor."
                    }, status=400, set_sid=cookie_to_set)
                return

            cleaned_invoices = []
            for item in invoices:
                if isinstance(item, dict):
                    cleaned_invoices.append(_restore_server_fiscal_context(dict(item)))

            summary = summarize_invoices_303(cleaned_invoices)
            self._send_json({
                "ok": True,
                "invoices": cleaned_invoices,
                "summary": summary,
            }, set_sid=cookie_to_set)

        elif self.path == "/api/extract-pdf":
            is_demo = bool(payload.get("is_demo", False))
            usage = self._get_usage_counts(ip_key, sid_key)

            if active_session:
                if not is_demo:
                    max_inv = active_session.get("max_invoices")
                    if max_inv is not None:
                        used = _get_license_usage(active_session["sub"])
                        if used >= max_inv:
                            FUNNEL_STATS["quota_blocks"] += 1
                            self._send_json({
                                "ok": False,
                                "limit_reached": True,
                                "remaining_invoices": 0,
                                "message": f"Has alcanzado el límite de {max_inv} facturas de tu {active_session['plan_label']}. Puedes activar el plan anual (49 €) o escribir a info@verifast.es."
                            }, status=403, set_sid=cookie_to_set)
                            return
                        _increment_license_usage(active_session["sub"])
            else:
                # Sin cookie de sesión firmada válida: solo prueba gratuita (3 PDFs reales) o demo
                if not is_demo:
                    if usage["real_pdfs"] >= MAX_FREE_REAL_PDFS:
                        FUNNEL_STATS["quota_blocks"] += 1
                        self._send_json({
                            "ok": False,
                            "limit_reached": True,
                            "remaining_free_pdfs": 0,
                            "message": "Has alcanzado el límite gratuito de 3 facturas reales. Desbloquea un plan para procesar todo tu trimestre."
                        }, status=403, set_sid=cookie_to_set)
                        return
                    self._increment_usage(ip_key, sid_key, "real_pdfs")

            FUNNEL_STATS["pdfs_extracted"] += 1
            filename = payload.get("filename", "factura.pdf")
            b64_content = payload.get("file_base64", "")
            raw_text = payload.get("raw_text", "")
            pdf_bytes = b""
            no_text_detected = False
            if b64_content:
                try:
                    pdf_bytes = base64.b64decode(b64_content)
                    extracted_text = extract_text_from_pdf_bytes(pdf_bytes)
                    if len(extracted_text.strip()) < 15:
                        no_text_detected = True
                except Exception as e:
                    extracted_text = f"Error decodificando PDF: {e}"
                    no_text_detected = True
            else:
                extracted_text = raw_text

            invoice_data = analyze_invoice_with_ai_or_fallback(extracted_text, filename, pdf_bytes)
            if no_text_detected:
                invoice_data["no_text_detected"] = True
                invoice_data["motivo_lectura"] = "PDF sin texto (posible escaneo o foto)"
                apply_classification_to_invoice(invoice_data)
            huella = compute_integrity_hash(
                invoice_data["nif"],
                invoice_data["num_factura"],
                invoice_data["fecha"],
                invoice_data["cuota_iva"],
                invoice_data["total"],
            )
            extract_id = uuid.uuid4().hex[:16]
            invoice_data["huella_sha256"] = huella
            invoice_data["extract_id"] = extract_id
            invoice_data["fiscal_signals"] = sanitize_signals(invoice_data.get("fiscal_signals"))
            invoice_data["fiscal_token"] = _sign_fiscal_ctx(
                extract_id,
                invoice_data["fiscal_signals"],
                str(invoice_data.get("motivo_lectura", "") or ""),
                bool(invoice_data.get("no_text_detected", False)),
                str(invoice_data.get("factura_corregida_ref", "") or ""),
            )
            _cache_extracted_fiscal_ctx(
                extract_id,
                huella,
                invoice_data["fiscal_signals"],
                str(invoice_data.get("motivo_lectura", "") or ""),
                bool(invoice_data.get("no_text_detected", False)),
                str(invoice_data.get("factura_corregida_ref", "") or ""),
            )
            updated_usage = self._get_usage_counts(ip_key, sid_key)

            resp_data = {
                "ok": True,
                "no_text_detected": no_text_detected,
                "invoice": invoice_data,
                "remaining_free_pdfs": max(0, MAX_FREE_REAL_PDFS - updated_usage["real_pdfs"]),
            }
            if active_session and active_session.get("max_invoices") is not None:
                used_now = _get_license_usage(active_session["sub"])
                resp_data["used_invoices"] = used_now
                resp_data["remaining_invoices"] = max(0, active_session["max_invoices"] - used_now)
            self._send_json(resp_data, set_sid=cookie_to_set)

        elif self.path == "/api/export-aeat":
            invoices = payload.get("invoices", [])
            is_demo_batch = bool(payload.get("is_demo_batch", False))
            usage = self._get_usage_counts(ip_key, sid_key)
            is_pro_valid = bool(active_session)

            if not is_pro_valid:
                # Tope estricto de 3 facturas y anti-recarga en tandas de 3 por IP + Cookie
                if len(invoices) > MAX_FREE_REAL_PDFS:
                    FUNNEL_STATS["quota_blocks"] += 1
                    self._send_json({
                        "ok": False,
                        "limit_reached": True,
                        "message": "La muestra gratuita permite exportar hasta 3 facturas. Activa un plan para exportar tu trimestre completo."
                    }, status=403, set_sid=cookie_to_set)
                    return

                if is_demo_batch:
                    if usage["demo_exports"] >= MAX_FREE_DEMO_EXPORTS:
                        FUNNEL_STATS["quota_blocks"] += 1
                        self._send_json({
                            "ok": False,
                            "limit_reached": True,
                            "message": "Ya has descargado el Excel de ejemplo gratuito. Activa un plan para exportar tus facturas."
                        }, status=403, set_sid=cookie_to_set)
                        return
                    self._increment_usage(ip_key, sid_key, "demo_exports")
                else:
                    if usage["free_real_exports"] >= MAX_FREE_REAL_EXPORTS:
                        FUNNEL_STATS["quota_blocks"] += 1
                        self._send_json({
                            "ok": False,
                            "limit_reached": True,
                            "message": "Ya has utilizado tu descarga gratuita de muestra (máx. 3 facturas). Activa un plan para exportar todo tu trimestre."
                        }, status=403, set_sid=cookie_to_set)
                        return
                    self._increment_usage(ip_key, sid_key, "free_real_exports")

                invoices = invoices[:MAX_FREE_REAL_PDFS]
                FUNNEL_STATS["free_sample_excel_exports"] += 1
            else:
                if len(invoices) > MAX_BATCH_INVOICES:
                    self._send_json({
                        "ok": False,
                        "message": f"Por estabilidad de memoria del servidor (512 MB RAM), exporta en lotes de hasta {MAX_BATCH_INVOICES} facturas cada vez."
                    }, status=400, set_sid=cookie_to_set)
                    return
                FUNNEL_STATS["pro_excel_exports"] += 1

            FUNNEL_STATS["excel_exports"] += 1
            sanitized_invoices = []
            for inv in invoices:
                if not isinstance(inv, dict):
                    continue
                inv_copy = _restore_server_fiscal_context(dict(inv))
                inv_copy["huella_sha256"] = compute_integrity_hash(
                    inv_copy.get("nif", "B00000000"),
                    inv_copy.get("num_factura", "F-001"),
                    inv_copy.get("fecha", datetime.date.today().isoformat()),
                    float(inv_copy.get("cuota_iva", 0.0)),
                    float(inv_copy.get("total", 0.0)),
                )
                sanitized_invoices.append(inv_copy)

            summary = summarize_invoices_303(sanitized_invoices)
            xlsx_bytes = build_aeat_xlsx(sanitized_invoices, is_free_sample=not is_pro_valid)
            xlsx_b64 = base64.b64encode(xlsx_bytes).decode("ascii")
            suffix = "_Muestra_Gratis_3_Facturas" if not is_pro_valid else ""

            self._send_json({
                "ok": True,
                "is_free_sample": not is_pro_valid,
                "summary": summary,
                "xlsx_base64": xlsx_b64,
                "filename": f"Libro_Registro_Excel_{datetime.date.today().isoformat()}{suffix}.xlsx"
            }, set_sid=cookie_to_set)
        else:
            self.send_error(404, "Endpoint no encontrado")


def _keep_alive_worker():
    """Evita que la capa gratuita de Render se duerma tras 15 min de inactividad."""
    import threading
    import time
    import urllib.request

    def _loop():
        while True:
            time.sleep(600)
            try:
                urllib.request.urlopen(f"{PUBLIC_URL}/api/health", timeout=10).read()
            except Exception:
                pass

    t = threading.Thread(target=_loop, daemon=True)
    t.start()


if __name__ == "__main__":
    _keep_alive_worker()
    server = HTTPServer((HOST, PORT), VeriFastHandler)
    print(f"[*] VeriFast AEAT SaaS v3 corriendo en http://localhost:{PORT}", flush=True)
    server.serve_forever()
