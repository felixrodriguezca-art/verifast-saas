"""
Clasificador fiscal único para el Modelo 303 (casillas 28 y 29: operaciones corrientes interiores con IVA español).
Usado por igual en el backend/API (app.py), el frontend web (/api/classify-invoices) y el generador Excel (xlsx_builder.py)
para garantizar que los totales y motivos de revisión coincidan siempre al 100 %.

Resumen orientativo para revisión; no es un modelo oficial ni asesoramiento fiscal.
"""

import os
import re

STATUS_INCLUDED = "Incluida 28/29"
STATUS_REVIEW = "REVISAR fiscalidad"

CREDIT_NOTE_REASON_TAG = "Abono / factura rectificativa"
CREDIT_NOTE_WARNING_TEXT = "Hay abonos sin restar: los totales pueden estar inflados"
PAIRED_NET_ZERO_TAG = "Emparejado neto 0"
PAIRED_NEG_ALREADY_NETTED_TAG = "ya restado por signo negativo"

SPANISH_CURRENT_VAT_RATES = (21, 10, 4)
ARITHMETIC_TOLERANCE_EUR = 0.05
PAIRING_TOLERANCE_EUR = 0.01
# Umbral orientativo configurable para posible bien de inversión (base imponible >= 3.005,06 €)
INVESTMENT_GOOD_THRESHOLD_EUR = float(os.getenv("INVESTMENT_GOOD_THRESHOLD_EUR", "3005.06"))

ALLOWED_FISCAL_SIGNALS = frozenset({
    "foreign_eu",
    "foreign_non_eu",
    "intracomunitaria",
    "isp",
    "importacion_dua",
    "exenta_o_no_sujeta",
    "abono_rectificativa",
    "multi_vat",
    "mixed_vat_no_sujeto",
})

# NIF/CIF español válido (persona jurídica, física DNI o NIE; opcionalmente con prefijo ES)
SPANISH_NIF_RE = re.compile(
    r"^(?:ES)?([A-HJNP-SUVW]\d{7}[0-9A-J]|\d{8}[A-Z]|[XYZ]\d{7}[A-Z])$",
    re.IGNORECASE,
)

# Prefijos VAT de la UE (excluyendo ES)
EU_FOREIGN_VAT_PREFIXES = (
    "AT", "BE", "BG", "CY", "CZ", "DE", "DK", "EE", "EL", "FI", "FR", "GR",
    "HR", "HU", "IE", "IT", "LT", "LU", "LV", "MT", "NL", "PL", "PT", "RO",
    "SE", "SI", "SK",
)
# En texto libre exige etiqueta fiscal (VAT/NIF/CIF/Tax ID/TVA/UID) o formato inequívoco de VAT europeo
EU_FOREIGN_VAT_RE = re.compile(
    r"(?:\b(?:VAT(?:\s*(?:ID|NO\.?|NUMBER|#))?|TAX\s*ID|NIF[-\s]?IVA|CIF|NIF|TVA|UID|UST-IDNR|P\.?\s*IVA|BTW)\s*[:#.-]?\s*("
    + "|".join(EU_FOREIGN_VAT_PREFIXES)
    + r")[-\s]?[A-Z0-9]{7,14}\b|"
    r"\b(?:IE\d[A-Z0-9+*]\d{5}[A-Z]{1,2}|LU\d{8}|DE\d{9}|NL\d{9}B\d{2}|ATU\d{8}|BE[01]\d{9}|FR[A-Z0-9]{2}\d{9}|PT\d{9}|IT\d{11})\b)",
    re.IGNORECASE,
)
EU_FOREIGN_NIF_START_RE = re.compile(
    r"^(?:" + "|".join(EU_FOREIGN_VAT_PREFIXES) + r")(?=[A-Z0-9]*\d{5})[A-Z0-9]{7,14}$",
    re.IGNORECASE,
)

# Identificadores fiscales no UE (GB, UK, US, EIN, CHE/Suiza, OSS EU...)
NON_EU_TAX_ID_RE = re.compile(
    r"\b(?:(?:GB|UK)[-\s]?\d{9,12}|US[-\s]?\d{2}-?\d{7}|EIN\s*[:#.-]?\s*\d{2}-?\d{7}|CHE[-\s]?\d{3}[.\s]?\d{3}[.\s]?\d{3}|EU\d{9})\b",
    re.IGNORECASE,
)
NON_EU_NIF_START_RE = re.compile(
    r"^(?:GB\d{9,12}|UK\d{6,12}|US[A-Z0-9-]{6,14}|EIN[0-9-]{7,12}|CHE\d{9}|EU\d{9})$",
    re.IGNORECASE,
)

EU_FOREIGN_COUNTRY_RE = re.compile(
    r"\b(?:ireland|irlanda|dubl[ií]n|luxembourg|luxemburgo|france|francia|par[ií]s|germany|alemania|"
    r"berl[ií]n|m[uú]nich|netherlands|pa[ií]ses\s+bajos|holanda|[aá]msterdam|portugal|lisboa|oporto|"
    r"italy|italia|mil[aá]n|milano|belgium|b[eé]lgica|brussels|bruselas|austria|viena|sweden|suecia|"
    r"estonia|poland|polonia|denmark|dinamarca|finland|finlandia|ireland\s+limited|gmbh|b\.v\.|s\.a\.s\.|s\.r\.l\.)\b",
    re.IGNORECASE,
)

NON_EU_COUNTRY_RE = re.compile(
    r"\b(?:united\s+states|u\.s\.a\.|usa|estados\s+unidos|california|delaware|san\s+francisco|"
    r"new\s+york|seattle|texas|mountain\s+view|united\s+kingdom|reino\s+unido|uk|london|londres|"
    r"switzerland|suiza|zurich|canada|canad[aá]|singapore|singapur|australia|hong\s+kong|"
    r"llc|l\.l\.c\.|inc\.|corp\.|ein)\b",
    re.IGNORECASE,
)

INTRACOM_RE = re.compile(
    r"\b(?:intracomunitari[oa]s?|intra[-\s]?community|adquisici[óo]n\s+intracomunitaria|operaci[óo]n\s+intracomunitaria|vies)\b",
    re.IGNORECASE,
)

ISP_RE = re.compile(
    r"\b(?:inversi[óo]n\s+del\s+sujeto\s+pasivo|sujeto\s+pasivo\s+el\s+destinatario|isp|reverse\s+charge|"
    r"autoliquidaci[óo]n\s+por\s+el\s+destinatario|art[íi]culo\s+196\s+de\s+la\s+directiva|2006/112/cee)\b",
    re.IGNORECASE,
)

IMPORT_DUA_RE = re.compile(
    r"\b(?:dua|importaci[óo]n|importaciones|aduana|aduanas|despacho\s+aduanero|arancel|aranceles)\b",
    re.IGNORECASE,
)

EXEMPT_TEXT_RE = re.compile(
    r"(?:\b(?:exent[ao]\s+de\s+iva|operaci[óo]n\s+exenta|no\s+sujet[ao](?:\s+a\s+iva|\s*:)?|operaci[óo]n\s+no\s+sujeta)\b|"
    r"\b(?:iva|i\.v\.a\.|vat)\s*\(?\s*0(?:[.,]00)?\s*%|\b0(?:[.,]00)?\s*%\s*(?:iva|i\.v\.a\.|vat)\b)",
    re.IGNORECASE,
)

POSITIVE_SPANISH_VAT_TEXT_RE = re.compile(
    r"(?:\b(?:21|10|4)(?:[.,]00)?\s*%|\biva\s*(?:21|10|4)\b)",
    re.IGNORECASE,
)

NO_SUJETO_OR_EXENTA_LINE_RE = re.compile(
    r"\b(?:no\s+sujet[ao]|operaci[óo]n\s+no\s+sujeta|exent[ao]\s+de\s+iva|operaci[óo]n\s+exenta)\b",
    re.IGNORECASE,
)

# Abonos / rectificativas: NO detectar por la palabra "abono" suelta (p. ej. "abono mediante transferencia").
# Solo frases inequívocas de rectificativa / nota de abono / factura de abono / abono venta / factura corregida / credit note (además de importes negativos).
CREDIT_NOTE_TEXT_RE = re.compile(
    r"\b(?:factura\s+rectificativa|nota\s+de\s+abono|factura\s+de\s+abono|abono\s+venta|factura\s+corregida|credit\s+note)\b",
    re.IGNORECASE,
)

_VAT_RATE_EXPLICIT_RE = re.compile(
    r"(?:\b(?:iva|i\.v\.a\.|tipo\s+impositivo|cuota\s+iva|base(?:\s+imponible)?\s+(?:al\s+)?)\s*[:(]?\s*(21|10|4)(?:[.,]00)?\s*%|"
    r"\b(21|10|4)(?:[.,]00)?\s*%\s*(?:de\s+)?(?:iva|i\.v\.a\.)\b)",
    re.IGNORECASE,
)
_NON_VAT_PCT_PREFIX_RE = re.compile(
    r"(?:dto\.?|descuento|desc\.?|irpf|retenci[óo]n|bonificaci[óo]n|recargo|comisi[óo]n|inter[ée]s|pronto\s+pago)\s*[:(-]?\s*$",
    re.IGNORECASE,
)


def is_valid_spanish_nif(nif: str) -> bool:
    clean = re.sub(r"[-\s.]", "", str(nif or "").strip().upper())
    if not clean or clean == "REVISAR":
        return False
    return bool(SPANISH_NIF_RE.match(clean))


_EURO_AMOUNT_RE = re.compile(r"(?<!\d)-?\s*(\d{1,3}(?:[.,]\d{3})*[.,]\d{2})(?!\d)\s*(?!%)")


def _parse_euro_val(raw_num: str) -> float:
    if "," in raw_num and "." in raw_num:
        cleaned = raw_num.replace(".", "").replace(",", ".") if raw_num.rfind(",") > raw_num.rfind(".") else raw_num.replace(",", "")
    else:
        cleaned = raw_num.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _segment_has_only_zero_amounts(segment: str) -> bool:
    """Devuelve True si el segmento contiene importes monetarios y TODOS son 0,00 (p. ej. fila vacía '10%  0,00 €  0,00 €')."""
    matches = _EURO_AMOUNT_RE.findall(segment)
    if not matches:
        return False
    return all(abs(_parse_euro_val(raw)) < 0.005 for raw in matches)


def detect_multiple_vat_rates(text: str) -> list:
    """
    Detecta si en un mismo documento coexisten varios tipos corrientes de IVA español (21 %, 10 %, 4 %)
    con importes NO nulos, evitando falsos positivos con:
      - cuadros resumen que imprimen filas de 10 % / 4 % con base/cuota 0,00 €,
      - descuentos (ej. 'Descuento 10%') o retenciones de IRPF.
    """
    txt = str(text or "")
    if not txt:
        return []
    found = set()

    for line in txt.splitlines():
        # Si la línea entera tiene importes monetarios y TODOS son 0,00 €, ignorarla
        if _segment_has_only_zero_amounts(line):
            continue

        # 1. Coincidencias explícitas con etiqueta IVA/Base/Tipo en la línea
        explicit_matches = list(_VAT_RATE_EXPLICIT_RE.finditer(line))
        for idx, m in enumerate(explicit_matches):
            next_start = explicit_matches[idx + 1].start() if idx + 1 < len(explicit_matches) else len(line)
            seg_after = line[m.end():next_start]
            if _segment_has_only_zero_amounts(seg_after):
                continue
            r_str = m.group(1) or m.group(2)
            if r_str:
                found.add(int(r_str))

        # 2. Líneas de cuadro de desglose con % + importe monetario no nulo en la misma línea
        if _EURO_AMOUNT_RE.search(line):
            pct_matches = list(re.finditer(r"(?<!\d)(21|10|4)(?:[.,]00)?\s*%", line))
            for idx, m in enumerate(pct_matches):
                prefix = line[:m.start()][-32:]
                if _NON_VAT_PCT_PREFIX_RE.search(prefix):
                    continue
                next_start = pct_matches[idx + 1].start() if idx + 1 < len(pct_matches) else len(line)
                seg_after = line[m.end():next_start]
                if _segment_has_only_zero_amounts(seg_after):
                    continue
                found.add(int(m.group(1)))

    return sorted(found)


def detect_pdf_fiscal_signals(emitter_text: str, full_text: str) -> list:
    """
    Extrae señales fiscales persistentes del texto del PDF (separando emisor de texto completo)
    para que se conserven al exportar el Excel o editar la tabla en la web.
    """
    signals = []
    em = str(emitter_text or "")
    full = str(full_text or "")

    # Comprobar NIF/VAT y país extranjero sobre el bloque emisor
    if EU_FOREIGN_VAT_RE.search(em) or EU_FOREIGN_COUNTRY_RE.search(em):
        signals.append("foreign_eu")
    if NON_EU_TAX_ID_RE.search(em) or NON_EU_COUNTRY_RE.search(em):
        signals.append("foreign_non_eu")

    if INTRACOM_RE.search(full):
        signals.append("intracomunitaria")
    if ISP_RE.search(full):
        signals.append("isp")
    if IMPORT_DUA_RE.search(full):
        signals.append("importacion_dua")
    if EXEMPT_TEXT_RE.search(full):
        signals.append("exenta_o_no_sujeta")
    if POSITIVE_SPANISH_VAT_TEXT_RE.search(full) and NO_SUJETO_OR_EXENTA_LINE_RE.search(full):
        signals.append("mixed_vat_no_sujeto")
    if CREDIT_NOTE_TEXT_RE.search(full):
        signals.append("abono_rectificativa")
    if len(detect_multiple_vat_rates(full)) >= 2:
        signals.append("multi_vat")

    return list(dict.fromkeys(signals))


def sanitize_signals(raw_signals) -> list:
    """Filtra señales a la lista blanca conocida para evitar inyección de valores arbitrarios."""
    if not isinstance(raw_signals, (list, tuple, set)):
        return []
    out = []
    for s in raw_signals:
        key = str(s or "").strip()
        if key in ALLOWED_FISCAL_SIGNALS and key not in out:
            out.append(key)
    return out


def classify_invoice_303(inv: dict, raw_text: str = "") -> dict:
    """
    Regla estricta de inclusión (lista blanca) para las casillas 28 y 29 del Modelo 303.
    Solo clasifica como 'Incluida 28/29' si cumple TODAS las condiciones:
      a) Proveedor claramente nacional (NIF/CIF español válido sin señales de país/VAT extranjero).
      b) IVA español explícito y positivo de tipo corriente único (21 %, 10 % o 4 %).
      c) Sin indicadores de operación especial (intracomunitaria, ISP, importación/DUA, abono/rectificativa,
         multi-IVA, base >= INVESTMENT_GOOD_THRESHOLD_EUR) ni dudas de lectura o descuadre aritmético.

    Ignora cualquier valor previo enviado por el cliente en 'incluida_303'/'clasificacion_303'/'motivo_fiscal'/'es_abono'.
    Conserva sin pisar el motivo de error de lectura ('motivo_lectura' / 'no_text_detected').
    """
    reasons = []

    def _add(reason: str):
        if reason and reason not in reasons:
            reasons.append(reason)

    # Conservar motivo de lectura previo si existía (sin pisarlo)
    read_err = str(inv.get("motivo_lectura", "") or "").strip()
    if read_err:
        _add(read_err)
    elif inv.get("no_text_detected"):
        _add("PDF sin texto (posible escaneo o foto)")

    # Campos principales de la factura
    nif_raw = str(inv.get("nif", "") or "").strip()
    nif_clean = re.sub(r"[-\s.]", "", nif_raw.upper())
    proveedor = str(inv.get("proveedor", "") or "").strip()
    concepto = str(inv.get("concepto", "") or "").strip()
    num_factura = str(inv.get("num_factura", "") or "").strip()
    fecha = str(inv.get("fecha", "") or "").strip()

    try:
        base = float(inv.get("base_imponible", 0.0))
    except Exception:
        base = 0.0
    raw_tipo_iva = inv.get("tipo_iva", 0.0)
    is_tipo_iva_mixto_flag = bool(inv.get("es_iva_mixto")) or str(raw_tipo_iva).strip().lower() == "mixto"
    try:
        tipo_iva = 0.0 if str(raw_tipo_iva).strip().lower() == "mixto" else float(raw_tipo_iva)
    except Exception:
        tipo_iva = 0.0
    try:
        cuota_iva = float(inv.get("cuota_iva", 0.0))
    except Exception:
        cuota_iva = 0.0
    try:
        cuota_irpf = float(inv.get("cuota_irpf", 0.0))
    except Exception:
        cuota_irpf = 0.0
    try:
        total = float(inv.get("total", 0.0))
    except Exception:
        total = 0.0

    # Señales heredadas del PDF + análisis en vivo sobre campos editables y raw_text opcional
    signals = set(sanitize_signals(inv.get("fiscal_signals")))
    live_vendor_text = f"{proveedor} {nif_raw}"
    live_all_text = f"{proveedor} {concepto} {nif_raw} {raw_text or ''}"

    # 1. Abono / factura rectificativa (importes negativos o frases inequívocas — nunca "abono" suelto)
    has_negative_amount = (base < 0) or (cuota_iva < 0) or (total < 0)
    has_credit_note_text = ("abono_rectificativa" in signals) or bool(CREDIT_NOTE_TEXT_RE.search(live_all_text))
    es_abono = has_negative_amount or has_credit_note_text
    if es_abono:
        if has_credit_note_text and not has_negative_amount:
            _add(f"{CREDIT_NOTE_REASON_TAG} (sin signo negativo detectado)")
        else:
            _add(CREDIT_NOTE_REASON_TAG)

    # 2. Proveedor extranjero (UE o no UE)
    is_foreign_eu = (
        "foreign_eu" in signals
        or bool(EU_FOREIGN_NIF_START_RE.match(nif_clean))
        or bool(EU_FOREIGN_VAT_RE.search(live_vendor_text))
        or bool(EU_FOREIGN_COUNTRY_RE.search(live_vendor_text))
        or (bool(raw_text) and (bool(EU_FOREIGN_VAT_RE.search(raw_text)) or bool(EU_FOREIGN_COUNTRY_RE.search(raw_text))))
    )
    is_foreign_non_eu = (
        "foreign_non_eu" in signals
        or bool(NON_EU_NIF_START_RE.match(nif_clean))
        or bool(NON_EU_TAX_ID_RE.search(live_vendor_text))
        or bool(NON_EU_COUNTRY_RE.search(live_vendor_text))
        or (bool(raw_text) and (bool(NON_EU_TAX_ID_RE.search(raw_text)) or bool(NON_EU_COUNTRY_RE.search(raw_text))))
    )

    if is_foreign_eu:
        _add("Proveedor extranjero (UE)")
    # Evitar duplicar "Proveedor extranjero (no UE)" cuando el NIF del emisor es inequívocamente UE (ej. LU..., IE..., DE...)
    if is_foreign_non_eu and not (is_foreign_eu and EU_FOREIGN_NIF_START_RE.match(nif_clean)):
        _add("Proveedor extranjero (no UE)")

    # 3. Operación intracomunitaria
    if "intracomunitaria" in signals or INTRACOM_RE.search(live_all_text):
        _add("Operación intracomunitaria")

    # 4. Inversión del sujeto pasivo (ISP / Reverse Charge)
    if "isp" in signals or ISP_RE.search(live_all_text):
        _add("Inversión del sujeto pasivo (ISP)")

    # 5. Importación / DUA
    if "importacion_dua" in signals or IMPORT_DUA_RE.search(live_all_text):
        _add("Importación / DUA")

    # 6. Varios tipos de IVA o factura mixta (parte con IVA + parte no sujeta/exenta)
    is_multi_vat = ("multi_vat" in signals) or (len(detect_multiple_vat_rates(live_all_text)) >= 2)
    if is_multi_vat:
        _add("Varios tipos de IVA en la misma factura (desglose manual)")
    is_mixed_no_sujeto = "mixed_vat_no_sujeto" in signals
    if is_mixed_no_sujeto:
        _add("Factura mixta (parte con IVA y parte no sujeta/exenta — desglose manual)")
    es_iva_mixto = bool(is_multi_vat or is_mixed_no_sujeto or is_tipo_iva_mixto_flag)

    # 7. Posible bien de inversión: SOLO por umbral de base imponible >= INVESTMENT_GOOD_THRESHOLD_EUR
    # (palabras clave como 'furgoneta', 'maquinaria' o 'vehículo' bajo umbral NO disparan bien de inversión)
    if base >= INVESTMENT_GOOD_THRESHOLD_EUR:
        thr_fmt = f"{INVESTMENT_GOOD_THRESHOLD_EUR:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        _add(f"Posible bien de inversión (base >= {thr_fmt} €)")

    # 8. NIF / proveedor nacional obligatorio (lista blanca)
    if not nif_clean or nif_clean == "REVISAR":
        _add("NIF del emisor en REVISAR o ausente")
    elif not is_valid_spanish_nif(nif_clean) and not is_foreign_eu and not is_foreign_non_eu:
        _add("NIF no español o país poco claro")

    # 9. Dudas de lectura en campos clave
    if not proveedor or proveedor.upper() == "REVISAR":
        _add("Proveedor en REVISAR o ausente")
    if not num_factura or num_factura.upper() == "REVISAR":
        _add("Nº de factura en REVISAR")
    if not fecha or fecha.upper() == "REVISAR":
        _add("Fecha en REVISAR")

    # 10. IVA español explícito y positivo de tipo corriente (21 %, 10 % o 4 %)
    if not is_multi_vat and not (is_mixed_no_sujeto and abs(cuota_iva) > 0):
        if es_abono and has_negative_amount:
            # En abonos negativos con IVA corriente negativo no añadimos falsos avisos de "IVA 0%"
            if tipo_iva not in SPANISH_CURRENT_VAT_RATES and tipo_iva != 0:
                _add(f"Tipo de IVA no corriente ({tipo_iva:g} %)")
        else:
            if tipo_iva == 0 or cuota_iva <= 0:
                _add("IVA 0 %, exenta o sin cuota de IVA")
            elif tipo_iva not in SPANISH_CURRENT_VAT_RATES:
                _add(f"Tipo de IVA no corriente ({tipo_iva:g} %)")

    # 11. Validación aritmética estricta (base + cuota_iva - cuota_irpf == total y cuota_iva == base * tipo_iva%)
    if base == 0 or total == 0:
        _add("Importes base o total en cero o inválidos")
    elif not es_abono and (base < 0 or total < 0):
        _add("Importes base o total negativos")
    else:
        expected_total = round(base + cuota_iva - cuota_irpf, 2)
        if abs(expected_total - total) > ARITHMETIC_TOLERANCE_EUR:
            _add(f"Descuadre aritmético (base+IVA-IRPF={expected_total:.2f} != total={total:.2f})")
        if not is_multi_vat and not is_mixed_no_sujeto and tipo_iva in SPANISH_CURRENT_VAT_RATES:
            expected_iva = round(base * (tipo_iva / 100.0), 2)
            if abs(expected_iva - cuota_iva) > ARITHMETIC_TOLERANCE_EUR:
                _add(f"Descuadre en cuota IVA ({cuota_iva:.2f} != {expected_iva:.2f})")

    if reasons:
        return {
            "incluida_303": False,
            "clasificacion_303": STATUS_REVIEW,
            "motivo_fiscal": "; ".join(reasons),
            "es_abono": es_abono,
            "es_iva_mixto": es_iva_mixto,
        }

    return {
        "incluida_303": True,
        "clasificacion_303": STATUS_INCLUDED,
        "motivo_fiscal": "Operación interior corriente con IVA español",
        "es_abono": False,
        "es_iva_mixto": False,
    }


def apply_classification_to_invoice(inv: dict, raw_text: str = "") -> dict:
    """Actualiza in-place (y devuelve) la factura con los campos de clasificación fiscal 303."""
    res = classify_invoice_303(inv, raw_text=raw_text)
    inv["incluida_303"] = res["incluida_303"]
    inv["clasificacion_303"] = res["clasificacion_303"]
    inv["motivo_fiscal"] = res["motivo_fiscal"]
    inv["es_abono"] = res["es_abono"]
    inv["es_iva_mixto"] = res["es_iva_mixto"]
    if res["es_iva_mixto"]:
        inv["tipo_iva_display"] = "Mixto"
    else:
        try:
            t_val = int(round(float(inv.get("tipo_iva", 0) or 0)))
        except Exception:
            t_val = 0
        inv["tipo_iva_display"] = f"{t_val} %"
    return inv


def _extract_quarter_label(date_str: str) -> str:
    try:
        parts = str(date_str or "").replace("/", "-").split("-")
        if len(parts) != 3:
            return ""
        month = int(parts[1])
        if not (1 <= month <= 12):
            return ""
        q = (month - 1) // 3 + 1
        year = parts[0] if len(parts[0]) == 4 else parts[2]
        if len(year) != 4 or not year.isdigit():
            return ""
        return f"{q}T {year}"
    except Exception:
        return ""


def _norm_party_id(val: str) -> str:
    clean = re.sub(r"[-\s.]", "", str(val or "").strip().upper())
    return "" if (not clean or clean == "REVISAR") else clean


def _norm_invoice_ref(val: str) -> str:
    clean = re.sub(r"\s+", "", str(val or "").strip().upper())
    return "" if (not clean or clean == "REVISAR") else clean


def _strip_reason_parts(motivo: str, drop_substrings: tuple) -> list:
    parts = [p.strip() for p in str(motivo or "").split(";") if p.strip()]
    out = []
    for p in parts:
        low = p.lower()
        if any(sub in low for sub in drop_substrings):
            continue
        out.append(p)
    return out


def summarize_invoices_303(invoices: list) -> dict:
    """
    Calcula el resumen unificado de un lote de facturas aplicando classify_invoice_303 a cada una,
    emparejando 1-a-1 abonos/rectificativas con su factura original cuando el cruce es exacto
    (mismo NIF emisor, factura_corregida_ref == num_factura y mismos |base|, |IVA| y |total| <= 0,01 €).
    Las casillas 28 y 29 suman EXCLUSIVAMENTE las facturas con clasificacion_303 == 'Incluida 28/29'.
    """
    # Paso 1: limpiar campos calculados/forjados previos y clasificar cada fila individualmente
    for inv in invoices:
        for forged_key in (
            "incluida_303", "clasificacion_303", "motivo_fiscal", "es_abono",
            "emparejada_neto_cero", "emparejada_negativa", "par_tipo", "par_ref",
        ):
            inv.pop(forged_key, None)
        apply_classification_to_invoice(inv)
        inv["emparejada_neto_cero"] = False
        inv["emparejada_negativa"] = False
        inv["par_tipo"] = ""
        inv["par_ref"] = ""

    # Paso 2: emparejamiento estricto 1-a-1 abono/rectificativa <-> factura original dentro del mismo lote
    used_original_indices = set()
    paired_unsigned_count = 0
    paired_negative_count = 0
    paired_details = []

    for ab_idx, ab_inv in enumerate(invoices):
        if not ab_inv.get("es_abono"):
            continue
        ab_nif = _norm_party_id(ab_inv.get("nif"))
        ab_ref = _norm_invoice_ref(ab_inv.get("factura_corregida_ref"))
        if not ab_nif or not ab_ref:
            continue

        ab_b = float(ab_inv.get("base_imponible", 0.0) or 0.0)
        ab_iva = float(ab_inv.get("cuota_iva", 0.0) or 0.0)
        ab_tot = float(ab_inv.get("total", 0.0) or 0.0)

        match_orig_idx = None
        for orig_idx, orig_inv in enumerate(invoices):
            if orig_idx == ab_idx or orig_idx in used_original_indices:
                continue
            if orig_inv.get("es_abono"):
                continue
            orig_nif = _norm_party_id(orig_inv.get("nif"))
            orig_num = _norm_invoice_ref(orig_inv.get("num_factura"))
            if not orig_nif or not orig_num:
                continue
            if orig_nif != ab_nif or orig_num != ab_ref:
                continue

            orig_b = float(orig_inv.get("base_imponible", 0.0) or 0.0)
            orig_iva = float(orig_inv.get("cuota_iva", 0.0) or 0.0)
            orig_tot = float(orig_inv.get("total", 0.0) or 0.0)
            if (
                abs(abs(orig_b) - abs(ab_b)) <= PAIRING_TOLERANCE_EUR
                and abs(abs(orig_iva) - abs(ab_iva)) <= PAIRING_TOLERANCE_EUR
                and abs(abs(orig_tot) - abs(ab_tot)) <= PAIRING_TOLERANCE_EUR
            ):
                match_orig_idx = orig_idx
                break

        if match_orig_idx is None:
            continue

        used_original_indices.add(match_orig_idx)
        orig_inv = invoices[match_orig_idx]
        q_orig = _extract_quarter_label(orig_inv.get("fecha", ""))
        q_ab = _extract_quarter_label(ab_inv.get("fecha", ""))
        cross_q_str = f"{q_orig} y {q_ab}" if (q_orig and q_ab and q_orig != q_ab) else ""
        cross_q_suffix = f" — emparejado entre {cross_q_str}" if cross_q_str else ""

        orig_num_disp = str(orig_inv.get("num_factura", "") or "").strip()
        ab_num_disp = str(ab_inv.get("num_factura", "") or "").strip()
        ab_is_unsigned_pos = (ab_b >= 0 and ab_iva >= 0 and ab_tot >= 0)

        # Ambas filas emparejadas quedan en REVISAR fiscalidad (nunca inflan 28/29)
        orig_inv["incluida_303"] = False
        orig_inv["clasificacion_303"] = STATUS_REVIEW
        ab_inv["incluida_303"] = False
        ab_inv["clasificacion_303"] = STATUS_REVIEW
        orig_inv["par_ref"] = ab_num_disp
        ab_inv["par_ref"] = orig_num_disp

        orig_rest = _strip_reason_parts(
            orig_inv.get("motivo_fiscal", ""),
            ("operación interior corriente con iva español",),
        )
        ab_rest = _strip_reason_parts(
            ab_inv.get("motivo_fiscal", ""),
            (CREDIT_NOTE_REASON_TAG.lower(), "sin signo negativo"),
        )

        if ab_is_unsigned_pos:
            paired_unsigned_count += 1
            orig_inv["emparejada_neto_cero"] = True
            ab_inv["emparejada_neto_cero"] = True
            orig_inv["par_tipo"] = "unsigned_net_zero"
            ab_inv["par_tipo"] = "unsigned_net_zero"
            orig_head = f"{PAIRED_NET_ZERO_TAG} (anulada por abono {ab_num_disp}{cross_q_suffix})"
            ab_head = f"{PAIRED_NET_ZERO_TAG} (anula factura {orig_num_disp}{cross_q_suffix})"
        else:
            paired_negative_count += 1
            orig_inv["emparejada_negativa"] = True
            ab_inv["emparejada_negativa"] = True
            orig_inv["par_tipo"] = "negative_already_netted"
            ab_inv["par_tipo"] = "negative_already_netted"
            orig_head = f"Anulada por abono {ab_num_disp} — {PAIRED_NEG_ALREADY_NETTED_TAG}{cross_q_suffix}"
            ab_head = f"Anula factura {orig_num_disp} — {PAIRED_NEG_ALREADY_NETTED_TAG}{cross_q_suffix}"

        orig_inv["motivo_fiscal"] = "; ".join([orig_head] + orig_rest)
        ab_inv["motivo_fiscal"] = "; ".join([ab_head] + ab_rest)
        paired_details.append({
            "orig_num": orig_num_disp,
            "abono_num": ab_num_disp,
            "cross_quarters": cross_q_str,
            "type": orig_inv["par_tipo"],
        })

    # Paso 3: calcular totales unificados (sin doble resta y 100 % idénticos a las fórmulas Excel)
    by_vat_included = {
        21: {"base": 0.0, "cuota": 0.0},
        10: {"base": 0.0, "cuota": 0.0},
        4: {"base": 0.0, "cuota": 0.0},
    }
    base_28 = 0.0
    iva_29 = 0.0
    excluded_base = 0.0
    excluded_iva = 0.0
    abonos_count = 0
    abonos_positive_count = 0
    abonos_abs_base = 0.0
    abonos_abs_iva = 0.0
    abonos_abs_total = 0.0
    abonos_positive_base = 0.0
    abonos_positive_iva = 0.0
    abonos_positive_total = 0.0
    abonos_negative_count = 0
    abonos_signed_base = 0.0
    abonos_signed_iva = 0.0
    total_base_safe = 0.0
    total_iva_safe = 0.0
    total_irpf_safe = 0.0
    total_base_irpf = 0.0
    total_gross_safe = 0.0
    excluded_base_safe = 0.0
    excluded_iva_safe = 0.0
    excluded_gross_safe = 0.0
    included_count = 0
    excluded_rows = []
    quarters_seen = []

    for idx, inv in enumerate(invoices, start=1):
        b = float(inv.get("base_imponible", 0.0) or 0.0)
        raw_t = inv.get("tipo_iva", 0)
        t_iva = 0 if str(raw_t).strip().lower() == "mixto" else int(round(float(raw_t or 0)))
        c_iva = float(inv.get("cuota_iva", 0.0) or 0.0)
        c_irpf = float(inv.get("cuota_irpf", 0.0) or 0.0)
        tot = float(inv.get("total", 0.0) or 0.0)

        is_paired_net_zero = bool(inv.get("emparejada_neto_cero"))
        is_paired_neg = bool(inv.get("emparejada_negativa"))
        is_unpaired_unsigned_abono = (
            bool(inv.get("es_abono"))
            and (not is_paired_net_zero)
            and (not is_paired_neg)
            and (b >= 0 and c_iva >= 0 and tot >= 0)
            and ("sin signo negativo" in str(inv.get("motivo_fiscal", "")).lower())
        )
        is_unpaired_abono = bool(inv.get("es_abono")) and (not is_paired_net_zero) and (not is_paired_neg)

        q_lbl = _extract_quarter_label(inv.get("fecha", ""))
        if q_lbl and q_lbl not in quarters_seen:
            quarters_seen.append(q_lbl)

        # Excluir filas "Emparejado neto 0" (pares con abono en positivo) y abonos sin signo no emparejados.
        # Los abonos negativos (emparejados o no) ya restan por su propio signo (sin doble resta).
        if not is_paired_net_zero and not is_unpaired_unsigned_abono:
            total_base_safe += b
            total_iva_safe += c_iva
            total_irpf_safe += c_irpf
            total_gross_safe += tot
            if c_irpf != 0 or float(inv.get("tipo_irpf", 0) or 0) > 0:
                total_base_irpf += b

        if inv["incluida_303"]:
            included_count += 1
            base_28 += b
            iva_29 += c_iva
            if t_iva in by_vat_included:
                by_vat_included[t_iva]["base"] += b
                by_vat_included[t_iva]["cuota"] += c_iva
        else:
            excluded_base += b
            excluded_iva += c_iva
            if not is_paired_net_zero and not is_unpaired_unsigned_abono:
                excluded_base_safe += b
                excluded_iva_safe += c_iva
                excluded_gross_safe += tot
            if is_unpaired_abono:
                abonos_count += 1
                abonos_abs_base += abs(b)
                abonos_abs_iva += abs(c_iva)
                abonos_abs_total += abs(tot)
                abonos_signed_base += b
                abonos_signed_iva += c_iva
                if is_unpaired_unsigned_abono:
                    abonos_positive_count += 1
                    abonos_positive_base += b
                    abonos_positive_iva += c_iva
                    abonos_positive_total += tot
                else:
                    abonos_negative_count += 1
            excluded_rows.append({
                "orden": idx,
                "fecha": inv.get("fecha", ""),
                "num_factura": inv.get("num_factura", ""),
                "factura_corregida_ref": inv.get("factura_corregida_ref", ""),
                "nif": inv.get("nif", ""),
                "proveedor": inv.get("proveedor", ""),
                "base_imponible": round(b, 2),
                "tipo_iva": "Mixto" if inv.get("es_iva_mixto") else t_iva,
                "es_iva_mixto": bool(inv.get("es_iva_mixto")),
                "cuota_iva": round(c_iva, 2),
                "total": round(tot, 2),
                "clasificacion_303": inv["clasificacion_303"],
                "motivo_fiscal": inv["motivo_fiscal"],
                "es_abono": bool(inv.get("es_abono")),
                "emparejada_neto_cero": is_paired_net_zero,
                "emparejada_negativa": is_paired_neg,
            })

    quarters_sorted = sorted(quarters_seen, key=lambda q: (q.split()[1], q.split()[0]))
    multi_quarter_warning = (
        f"Lote con varios trimestres mezclados ({', '.join(quarters_sorted)}): separa las facturas por trimestre antes de presentar."
        if len(quarters_sorted) > 1
        else ""
    )
    paired_total_count = paired_unsigned_count + paired_negative_count
    paired_note = ""
    if paired_total_count > 0:
        lbl = "1 abono emparejado con su factura (neto 0,00 €)" if paired_total_count == 1 else f"{paired_total_count} abonos emparejados con sus facturas (neto 0,00 €)"
        cross_qs = [d["cross_quarters"] for d in paired_details if d.get("cross_quarters")]
        if cross_qs:
            lbl += f" — entre {', '.join(dict.fromkeys(cross_qs))}"
        paired_note = lbl

    return {
        "base_28": round(base_28, 2),
        "iva_29": round(iva_29, 2),
        "by_vat_included": {
            k: {"base": round(v["base"], 2), "cuota": round(v["cuota"], 2)}
            for k, v in by_vat_included.items()
        },
        "included_count": included_count,
        "excluded_count": len(excluded_rows),
        "excluded_base": round(excluded_base_safe, 2),
        "excluded_iva": round(excluded_iva_safe, 2),
        "excluded_base_safe": round(excluded_base_safe, 2),
        "excluded_iva_safe": round(excluded_iva_safe, 2),
        "excluded_gross_safe": round(excluded_gross_safe, 2),
        "abonos_count": abonos_count,
        "abonos_positive_count": abonos_positive_count,
        "abonos_negative_count": abonos_negative_count,
        "abonos_base": round(abonos_abs_base, 2),
        "abonos_iva": round(abonos_abs_iva, 2),
        "abonos_total": round(abonos_abs_total, 2),
        "abonos_positive_base": round(abonos_positive_base, 2),
        "abonos_positive_iva": round(abonos_positive_iva, 2),
        "abonos_positive_total": round(abonos_positive_total, 2),
        "abonos_signed_base": round(abonos_signed_base, 2),
        "abonos_signed_iva": round(abonos_signed_iva, 2),
        "abonos_warning": CREDIT_NOTE_WARNING_TEXT if abonos_count > 0 else "",
        "paired_count": paired_total_count,
        "paired_unsigned_count": paired_unsigned_count,
        "paired_negative_count": paired_negative_count,
        "paired_details": paired_details,
        "paired_note": paired_note,
        "quarters_present": quarters_sorted,
        "multi_quarter_warning": multi_quarter_warning,
        "excluded_rows": excluded_rows,
        "base_gastos_130": round(total_base_safe, 2),
        "total_base_all": round(total_base_safe, 2),
        "total_iva_all": round(total_iva_safe, 2),
        "total_irpf_all": round(total_irpf_safe, 2),
        "total_base_irpf": round(total_base_irpf, 2),
        "total_gross_all": round(total_gross_safe, 2),
    }
