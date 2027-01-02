import io
import re
import zipfile
import datetime
from xml.sax.saxutils import escape

try:
    from verifast_saas.fiscal_classifier import (
        ARITHMETIC_TOLERANCE_EUR,
        CREDIT_NOTE_REASON_TAG,
        CREDIT_NOTE_WARNING_TEXT,
        PAIRED_NEG_ALREADY_NETTED_TAG,
        PAIRED_NET_ZERO_TAG,
        STATUS_INCLUDED,
        STATUS_REVIEW,
        summarize_invoices_303,
    )
except ImportError:
    from fiscal_classifier import (
        ARITHMETIC_TOLERANCE_EUR,
        CREDIT_NOTE_REASON_TAG,
        CREDIT_NOTE_WARNING_TEXT,
        PAIRED_NEG_ALREADY_NETTED_TAG,
        PAIRED_NET_ZERO_TAG,
        STATUS_INCLUDED,
        STATUS_REVIEW,
        summarize_invoices_303,
    )


def classify_account_pgc(text: str) -> str:
    """
    Asigna una cuenta contable ORIENTATIVA del subgrupo 62 (621-629) según palabras clave.
    Siempre requiere revisión humana en el Excel antes de contabilizar.
    """
    low = (text or "").lower()

    # 626 - Servicios bancarios y similares (prioritario frente a "mantenimiento" de cuenta)
    if re.search(r"\b(?:banco|bancaria|bancario|bancarios|comisi[óo]n\s+bancaria|comisiones\s+bancarias|comisi[óo]n\s+de\s+mantenimiento|comisi[óo]n\s+transferencia)\b", low):
        return "Servicios bancarios y similares (Cta. 626 · orientativa)"

    # 621 - Arrendamientos y cánones
    if re.search(r"\b(?:arrendamiento|arrendamientos|alquiler|alquileres|renta\s+local|coworking)\b", low):
        return "Arrendamientos y cánones (Cta. 621 · orientativa)"

    # 622 - Reparaciones y conservación
    if re.search(r"\b(?:reparaci[óo]n|reparaciones|mantenimiento|taller|conservaci[óo]n|aver[íi]a)\b", low):
        return "Reparaciones y conservación (Cta. 622 · orientativa)"

    # 623 - Servicios de profesionales independientes
    if re.search(r"\b(?:asesor[íi]a|asesor|gestor[íi]a|gestor|abogado|abogados|notario|notar[íi]a|consultor[íi]a|consultor|honorarios|profesionales|jur[íi]dic[oa]?|pericial)\b", low):
        return "Servicios profesionales independientes (Cta. 623 · orientativa)"

    # 624 - Transportes
    if re.search(r"\b(?:transporte|transportes|mensajer[íi]a|env[íi]o|env[íi]os|paqueter[íi]a|portes|seur|mrw|correos\s*express|dhl|nacex|gls)\b", low):
        return "Transportes y mensajería (Cta. 624 · orientativa)"

    # 625 - Primas de seguros
    if re.search(r"\b(?:seguro|seguros|p[óo]liza|p[óo]lizas|prima\s+de\s+seguro|prima\s+neta|prima\s+total|prima|axa|mapfre|allianz|mutua)\b", low):
        return "Primas de seguros (Cta. 625 · orientativa)"

    # 627 - Publicidad, propaganda y relaciones públicas
    if re.search(r"\b(?:publicidad|marketing|google\s+ads|meta\s+ads|meta\s+platforms|meta|ads|propaganda|campa[ñn]a\s+publicitaria|anuncios)\b", low):
        return "Publicidad, propaganda y RRPP (Cta. 627 · orientativa)"

    # 628 - Suministros (luz, electricidad, agua, gas)
    if re.search(r"\b(?:luz|electricidad|el[ée]ctrica|energ[íi]a\s+el[ée]ctrica|agua|gas\s+natural|gas|endesa|iberdrola|naturgy|octopus|fenosa|kwh)\b", low):
        return "Suministros: luz, agua, gas (Cta. 628 · orientativa)"

    # 629 - Otros servicios (hosting, software, telecomunicaciones, viajes, resto)
    if re.search(r"\b(?:hosting|cloud|aws|amazon|software|saas|licencia|servidor|dominio|fibra|m[óo]vil|telef|vodafone|movistar|o2online|tarifa\s+o2|orange|digi|internet)\b", low):
        return "Otros servicios: software, hosting y telecom (Cta. 629 · orientativa)"

    return "Otros servicios (Cta. 629 · orientativa)"


def _resolve_invoice_concept(inv: dict) -> str:
    """Devuelve el concepto con cuenta 621-629 orientativa garantizada."""
    raw_concepto = str(inv.get("concepto", "") or "").strip()
    if re.search(r"\(Cta\.\s*62[1-9]", raw_concepto):
        return raw_concepto
    source = f"{raw_concepto} {inv.get('proveedor', '')}".strip()
    cta = classify_account_pgc(source)
    if raw_concepto:
        m = re.search(r"\(Cta\.\s*62[1-9][^)]*\)", cta)
        tag = m.group(0) if m else "(Cta. 629 · orientativa)"
        return f"{raw_concepto} {tag}"
    return cta


def _col_letter(col_idx: int) -> str:
    """Convierte índice 1-based (1 -> A, 2 -> B, ...) a letra de columna Excel."""
    result = ""
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        result = chr(65 + rem) + result
    return result


def _quarter_from_date(date_str: str) -> str:
    """Devuelve el trimestre fiscal (1T, 2T, 3T, 4T) a partir de YYYY-MM-DD o DD/MM/YYYY."""
    try:
        parts = date_str.replace("/", "-").split("-")
        month = int(parts[1])
        q = (month - 1) // 3 + 1
        year = parts[0] if len(parts[0]) == 4 else parts[2]
        return f"{q}T {year}"
    except Exception:
        return "REVISAR"


def _format_date_es(date_str: str) -> str:
    """Convierte YYYY-MM-DD a DD/MM/YYYY para visualización estándar en España."""
    try:
        parts = date_str.replace("/", "-").split("-")
        if len(parts[0]) == 4:
            return f"{parts[2]}/{parts[1]}/{parts[0]}"
        return date_str
    except Exception:
        return date_str


def build_aeat_xlsx(invoices: list, is_free_sample: bool = False) -> bytes:
    """
    Genera un archivo Excel nativo (.xlsx OpenXML) sin dependencias externas,
    con 3 hojas:
      1. Libro Registro AEAT (estructura compatible AEAT + clasificación 303 y motivo fiscal)
      2. Resumen Mod 303 y 130 (fórmulas dinámicas SUMIFS en inglés sumando SOLO filas 'Incluida 28/29')
      3. REVISAR fiscalidad (listado separado de facturas excluidas de casillas 28 y 29 y su motivo)
    Si is_free_sample=True, aplica tope estricto de 3 facturas e incluye fila de aviso de versión gratuita.
    Estilos (s):
      0 = Normal
      1 = Título Principal (13pt Bold Blanco sobre Azul Oscuro)
      2 = Subtítulo / Metadatos (10pt Cursiva Gris Oscuro)
      3 = Cabecera de Tabla (10pt Bold Blanco sobre Verde Esmeralda)
      4 = Celda Texto Normal con bordes
      5 = Celda Texto Centrado (Fecha / Trimestre / NIF) con bordes
      6 = Celda Moneda (€ #,##0.00) con bordes
      7 = Celda Porcentaje / Entero centrado con bordes
      8 = Fila TOTAL Texto Bold con fondo gris claro y doble borde
      9 = Fila TOTAL Moneda Bold (€ #,##0.00) con fondo verde suave y doble borde
      10 = Celda Alerta / REVISAR centrada (fondo amarillo suave, texto ámbar bold)
      11 = Celda Alerta / Nota alineada a la izquierda con ajuste de texto (fondo amarillo suave)
      12 = Celda Incluida 28/29 centrada (fondo verde suave, texto verde oscuro bold)
    """
    work_invoices = [dict(inv) for inv in invoices]
    if is_free_sample:
        work_invoices = work_invoices[:3]

    # Clasificación fiscal unificada (idéntica a la web/API)
    summary = summarize_invoices_303(work_invoices)
    by_vat_inc = summary["by_vat_included"]
    total_base = summary["total_base_all"]
    total_iva = summary["total_iva_all"]
    total_irpf = summary["total_irpf_all"]
    total_base_irpf = summary["total_base_irpf"]
    total_gross = summary["total_gross_all"]

    def cell_str(row_idx: int, col_idx: int, val: str, style: int = 4) -> str:
        ref = f"{_col_letter(col_idx)}{row_idx}"
        if str(val).strip().upper() == "REVISAR":
            style = 10
        return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(str(val))}</t></is></c>'

    def cell_num(row_idx: int, col_idx: int, val: float, style: int = 6) -> str:
        ref = f"{_col_letter(col_idx)}{row_idx}"
        return f'<c r="{ref}" s="{style}" t="n"><v>{val:.2f}</v></c>'

    def cell_int(row_idx: int, col_idx: int, val: int, style: int = 7) -> str:
        ref = f"{_col_letter(col_idx)}{row_idx}"
        return f'<c r="{ref}" s="{style}" t="n"><v>{int(val)}</v></c>'

    def cell_formula(row_idx: int, col_idx: int, formula: str, cached_val: float, style: int = 9) -> str:
        ref = f"{_col_letter(col_idx)}{row_idx}"
        return f'<c r="{ref}" s="{style}" t="n"><f>{escape(formula)}</f><v>{cached_val:.2f}</v></c>'

    def cell_formula_int(row_idx: int, col_idx: int, formula: str, cached_val: int, style: int = 13) -> str:
        ref = f"{_col_letter(col_idx)}{row_idx}"
        return f'<c r="{ref}" s="{style}" t="n"><f>{escape(formula)}</f><v>{int(cached_val)}</v></c>'

    def cell_formula_str(row_idx: int, col_idx: int, formula: str, cached_val: str, style: int = 11) -> str:
        ref = f"{_col_letter(col_idx)}{row_idx}"
        return f'<c r="{ref}" s="{style}" t="str"><f>{escape(formula)}</f><v>{escape(str(cached_val))}</v></c>'

    # --- CONSTRUIR HOJA 1: LIBRO REGISTRO DE FACTURAS RECIBIDAS ---
    sheet1_rows = []
    # Fila 1: Banner Título (sin citar artículos de ley ni prometer fichero oficial)
    sheet1_rows.append(
        '<row r="1" ht="28" customHeight="1">'
        + cell_str(1, 1, "LIBRO REGISTRO DE FACTURAS RECIBIDAS (HOJA AUXILIAR DE REVISIÓN)", style=1)
        + "".join(cell_str(1, c, "", style=1) for c in range(2, 17))
        + "</row>"
    )
    # Fila 2: Subtítulo
    today_es = datetime.date.today().strftime("%d/%m/%Y")
    sheet1_rows.append(
        '<row r="2" ht="20" customHeight="1">'
        + cell_str(2, 1, f"Generado por VeriFast.es el {today_es} · Resumen orientativo para revisión; no es un modelo oficial ni asesoramiento fiscal · Cuentas 621-629 orientativas", style=2)
        + "</row>"
    )
    # Fila 3: Vacía separadora
    sheet1_rows.append('<row r="3" ht="10" customHeight="1"/>')

    # Fila 4: Cabeceras (16 columnas: A-P)
    headers = [
        "Nº Orden",
        "Trimestre",
        "Fecha Expedición",
        "Nº Factura",
        "NIF / CIF Emisor",
        "Nombre o Razón Social Emisor",
        "Concepto / Cuenta Contable (Orientativa — Revisar)",
        "Base Imponible (€)",
        "% IVA",
        "Cuota IVA (€)",
        "% IRPF",
        "Retención IRPF (€)",
        "Total Factura (€)",
        "Clasificación 303",
        "Motivo fiscal",
        "Huella Digital SHA-256",
    ]
    sheet1_rows.append(
        '<row r="4" ht="26" customHeight="1">'
        + "".join(cell_str(4, idx + 1, h, style=3) for idx, h in enumerate(headers))
        + "</row>"
    )

    start_data_row = 5
    for i, inv in enumerate(work_invoices):
        r = start_data_row + i
        fecha_raw = str(inv.get("fecha", ""))
        b_inv = float(inv.get("base_imponible", 0.0) or 0.0)
        is_mixto = bool(inv.get("es_iva_mixto")) or str(inv.get("tipo_iva", "")).strip().lower() == "mixto"
        t_iva_inv = 0 if is_mixto else int(round(float(inv.get("tipo_iva", 0) or 0)))
        c_iva_inv = float(inv.get("cuota_iva", 0.0) or 0.0)
        t_irpf_inv = int(round(float(inv.get("tipo_irpf", 0) or 0)))
        c_irpf_inv = float(inv.get("cuota_irpf", 0.0) or 0.0)
        tot_inv = float(inv.get("total", 0.0) or 0.0)
        clasif = str(inv.get("clasificacion_303", STATUS_REVIEW))
        motivo = str(inv.get("motivo_fiscal", ""))

        iva_matches = (not is_mixto) and (abs(round(b_inv * (t_iva_inv / 100.0), 2) - c_iva_inv) <= ARITHMETIC_TOLERANCE_EUR)
        irpf_matches = abs(round(b_inv * (t_irpf_inv / 100.0), 2) - c_irpf_inv) <= ARITHMETIC_TOLERANCE_EUR
        tot_matches = abs(round(b_inv + c_iva_inv - c_irpf_inv, 2) - tot_inv) <= ARITHMETIC_TOLERANCE_EUR

        row_xml = f'<row r="{r}" ht="22" customHeight="1">'
        row_xml += cell_int(r, 1, i + 1, style=7)
        row_xml += cell_str(r, 2, _quarter_from_date(fecha_raw), style=5)
        row_xml += cell_str(r, 3, _format_date_es(fecha_raw), style=5)
        row_xml += cell_str(r, 4, inv.get("num_factura", ""), style=5)
        row_xml += cell_str(r, 5, inv.get("nif", ""), style=5)
        row_xml += cell_str(r, 6, inv.get("proveedor", ""), style=4)
        row_xml += cell_str(r, 7, _resolve_invoice_concept(inv), style=4)
        row_xml += cell_num(r, 8, b_inv, style=6)
        if is_mixto:
            row_xml += cell_str(r, 9, "Mixto", style=10)
            row_xml += cell_num(r, 10, c_iva_inv, style=6)
        else:
            row_xml += cell_int(r, 9, t_iva_inv, style=7)
            if iva_matches:
                row_xml += cell_formula(r, 10, f"ROUND(H{r}*I{r}/100,2)", c_iva_inv, style=6)
            else:
                row_xml += cell_num(r, 10, c_iva_inv, style=6)
        row_xml += cell_int(r, 11, t_irpf_inv, style=7)
        if irpf_matches:
            row_xml += cell_formula(r, 12, f"ROUND(H{r}*K{r}/100,2)", c_irpf_inv, style=6)
        else:
            row_xml += cell_num(r, 12, c_irpf_inv, style=6)
        if tot_matches:
            row_xml += cell_formula(r, 13, f"ROUND(H{r}+J{r}-L{r},2)", tot_inv, style=6)
        else:
            row_xml += cell_num(r, 13, tot_inv, style=6)
        row_xml += cell_str(r, 14, clasif, style=12 if clasif == STATUS_INCLUDED else 10)
        row_xml += cell_str(r, 15, motivo, style=4 if clasif == STATUS_INCLUDED else 11)
        row_xml += cell_str(r, 16, inv.get("huella_sha256", ""), style=4)
        row_xml += "</row>"
        sheet1_rows.append(row_xml)

    if not work_invoices:
        # Fila vacía base para mantener referencias válidas en fórmulas de la Hoja 2
        empty_xml = f'<row r="{start_data_row}" ht="20" customHeight="1">'
        empty_xml += cell_num(start_data_row, 8, 0.0, style=6)
        empty_xml += cell_int(start_data_row, 9, 0, style=7)
        empty_xml += cell_num(start_data_row, 10, 0.0, style=6)
        empty_xml += cell_int(start_data_row, 11, 0, style=7)
        empty_xml += cell_num(start_data_row, 12, 0.0, style=6)
        empty_xml += cell_num(start_data_row, 13, 0.0, style=6)
        empty_xml += cell_str(start_data_row, 14, STATUS_REVIEW, style=10)
        empty_xml += cell_str(start_data_row, 15, "-", style=4)
        empty_xml += "</row>"
        sheet1_rows.append(empty_xml)

    end_data_row = max(start_data_row, start_data_row + len(work_invoices) - 1)
    tot_row = end_data_row + 1

    # Fórmulas seguras sin doble resta: excluyen pares "*Emparejado neto 0*" y abonos sin signo (>0) NO emparejados
    paired_crit = f"*{PAIRED_NET_ZERO_TAG}*"
    not_paired_crit = f"<>*{PAIRED_NET_ZERO_TAG}*"
    f_tot_h = (
        f'SUM(H{start_data_row}:H{end_data_row})'
        f'-SUMIFS(H{start_data_row}:H{end_data_row},O{start_data_row}:O{end_data_row},"{paired_crit}")'
        f'-SUMIFS(H{start_data_row}:H{end_data_row},O{start_data_row}:O{end_data_row},"*sin signo negativo*",O{start_data_row}:O{end_data_row},"{not_paired_crit}",H{start_data_row}:H{end_data_row},">0")'
    )
    f_tot_j = (
        f'SUM(J{start_data_row}:J{end_data_row})'
        f'-SUMIFS(J{start_data_row}:J{end_data_row},O{start_data_row}:O{end_data_row},"{paired_crit}")'
        f'-SUMIFS(J{start_data_row}:J{end_data_row},O{start_data_row}:O{end_data_row},"*sin signo negativo*",O{start_data_row}:O{end_data_row},"{not_paired_crit}",J{start_data_row}:J{end_data_row},">0")'
    )
    f_tot_l = (
        f'SUM(L{start_data_row}:L{end_data_row})'
        f'-SUMIFS(L{start_data_row}:L{end_data_row},O{start_data_row}:O{end_data_row},"{paired_crit}")'
        f'-SUMIFS(L{start_data_row}:L{end_data_row},O{start_data_row}:O{end_data_row},"*sin signo negativo*",O{start_data_row}:O{end_data_row},"{not_paired_crit}",L{start_data_row}:L{end_data_row},">0")'
    )
    f_tot_m = (
        f'SUM(M{start_data_row}:M{end_data_row})'
        f'-SUMIFS(M{start_data_row}:M{end_data_row},O{start_data_row}:O{end_data_row},"{paired_crit}")'
        f'-SUMIFS(M{start_data_row}:M{end_data_row},O{start_data_row}:O{end_data_row},"*sin signo negativo*",O{start_data_row}:O{end_data_row},"{not_paired_crit}",M{start_data_row}:M{end_data_row},">0")'
    )

    has_uns_s1 = summary["abonos_positive_count"] > 0
    has_paired = summary["paired_count"] > 0
    s1_tot_label = (
        "TOTALES NETOS DEL LOTE (SIN ABONOS EN POSITIVO):"
        if (has_uns_s1 or has_paired)
        else "TOTALES DEL LOTE (INCLUIDAS + REVISAR):"
    )
    s1_note_parts = []
    if has_paired:
        s1_note_parts.append(f"✓ {summary['paired_note']}")
    if has_uns_s1:
        s1_note_parts.append(
            f"⚠ Excluye {summary['abonos_positive_count']} abono(s) sin signo negativo ({summary['abonos_positive_total']:.2f} € pendientes de descontar)"
        )
    s1_tot_note = " · ".join(s1_note_parts) if s1_note_parts else "Ver pestañas 2 y 3"

    tot_xml = f'<row r="{tot_row}" ht="24" customHeight="1">'
    for c in range(1, 7):
        tot_xml += cell_str(tot_row, c, "", style=8)
    tot_xml += cell_str(tot_row, 7, s1_tot_label, style=8)
    tot_xml += cell_formula(tot_row, 8, f_tot_h, total_base, style=9)
    tot_xml += cell_str(tot_row, 9, "", style=8)
    tot_xml += cell_formula(tot_row, 10, f_tot_j, total_iva, style=9)
    tot_xml += cell_str(tot_row, 11, "", style=8)
    tot_xml += cell_formula(tot_row, 12, f_tot_l, total_irpf, style=9)
    tot_xml += cell_formula(tot_row, 13, f_tot_m, total_gross, style=9)
    tot_xml += cell_str(tot_row, 14, f"{summary['included_count']} incl. / {summary['excluded_count']} revisar", style=8)
    tot_xml += cell_str(tot_row, 15, s1_tot_note, style=11 if has_uns_s1 else 8)
    tot_xml += cell_str(tot_row, 16, f"{len(work_invoices)} facturas en lote", style=8)
    tot_xml += "</row>"
    sheet1_rows.append(tot_xml)

    s1_merges = ['<mergeCell ref="A1:P1"/>', '<mergeCell ref="A2:P2"/>']
    if is_free_sample:
        notice_row = (tot_row + 2) if work_invoices else (start_data_row + 1)
        notice_text = "VERSIÓN GRATUITA (MÁX. 3 FACTURAS) · Desbloquea hasta 150 facturas (19 €) o uso anual ilimitado (49 €) en https://verifast.es"
        sheet1_rows.append(
            f'<row r="{notice_row}" ht="24" customHeight="1">'
            + cell_str(notice_row, 1, notice_text, style=1)
            + "".join(cell_str(notice_row, c, "", style=1) for c in range(2, 17))
            + "</row>"
        )
        s1_merges.append(f'<mergeCell ref="A{notice_row}:P{notice_row}"/>')

    sheet1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="10" customWidth="1"/>
    <col min="2" max="2" width="12" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
    <col min="4" max="4" width="18" customWidth="1"/>
    <col min="5" max="5" width="18" customWidth="1"/>
    <col min="6" max="6" width="40" customWidth="1"/>
    <col min="7" max="7" width="44" customWidth="1"/>
    <col min="8" max="8" width="18" customWidth="1"/>
    <col min="9" max="9" width="10" customWidth="1"/>
    <col min="10" max="10" width="18" customWidth="1"/>
    <col min="11" max="11" width="10" customWidth="1"/>
    <col min="12" max="12" width="18" customWidth="1"/>
    <col min="13" max="13" width="18" customWidth="1"/>
    <col min="14" max="14" width="22" customWidth="1"/>
    <col min="15" max="15" width="48" customWidth="1"/>
    <col min="16" max="16" width="66" customWidth="1"/>
  </cols>
  <sheetData>
    {''.join(sheet1_rows)}
  </sheetData>
  <mergeCells count="{len(s1_merges)}">
    {''.join(s1_merges)}
  </mergeCells>
  <dataValidations count="1">
    <dataValidation type="list" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="N{start_data_row}:N{end_data_row}">
      <formula1>&quot;{STATUS_INCLUDED},{STATUS_REVIEW}&quot;</formula1>
    </dataValidation>
  </dataValidations>
</worksheet>"""

    # --- CONSTRUIR HOJA 2: RESUMEN ORIENTATIVO MODELO 303, 130 Y RETENCIONES IRPF ---
    s2 = []
    s2.append(
        '<row r="1" ht="28" customHeight="1">'
        + cell_str(1, 1, "RESUMEN ORIENTATIVO DEL TRIMESTRE (MODELOS 303, 130 Y RETENCIONES IRPF)", style=1)
        + "".join(cell_str(1, c, "", style=1) for c in range(2, 6))
        + "</row>"
    )
    s2.append(
        '<row r="2" ht="20" customHeight="1">'
        + cell_str(2, 1, "Resumen orientativo para revisión; no es un modelo oficial ni asesoramiento fiscal", style=2)
        + "</row>"
    )
    s2.append('<row r="3" ht="10" customHeight="1"/>')
    s2.append(
        '<row r="4" ht="24" customHeight="1">'
        + cell_str(4, 1, "Modelo AEAT", style=3)
        + cell_str(4, 2, "Casilla / Concepto Tributario", style=3)
        + cell_str(4, 3, "Tramo / Conteo", style=3)
        + cell_str(4, 4, "Base Imponible (€)", style=3)
        + cell_str(4, 5, "Cuota / IVA (€)", style=3)
        + "</row>"
    )

    s1_ref = "'1. Libro Registro AEAT'"
    rng_h = f"{s1_ref}!$H${start_data_row}:$H${end_data_row}"
    rng_i = f"{s1_ref}!$I${start_data_row}:$I${end_data_row}"
    rng_j = f"{s1_ref}!$J${start_data_row}:$J${end_data_row}"
    rng_k = f"{s1_ref}!$K${start_data_row}:$K${end_data_row}"
    rng_n = f"{s1_ref}!$N${start_data_row}:$N${end_data_row}"
    rng_o = f"{s1_ref}!$O${start_data_row}:$O${end_data_row}"

    summary_items = [
        ("Modelo 303 (IVA)", "Operaciones interiores corrientes al tipo general (solo incluidas)", "General (21%)", 21, by_vat_inc[21]["base"], by_vat_inc[21]["cuota"]),
        ("Modelo 303 (IVA)", "Operaciones interiores corrientes al tipo reducido (solo incluidas)", "Reducido (10%)", 10, by_vat_inc[10]["base"], by_vat_inc[10]["cuota"]),
        ("Modelo 303 (IVA)", "Operaciones interiores corrientes al tipo superreducido (solo incluidas)", "Superreducido (4%)", 4, by_vat_inc[4]["base"], by_vat_inc[4]["cuota"]),
    ]
    for idx, (mod, desc, tramo, rate_val, b_val, c_val) in enumerate(summary_items):
        rr = 5 + idx
        f_base = f'SUMIFS({rng_h},{rng_i},{rate_val},{rng_n},"{STATUS_INCLUDED}")'
        f_cuota = f'SUMIFS({rng_j},{rng_i},{rate_val},{rng_n},"{STATUS_INCLUDED}")'
        s2.append(
            f'<row r="{rr}" ht="20" customHeight="1">'
            + cell_str(rr, 1, mod, style=5)
            + cell_str(rr, 2, desc, style=4)
            + cell_str(rr, 3, tramo, style=5)
            + cell_formula(rr, 4, f_base, b_val, style=6)
            + cell_formula(rr, 5, f_cuota, c_val, style=6)
            + "</row>"
        )

    # Fila 8: Facturas excluidas de casillas 28 y 29 (NO se suman en la fila 9; sin doble resta y neteando pares Emparejado neto 0)
    f_excl_cnt = f'COUNTIFS({rng_n},"{STATUS_REVIEW}")'
    f_excl_base = (
        f'SUMIFS({rng_h},{rng_n},"{STATUS_REVIEW}",{rng_o},"{not_paired_crit}")'
        f'-SUMIFS({rng_h},{rng_n},"{STATUS_REVIEW}",{rng_o},"*sin signo negativo*",{rng_o},"{not_paired_crit}",{rng_h},">0")'
    )
    f_excl_iva = (
        f'SUMIFS({rng_j},{rng_n},"{STATUS_REVIEW}",{rng_o},"{not_paired_crit}")'
        f'-SUMIFS({rng_j},{rng_n},"{STATUS_REVIEW}",{rng_o},"*sin signo negativo*",{rng_o},"{not_paired_crit}",{rng_j},">0")'
    )
    s2.append(
        '<row r="8" ht="22" customHeight="1">'
        + cell_str(8, 1, STATUS_REVIEW, style=10)
        + cell_str(8, 2, "Excluidas de casillas 28 y 29 (extranjeras, 0%/exentas, ISP, DUA, abonos, multi-IVA, inversión o dudosas)", style=11)
        + cell_formula_int(8, 3, f_excl_cnt, summary["excluded_count"], style=14)
        + cell_formula(8, 4, f_excl_base, summary["excluded_base_safe"], style=6)
        + cell_formula(8, 5, f_excl_iva, summary["excluded_iva_safe"], style=6)
        + "</row>"
    )

    # Fila 9: Casillas 28 y 29 Total Modelo 303 — SUMIFS SOLO filas "Incluida 28/29"
    f_inc_cnt = f'COUNTIFS({rng_n},"{STATUS_INCLUDED}")'
    f_base_28 = f'SUMIFS({rng_h},{rng_n},"{STATUS_INCLUDED}")'
    f_iva_29 = f'SUMIFS({rng_j},{rng_n},"{STATUS_INCLUDED}")'
    s2.append(
        '<row r="9" ht="24" customHeight="1">'
        + cell_str(9, 1, "MODELO 303 TOTAL", style=8)
        + cell_str(9, 2, "Ref. orientativa Casillas [28] y [29] (SOLO operaciones interiores corrientes incluidas)", style=8)
        + cell_formula_int(9, 3, f_inc_cnt, summary["included_count"], style=14)
        + cell_formula(9, 4, f_base_28, summary["base_28"], style=9)
        + cell_formula(9, 5, f_iva_29, summary["iva_29"], style=9)
        + "</row>"
    )

    # Fila 10: Aviso dinámico de abonos / rectificativas NO emparejados en VALOR ABSOLUTO (sin neteo, sin CSE y sin TEXT())
    abono_crit = f'*{CREDIT_NOTE_REASON_TAG}*'
    f_abono_cnt = f'COUNTIFS({rng_n},"{STATUS_REVIEW}",{rng_o},"{abono_crit}",{rng_o},"{not_paired_crit}")'
    f_paired_rows_cnt = f'COUNTIFS({rng_o},"{paired_crit}")'
    f_abono_msg = (
        f'IF({f_abono_cnt}>0,"{CREDIT_NOTE_WARNING_TEXT}",'
        f'IF({f_paired_rows_cnt}=2,"1 abono emparejado con su factura (neto 0,00 €)",'
        f'IF({f_paired_rows_cnt}>2,"Abonos emparejados con sus facturas (neto 0,00 €)",'
        f'"Sin abonos ni rectificativas excluidos")))'
    )
    f_abono_base_abs = (
        f'-SUMIFS({rng_h},{rng_n},"{STATUS_REVIEW}",{rng_o},"{abono_crit}",{rng_o},"{not_paired_crit}",{rng_h},"<0")'
        f'+SUMIFS({rng_h},{rng_n},"{STATUS_REVIEW}",{rng_o},"{abono_crit}",{rng_o},"{not_paired_crit}",{rng_h},">=0")'
    )
    f_abono_iva_abs = (
        f'-SUMIFS({rng_j},{rng_n},"{STATUS_REVIEW}",{rng_o},"{abono_crit}",{rng_o},"{not_paired_crit}",{rng_j},"<0")'
        f'+SUMIFS({rng_j},{rng_n},"{STATUS_REVIEW}",{rng_o},"{abono_crit}",{rng_o},"{not_paired_crit}",{rng_j},">=0")'
    )
    has_abonos = summary["abonos_count"] > 0
    if has_abonos:
        abono_cached_msg = CREDIT_NOTE_WARNING_TEXT
    elif summary["paired_unsigned_count"] == 1:
        abono_cached_msg = "1 abono emparejado con su factura (neto 0,00 €)"
    elif summary["paired_unsigned_count"] > 1:
        abono_cached_msg = "Abonos emparejados con sus facturas (neto 0,00 €)"
    else:
        abono_cached_msg = "Sin abonos ni rectificativas excluidos"
    s2.append(
        '<row r="10" ht="24" customHeight="1">'
        + cell_str(10, 1, "ABONOS EXCLUIDOS (|valor abs.|)", style=10 if has_abonos else (12 if summary["paired_unsigned_count"] > 0 else 5))
        + cell_formula_str(10, 2, f_abono_msg, abono_cached_msg, style=11 if has_abonos else 4)
        + cell_formula_int(10, 3, f_abono_cnt, summary["abonos_count"], style=13)
        + cell_formula(10, 4, f_abono_base_abs, summary["abonos_base"], style=6)
        + cell_formula(10, 5, f_abono_iva_abs, summary["abonos_iva"], style=6)
        + "</row>"
    )

    # Fila 11: Conteo e importe aparte de abonos/rectificativas sin signo negativo NO emparejados
    unsigned_crit = "*sin signo negativo*"
    f_uns_cnt = f'COUNTIFS({rng_n},"{STATUS_REVIEW}",{rng_o},"{unsigned_crit}",{rng_o},"{not_paired_crit}")'
    f_uns_base = f'SUMIFS({rng_h},{rng_n},"{STATUS_REVIEW}",{rng_o},"{unsigned_crit}",{rng_o},"{not_paired_crit}",{rng_h},">0")'
    f_uns_iva = f'SUMIFS({rng_j},{rng_n},"{STATUS_REVIEW}",{rng_o},"{unsigned_crit}",{rng_o},"{not_paired_crit}",{rng_j},">0")'
    has_uns = summary["abonos_positive_count"] > 0
    s2.append(
        '<row r="11" ht="22" customHeight="1">'
        + cell_str(11, 1, "Abonos sin signo negativo", style=10 if has_uns else 5)
        + cell_str(11, 2, "Abonos/rectificativas en positivo SIN emparejar (revisar signo; sumados en valor absoluto en fila 10)", style=11 if has_uns else 4)
        + cell_formula_int(11, 3, f_uns_cnt, summary["abonos_positive_count"], style=15)
        + cell_formula(11, 4, f_uns_base, summary["abonos_positive_base"], style=6)
        + cell_formula(11, 5, f_uns_iva, summary["abonos_positive_iva"], style=6)
        + "</row>"
    )

    # Fila 12: Modelo 130 IRPF — excluye pares Emparejado neto 0 y abonos sin signo (>0) NO emparejados (sin doble resta)
    f_m130_base = (
        f'SUM({rng_h})'
        f'-SUMIFS({rng_h},{rng_o},"{paired_crit}")'
        f'-SUMIFS({rng_h},{rng_o},"{unsigned_crit}",{rng_o},"{not_paired_crit}",{rng_h},">0")'
    )
    f_m130_alert = (
        f'IF(COUNTIFS({rng_o},"{unsigned_crit}",{rng_o},"{not_paired_crit}")>0,'
        f'"⚠ Abonos sin signo excluidos (pendientes de descontar)",'
        f'IF({f_paired_rows_cnt}=2,"1 abono emparejado con su factura (neto 0,00 €)",'
        f'IF({f_paired_rows_cnt}>2,"Abonos emparejados con sus facturas (neto 0,00 €)",'
        f'IF(COUNTIFS({rng_o},"*{PAIRED_NEG_ALREADY_NETTED_TAG}*")>0,"Abono emparejado ya restado por signo negativo (neto 0,00 €)",'
        f'IF(COUNTIFS({rng_o},"{abono_crit}",{rng_o},"{not_paired_crit}")>0,'
        f'"Incluye abonos negativos restados · Ver nota 130","Ver nota 130")))))'
    )
    if summary["abonos_positive_count"] > 0:
        m130_alert_cached = "⚠ Abonos sin signo excluidos (pendientes de descontar)"
    elif summary["paired_unsigned_count"] == 1:
        m130_alert_cached = "1 abono emparejado con su factura (neto 0,00 €)"
    elif summary["paired_unsigned_count"] > 1:
        m130_alert_cached = "Abonos emparejados con sus facturas (neto 0,00 €)"
    elif summary["paired_negative_count"] > 0:
        m130_alert_cached = "Abono emparejado ya restado por signo negativo (neto 0,00 €)"
    elif summary["abonos_count"] > 0:
        m130_alert_cached = "Incluye abonos negativos restados · Ver nota 130"
    else:
        m130_alert_cached = "Ver nota 130"

    s2.append(
        '<row r="12" ht="26" customHeight="1">'
        + cell_str(12, 1, "MODELO 130 (IRPF)", style=8)
        + cell_str(12, 2, "Base de gastos del trimestre (para trasladar al Modelo 130) — sin abonos en positivo", style=8)
        + cell_str(12, 3, "Gastos netos lote", style=8)
        + cell_formula(12, 4, f_m130_base, summary["base_gastos_130"], style=9)
        + cell_formula_str(12, 5, f_m130_alert, m130_alert_cached, style=11 if summary["abonos_positive_count"] > 0 else 8)
        + "</row>"
    )
    # Fila 13: Nota obligatoria Modelo 130 acumulado + pares emparejados + abonos pendientes + multi-trimestre
    nota_130_parts = [
        "NOTA MODELO 130: El Modelo 130 es acumulado desde el 1 de enero: hay que combinar ingresos y gastos de todos los trimestres acumulados, pagos previos y retenciones."
    ]
    if summary["paired_note"]:
        nota_130_parts.append(f"✓ {summary['paired_note']}.")
    if summary["abonos_positive_count"] > 0:
        nota_130_parts.append(
            f"⚠ ABONOS SIN SIGNO: Se han excluido {summary['abonos_positive_count']} abono(s) sin signo negativo ({summary['abonos_positive_base']:.2f} € de base) para no inflar el gasto; comprueba si anulan compras de este lote."
        )
    if summary["multi_quarter_warning"]:
        nota_130_parts.append(f"⚠ {summary['multi_quarter_warning']}")
    s2.append(
        '<row r="13" ht="42" customHeight="1">'
        + cell_str(13, 1, " ".join(nota_130_parts), style=11)
        + "".join(cell_str(13, c, "", style=11) for c in range(2, 6))
        + "</row>"
    )
    # Fila 14: Retenciones IRPF (Modelo 111 profesionales o Modelo 115 alquileres)
    f_base_irpf = f'SUMIF({rng_k},">0",{rng_h})'
    s2.append(
        '<row r="14" ht="24" customHeight="1">'
        + cell_str(14, 1, "RETENCIONES IRPF", style=8)
        + cell_str(14, 2, "Retenciones de IRPF practicadas (revisar Modelo 111 o Modelo 115)", style=8)
        + cell_str(14, 3, "Mod. 111 / 115", style=8)
        + cell_formula(14, 4, f_base_irpf, total_base_irpf, style=9)
        + cell_formula(14, 5, f"{s1_ref}!L{tot_row}", total_irpf, style=9)
        + "</row>"
    )
    # Fila 15: Nota obligatoria retenciones 111 vs 115
    s2.append(
        '<row r="15" ht="28" customHeight="1">'
        + cell_str(15, 1, "NOTA RETENCIONES IRPF: Revisa si cada retención corresponde al Modelo 111 (profesionales) o al Modelo 115 (alquileres de inmuebles).", style=11)
        + "".join(cell_str(15, c, "", style=11) for c in range(2, 6))
        + "</row>"
    )
    # Fila 16: Nota orientativa y cuentas contables
    s2.append(
        '<row r="16" ht="28" customHeight="1">'
        + cell_str(16, 1, "NOTA GENERAL: Resumen orientativo para revisión; no es un modelo oficial ni asesoramiento fiscal. Revisa las cuentas 621–629 y la pestaña '3. REVISAR fiscalidad' antes de contabilizar o presentar.", style=2)
        + "".join(cell_str(16, c, "", style=2) for c in range(2, 6))
        + "</row>"
    )

    s2_merges = [
        '<mergeCell ref="A1:E1"/>',
        '<mergeCell ref="A2:E2"/>',
        '<mergeCell ref="A13:E13"/>',
        '<mergeCell ref="A15:E15"/>',
        '<mergeCell ref="A16:E16"/>',
    ]
    if is_free_sample:
        notice_s2 = "VERSIÓN GRATUITA (MÁX. 3 FACTURAS) · Desbloquea el trimestre completo en https://verifast.es"
        s2.append(
            '<row r="18" ht="24" customHeight="1">'
            + cell_str(18, 1, notice_s2, style=1)
            + "".join(cell_str(18, c, "", style=1) for c in range(2, 6))
            + "</row>"
        )
        s2_merges.append('<mergeCell ref="A18:E18"/>')

    sheet2_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="24" customWidth="1"/>
    <col min="2" max="2" width="72" customWidth="1"/>
    <col min="3" max="3" width="22" customWidth="1"/>
    <col min="4" max="4" width="22" customWidth="1"/>
    <col min="5" max="5" width="24" customWidth="1"/>
  </cols>
  <sheetData>
    {''.join(s2)}
  </sheetData>
  <mergeCells count="{len(s2_merges)}">
    {''.join(s2_merges)}
  </mergeCells>
</worksheet>"""

    # --- CONSTRUIR HOJA 3: LISTADO APARTE DE FACTURAS 'REVISAR fiscalidad' ---
    s3 = []
    s3.append(
        '<row r="1" ht="28" customHeight="1">'
        + cell_str(1, 1, "FACTURAS EXCLUIDAS DE CASILLAS 28 Y 29 — REVISAR FISCALIDAD", style=1)
        + "".join(cell_str(1, c, "", style=1) for c in range(2, 12))
        + "</row>"
    )
    s3.append(
        '<row r="2" ht="28" customHeight="1">'
        + cell_str(2, 1, "Esta pestaña refleja el estado al exportar. Si cambias la columna N (Clasificación 303) en '1. Libro Registro AEAT', la Hoja 2 se actualiza automáticamente. Resumen orientativo para revisión; no es un modelo oficial ni asesoramiento fiscal.", style=2)
        + "</row>"
    )
    s3.append('<row r="3" ht="10" customHeight="1"/>')
    s3_headers = [
        "Nº Orden (Hoja 1)",
        "Fecha",
        "Nº Factura",
        "NIF / VAT",
        "Proveedor / Emisor",
        "Base Imponible (€)",
        "% IVA",
        "Cuota IVA (€)",
        "Total Factura (€)",
        "Clasificación 303",
        "Motivo fiscal",
    ]
    s3.append(
        '<row r="4" ht="24" customHeight="1">'
        + "".join(cell_str(4, idx + 1, h, style=3) for idx, h in enumerate(s3_headers))
        + "</row>"
    )
    s3_merges = ['<mergeCell ref="A1:K1"/>', '<mergeCell ref="A2:K2"/>']

    excluded_rows = summary["excluded_rows"]
    if not excluded_rows:
        s3.append(
            '<row r="5" ht="24" customHeight="1">'
            + cell_str(5, 1, "No hay facturas marcadas como REVISAR fiscalidad en este lote. Revisa igualmente todos los importes y NIF antes de presentar.", style=12)
            + "".join(cell_str(5, c, "", style=12) for c in range(2, 12))
            + "</row>"
        )
        s3_merges.append('<mergeCell ref="A5:K5"/>')
    else:
        for idx, ex in enumerate(excluded_rows):
            rr = 5 + idx
            is_ex_mixto = bool(ex.get("es_iva_mixto")) or str(ex.get("tipo_iva", "")).strip().lower() == "mixto"
            s3.append(
                f'<row r="{rr}" ht="22" customHeight="1">'
                + cell_int(rr, 1, ex["orden"], style=7)
                + cell_str(rr, 2, _format_date_es(str(ex["fecha"])), style=5)
                + cell_str(rr, 3, ex["num_factura"], style=5)
                + cell_str(rr, 4, ex["nif"], style=5)
                + cell_str(rr, 5, ex["proveedor"], style=4)
                + cell_num(rr, 6, ex["base_imponible"], style=6)
                + (cell_str(rr, 7, "Mixto", style=10) if is_ex_mixto else cell_int(rr, 7, int(ex["tipo_iva"]), style=7))
                + cell_num(rr, 8, ex["cuota_iva"], style=6)
                + cell_num(rr, 9, ex["total"], style=6)
                + cell_str(rr, 10, ex["clasificacion_303"], style=10)
                + cell_str(rr, 11, ex["motivo_fiscal"], style=11)
                + "</row>"
            )
        ex_end = 4 + len(excluded_rows)
        ex_tot = ex_end + 1
        f_s3_f = (
            f'SUM(F5:F{ex_end})'
            f'-SUMIFS(F5:F{ex_end},K5:K{ex_end},"{paired_crit}")'
            f'-SUMIFS(F5:F{ex_end},K5:K{ex_end},"*sin signo negativo*",K5:K{ex_end},"{not_paired_crit}",F5:F{ex_end},">0")'
        )
        f_s3_h = (
            f'SUM(H5:H{ex_end})'
            f'-SUMIFS(H5:H{ex_end},K5:K{ex_end},"{paired_crit}")'
            f'-SUMIFS(H5:H{ex_end},K5:K{ex_end},"*sin signo negativo*",K5:K{ex_end},"{not_paired_crit}",H5:H{ex_end},">0")'
        )
        f_s3_i = (
            f'SUM(I5:I{ex_end})'
            f'-SUMIFS(I5:I{ex_end},K5:K{ex_end},"{paired_crit}")'
            f'-SUMIFS(I5:I{ex_end},K5:K{ex_end},"*sin signo negativo*",K5:K{ex_end},"{not_paired_crit}",I5:I{ex_end},">0")'
        )
        has_uns_s3 = summary["abonos_positive_count"] > 0
        s3_note_parts = []
        if summary["paired_note"]:
            s3_note_parts.append(f"✓ {summary['paired_note']}")
        if has_uns_s3:
            s3_note_parts.append(
                f"⚠ Excluye {summary['abonos_positive_count']} abono(s) sin signo negativo ({summary['abonos_positive_total']:.2f} € pendientes de descontar)"
            )
        s3_tot_note = " · ".join(s3_note_parts) if s3_note_parts else "Revisar tratamiento fiscal aparte"
        s3.append(
            f'<row r="{ex_tot}" ht="24" customHeight="1">'
            + "".join(cell_str(ex_tot, c, "", style=8) for c in range(1, 5))
            + cell_str(ex_tot, 5, f"TOTAL EXCLUIDAS ({len(excluded_rows)} filas · neto sin pares/abonos +):", style=8)
            + cell_formula(ex_tot, 6, f_s3_f, summary["excluded_base_safe"], style=9)
            + cell_str(ex_tot, 7, "", style=8)
            + cell_formula(ex_tot, 8, f_s3_h, summary["excluded_iva_safe"], style=9)
            + cell_formula(ex_tot, 9, f_s3_i, summary["excluded_gross_safe"], style=9)
            + cell_str(ex_tot, 10, STATUS_REVIEW, style=10)
            + cell_str(ex_tot, 11, s3_tot_note, style=11 if has_uns_s3 else 8)
            + "</row>"
        )

    sheet3_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="2" width="14" customWidth="1"/>
    <col min="3" max="3" width="18" customWidth="1"/>
    <col min="4" max="4" width="18" customWidth="1"/>
    <col min="5" max="5" width="38" customWidth="1"/>
    <col min="6" max="6" width="18" customWidth="1"/>
    <col min="7" max="7" width="10" customWidth="1"/>
    <col min="8" max="8" width="16" customWidth="1"/>
    <col min="9" max="9" width="18" customWidth="1"/>
    <col min="10" max="10" width="22" customWidth="1"/>
    <col min="11" max="11" width="56" customWidth="1"/>
  </cols>
  <sheetData>
    {''.join(s3)}
  </sheetData>
  <mergeCells count="{len(s3_merges)}">
    {''.join(s3_merges)}
  </mergeCells>
</worksheet>"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="#,##0.00 &quot;€&quot;"/>
    <numFmt numFmtId="165" formatCode="0 &quot;abono(s)&quot;"/>
    <numFmt numFmtId="166" formatCode="0 &quot;facturas&quot;"/>
    <numFmt numFmtId="167" formatCode="0 &quot;sin signo -&quot;"/>
  </numFmts>
  <fonts count="6">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FF475569"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF065F46"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F172A"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF059669"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD1FAE5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
    </border>
    <border>
      <left style="thin"><color rgb="FF059669"/></left>
      <right style="thin"><color rgb="FF059669"/></right>
      <top style="medium"><color rgb="FF059669"/></top>
      <bottom style="double"><color rgb="FF059669"/></bottom>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="16">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment vertical="center" indent="1"/>
    </xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment vertical="center" indent="1"/>
    </xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">
      <alignment vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
    <xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
    <xf numFmtId="164" fontId="4" fillId="5" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="left" vertical="center" wrapText="1" indent="1"/>
    </xf>
    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="165" fontId="5" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="166" fontId="4" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="167" fontId="5" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
  </cellXfs>
</styleSheet>"""

    workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="1. Libro Registro AEAT" sheetId="1" r:id="rId1"/>
    <sheet name="2. Resumen Mod 303 y 130" sheetId="2" r:id="rId2"/>
    <sheet name="3. REVISAR fiscalidad" sheetId="3" r:id="rId3"/>
  </sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>"""

    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

    mem_zip = io.BytesIO()
    with zipfile.ZipFile(mem_zip, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)
        zf.writestr("xl/worksheets/sheet3.xml", sheet3_xml)

    return mem_zip.getvalue()
