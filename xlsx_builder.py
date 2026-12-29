import io
import re
import zipfile
import datetime
from xml.sax.saxutils import escape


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
    con 2 hojas profesionales, anchos de columna ajustados, formato moneda (€),
    fórmulas reales =SUM() y cuadro de liquidación para Modelo 303 y Modelo 130.
    Si is_free_sample=True, aplica tope estricto de 3 facturas e incluye fila de aviso de versión gratuita.
    Estilos (s):
      0 = Normal
      1 = Título Principal (14pt Bold Blanco sobre Azul Oscuro)
      2 = Subtítulo / Metadatos (10pt Gris Oscuro)
      3 = Cabecera de Tabla (10pt Bold Blanco sobre Verde Esmeralda / Slate)
      4 = Celda Texto Normal con bordes
      5 = Celda Texto Centrado (Fecha / Trimestre / NIF) con bordes
      6 = Celda Moneda (€ #,##0.00) con bordes
      7 = Celda Porcentaje / Entero centrado con bordes
      8 = Fila TOTAL Texto Bold con fondo gris claro y doble borde
      9 = Fila TOTAL Moneda Bold (€ #,##0.00) con fondo verde suave y doble borde
    """
    if is_free_sample:
        invoices = list(invoices)[:3]

    # 1. Calcular desglose por tipos de IVA para la Hoja 2 (Resumen Modelo 303 y 130)
    by_vat = {21: {"base": 0.0, "cuota": 0.0}, 10: {"base": 0.0, "cuota": 0.0}, 4: {"base": 0.0, "cuota": 0.0}, 0: {"base": 0.0, "cuota": 0.0}}
    total_base = 0.0
    total_iva = 0.0
    total_irpf = 0.0
    total_base_irpf = 0.0
    total_gross = 0.0

    for inv in invoices:
        b = float(inv.get("base_imponible", 0.0))
        t_iva = int(inv.get("tipo_iva", 21))
        c_iva = float(inv.get("cuota_iva", 0.0))
        c_irpf = float(inv.get("cuota_irpf", 0.0))
        tot = float(inv.get("total", 0.0))

        bucket = t_iva if t_iva in by_vat else 21
        by_vat[bucket]["base"] += b
        by_vat[bucket]["cuota"] += c_iva

        total_base += b
        total_iva += c_iva
        total_irpf += c_irpf
        if c_irpf > 0 or int(inv.get("tipo_irpf", 0)) > 0:
            total_base_irpf += b
        total_gross += tot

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

    # --- CONSTRUIR HOJA 1: LIBRO REGISTRO DE FACTURAS RECIBIDAS (AEAT) ---
    sheet1_rows = []
    # Fila 1: Banner Título
    sheet1_rows.append(
        '<row r="1" ht="28" customHeight="1">'
        + cell_str(1, 1, "LIBRO REGISTRO DE FACTURAS Y GASTOS (ESTRUCTURA COMPATIBLE AEAT - ART. 64 RIVA)", style=1)
        + "".join(cell_str(1, c, "", style=1) for c in range(2, 15))
        + "</row>"
    )
    # Fila 2: Subtítulo
    today_es = datetime.date.today().strftime("%d/%m/%Y")
    sheet1_rows.append(
        '<row r="2" ht="20" customHeight="1">'
        + cell_str(2, 1, f"Generado por VeriFast.es el {today_es} · Libro Registro (estructura compatible AEAT) · Cuentas 621-629 orientativas (revisar) · Control de integridad SHA-256", style=2)
        + "</row>"
    )
    # Fila 3: Vacía separadora
    sheet1_rows.append('<row r="3" ht="10" customHeight="1"/>')

    # Fila 4: Cabeceras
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
        "Cuota IVA Deducible (€)",
        "% IRPF",
        "Retención IRPF (€)",
        "Total Factura (€)",
        "Huella Digital SHA-256",
    ]
    sheet1_rows.append(
        '<row r="4" ht="24" customHeight="1">'
        + "".join(cell_str(4, idx + 1, h, style=3) for idx, h in enumerate(headers))
        + "</row>"
    )

    start_data_row = 5
    for i, inv in enumerate(invoices):
        r = start_data_row + i
        fecha_raw = str(inv.get("fecha", ""))
        b_inv = float(inv.get("base_imponible", 0.0))
        t_iva_inv = int(inv.get("tipo_iva", 21))
        c_iva_inv = float(inv.get("cuota_iva", 0.0))
        t_irpf_inv = int(inv.get("tipo_irpf", 0))
        c_irpf_inv = float(inv.get("cuota_irpf", 0.0))
        tot_inv = float(inv.get("total", 0.0))

        row_xml = f'<row r="{r}" ht="20" customHeight="1">'
        row_xml += cell_int(r, 1, i + 1, style=7)
        row_xml += cell_str(r, 2, _quarter_from_date(fecha_raw), style=5)
        row_xml += cell_str(r, 3, _format_date_es(fecha_raw), style=5)
        row_xml += cell_str(r, 4, inv.get("num_factura", ""), style=5)
        row_xml += cell_str(r, 5, inv.get("nif", ""), style=5)
        row_xml += cell_str(r, 6, inv.get("proveedor", ""), style=4)
        row_xml += cell_str(r, 7, _resolve_invoice_concept(inv), style=4)
        row_xml += cell_num(r, 8, b_inv, style=6)
        row_xml += cell_int(r, 9, t_iva_inv, style=7)
        row_xml += cell_formula(r, 10, f"ROUND(H{r}*I{r}/100,2)", c_iva_inv, style=6)
        row_xml += cell_int(r, 11, t_irpf_inv, style=7)
        row_xml += cell_formula(r, 12, f"ROUND(H{r}*K{r}/100,2)", c_irpf_inv, style=6)
        row_xml += cell_formula(r, 13, f"ROUND(H{r}+J{r}-L{r},2)", tot_inv, style=6)
        row_xml += cell_str(r, 14, inv.get("huella_sha256", ""), style=4)
        row_xml += "</row>"
        sheet1_rows.append(row_xml)

    if not invoices:
        # Fila vacía base para mantener referencias válidas en fórmulas de la Hoja 2
        empty_xml = f'<row r="{start_data_row}" ht="20" customHeight="1">'
        empty_xml += cell_num(start_data_row, 8, 0.0, style=6)
        empty_xml += cell_int(start_data_row, 9, 21, style=7)
        empty_xml += cell_num(start_data_row, 10, 0.0, style=6)
        empty_xml += cell_int(start_data_row, 11, 0, style=7)
        empty_xml += cell_num(start_data_row, 12, 0.0, style=6)
        empty_xml += cell_num(start_data_row, 13, 0.0, style=6)
        empty_xml += "</row>"
        sheet1_rows.append(empty_xml)

    end_data_row = max(start_data_row, start_data_row + len(invoices) - 1)
    tot_row = end_data_row + 1

    tot_xml = f'<row r="{tot_row}" ht="24" customHeight="1">'
    for c in range(1, 7):
        tot_xml += cell_str(tot_row, c, "", style=8)
    tot_xml += cell_str(tot_row, 7, "TOTALES ACUMULADOS TRIMESTRE:", style=8)
    tot_xml += cell_formula(tot_row, 8, f"SUM(H{start_data_row}:H{end_data_row})", total_base, style=9)
    tot_xml += cell_str(tot_row, 9, "", style=8)
    tot_xml += cell_formula(tot_row, 10, f"SUM(J{start_data_row}:J{end_data_row})", total_iva, style=9)
    tot_xml += cell_str(tot_row, 11, "", style=8)
    tot_xml += cell_formula(tot_row, 12, f"SUM(L{start_data_row}:L{end_data_row})", total_irpf, style=9)
    tot_xml += cell_formula(tot_row, 13, f"SUM(M{start_data_row}:M{end_data_row})", total_gross, style=9)
    tot_xml += cell_str(tot_row, 14, f"{len(invoices)} facturas verificadas", style=8)
    tot_xml += "</row>"
    sheet1_rows.append(tot_xml)

    s1_merges = ['<mergeCell ref="A1:N1"/>', '<mergeCell ref="A2:N2"/>']
    if is_free_sample:
        notice_row = (tot_row + 2) if invoices else (start_data_row + 1)
        notice_text = "VERSIÓN GRATUITA (MÁX. 3 FACTURAS) · Desbloquea hasta 150 facturas (19 €) o uso anual ilimitado (49 €) en https://verifast.es"
        sheet1_rows.append(
            f'<row r="{notice_row}" ht="24" customHeight="1">'
            + cell_str(notice_row, 1, notice_text, style=1)
            + "".join(cell_str(notice_row, c, "", style=1) for c in range(2, 15))
            + "</row>"
        )
        s1_merges.append(f'<mergeCell ref="A{notice_row}:N{notice_row}"/>')

    sheet1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="10" customWidth="1"/>
    <col min="2" max="2" width="12" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
    <col min="4" max="4" width="18" customWidth="1"/>
    <col min="5" max="5" width="16" customWidth="1"/>
    <col min="6" max="6" width="42" customWidth="1"/>
    <col min="7" max="7" width="46" customWidth="1"/>
    <col min="8" max="8" width="18" customWidth="1"/>
    <col min="9" max="9" width="10" customWidth="1"/>
    <col min="10" max="10" width="22" customWidth="1"/>
    <col min="11" max="11" width="10" customWidth="1"/>
    <col min="12" max="12" width="18" customWidth="1"/>
    <col min="13" max="13" width="18" customWidth="1"/>
    <col min="14" max="14" width="68" customWidth="1"/>
  </cols>
  <sheetData>
    {''.join(sheet1_rows)}
  </sheetData>
  <mergeCells count="{len(s1_merges)}">
    {''.join(s1_merges)}
  </mergeCells>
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
        + cell_str(2, 1, "Referencia orientativa para revisar antes de trasladar a la Sede Electrónica de la AEAT o enviar a gestoría", style=2)
        + "</row>"
    )
    s2.append('<row r="3" ht="10" customHeight="1"/>')
    s2.append(
        '<row r="4" ht="24" customHeight="1">'
        + cell_str(4, 1, "Modelo AEAT", style=3)
        + cell_str(4, 2, "Casilla / Concepto Tributario", style=3)
        + cell_str(4, 3, "Tramo / Tipo", style=3)
        + cell_str(4, 4, "Base Imponible (€)", style=3)
        + cell_str(4, 5, "Cuota / Importe (€)", style=3)
        + "</row>"
    )

    s1_ref = "'1. Libro Registro AEAT'"
    summary_items = [
        ("Modelo 303 (IVA)", "Operaciones interiores corrientes al tipo general", "General (21%)", 21, by_vat[21]["base"], by_vat[21]["cuota"]),
        ("Modelo 303 (IVA)", "Operaciones interiores corrientes al tipo reducido", "Reducido (10%)", 10, by_vat[10]["base"], by_vat[10]["cuota"]),
        ("Modelo 303 (IVA)", "Operaciones interiores corrientes al tipo superreducido", "Superreducido (4%)", 4, by_vat[4]["base"], by_vat[4]["cuota"]),
        ("Modelo 303 (IVA)", "Operaciones exentas o sujetas al 0%", "Exento (0%)", 0, by_vat[0]["base"], 0.0),
    ]
    for idx, (mod, desc, tramo, rate_val, b_val, c_val) in enumerate(summary_items):
        rr = 5 + idx
        f_base = f"SUMIF({s1_ref}!$I${start_data_row}:$I${end_data_row},{rate_val},{s1_ref}!$H${start_data_row}:$H${end_data_row})"
        f_cuota = f"SUMIF({s1_ref}!$I${start_data_row}:$I${end_data_row},{rate_val},{s1_ref}!$J${start_data_row}:$J${end_data_row})"
        s2.append(
            f'<row r="{rr}" ht="20" customHeight="1">'
            + cell_str(rr, 1, mod, style=5)
            + cell_str(rr, 2, desc, style=4)
            + cell_str(rr, 3, tramo, style=5)
            + cell_formula(rr, 4, f_base, b_val, style=6)
            + cell_formula(rr, 5, f_cuota, c_val, style=6)
            + "</row>"
        )

    # Casilla 28 y 29 Total Modelo 303 (referencia orientativa operaciones interiores corrientes)
    s2.append(
        '<row r="9" ht="24" customHeight="1">'
        + cell_str(9, 1, "MODELO 303 TOTAL", style=8)
        + cell_str(9, 2, "Ref. orientativa Casillas [28] y [29] (op. interiores corrientes; bienes de inversión/intracomunitarias aparte)", style=8)
        + cell_str(9, 3, "TOTAL IVA", style=8)
        + cell_formula(9, 4, f"{s1_ref}!H{tot_row}", total_base, style=9)
        + cell_formula(9, 5, f"{s1_ref}!J{tot_row}", total_iva, style=9)
        + "</row>"
    )
    # Modelo 130 IRPF: solo suma de base de gastos del trimestre (SIN aplicar 20% aislado)
    s2.append(
        '<row r="10" ht="24" customHeight="1">'
        + cell_str(10, 1, "MODELO 130 (IRPF)", style=8)
        + cell_str(10, 2, "Base de gastos del trimestre (para trasladar al Modelo 130)", style=8)
        + cell_str(10, 3, "Gastos trimestre", style=8)
        + cell_formula(10, 4, f"{s1_ref}!H{tot_row}", total_base, style=9)
        + cell_str(10, 5, "Ver nota 130", style=8)
        + "</row>"
    )
    # Nota obligatoria Modelo 130 acumulado
    s2.append(
        '<row r="11" ht="30" customHeight="1">'
        + cell_str(11, 1, "NOTA MODELO 130: El Modelo 130 es acumulado desde el 1 de enero: hay que combinar ingresos y gastos de todos los trimestres acumulados, pagos previos y retenciones.", style=11)
        + "".join(cell_str(11, c, "", style=11) for c in range(2, 6))
        + "</row>"
    )
    # Retenciones IRPF (Modelo 111 profesionales o Modelo 115 alquileres)
    f_base_irpf = f'SUMIF({s1_ref}!$K${start_data_row}:$K${end_data_row},">0",{s1_ref}!$H${start_data_row}:$H${end_data_row})'
    s2.append(
        '<row r="12" ht="24" customHeight="1">'
        + cell_str(12, 1, "RETENCIONES IRPF", style=8)
        + cell_str(12, 2, "Retenciones de IRPF practicadas (revisar Modelo 111 o Modelo 115)", style=8)
        + cell_str(12, 3, "Mod. 111 / 115", style=8)
        + cell_formula(12, 4, f_base_irpf, total_base_irpf, style=9)
        + cell_formula(12, 5, f"{s1_ref}!L{tot_row}", total_irpf, style=9)
        + "</row>"
    )
    # Nota obligatoria retenciones 111 vs 115
    s2.append(
        '<row r="13" ht="28" customHeight="1">'
        + cell_str(13, 1, "NOTA RETENCIONES IRPF: Revisa si cada retención corresponde al Modelo 111 (profesionales) o al Modelo 115 (alquileres de inmuebles).", style=11)
        + "".join(cell_str(13, c, "", style=11) for c in range(2, 6))
        + "</row>"
    )
    # Nota cuentas orientativas
    s2.append(
        '<row r="14" ht="24" customHeight="1">'
        + cell_str(14, 1, "NOTA CUENTAS CONTABLES: La cuenta asignada en la Hoja 1 (621–629) es orientativa y requiere revisión antes de contabilizar.", style=2)
        + "".join(cell_str(14, c, "", style=2) for c in range(2, 6))
        + "</row>"
    )

    s2_merges = [
        '<mergeCell ref="A1:E1"/>',
        '<mergeCell ref="A2:E2"/>',
        '<mergeCell ref="A11:E11"/>',
        '<mergeCell ref="A13:E13"/>',
        '<mergeCell ref="A14:E14"/>',
    ]
    if is_free_sample:
        notice_s2 = "VERSIÓN GRATUITA (MÁX. 3 FACTURAS) · Desbloquea el trimestre completo en https://verifast.es"
        s2.append(
            '<row r="16" ht="24" customHeight="1">'
            + cell_str(16, 1, notice_s2, style=1)
            + "".join(cell_str(16, c, "", style=1) for c in range(2, 6))
            + "</row>"
        )
        s2_merges.append('<mergeCell ref="A16:E16"/>')

    sheet2_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="22" customWidth="1"/>
    <col min="2" max="2" width="64" customWidth="1"/>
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

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="#,##0.00 &quot;€&quot;"/>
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
  <cellXfs count="12">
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
  </cellXfs>
</styleSheet>"""

    workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="1. Libro Registro AEAT" sheetId="1" r:id="rId1"/>
    <sheet name="2. Resumen Mod 303 y 130" sheetId="2" r:id="rId2"/>
  </sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>"""

    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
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

    return mem_zip.getvalue()
