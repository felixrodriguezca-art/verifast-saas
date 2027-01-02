"""
Suite de pruebas obligatorias v5.3.3 para la clasificación fiscal unificada del Modelo 303 (casillas 28 y 29).
Verifica:
  1. Persistencia real end-to-end (extract-pdf -> edición de celda tipo index.html -> classify-invoices -> export-aeat)
     y protección anti-manipulación (el servidor ignora flags manipulados por el cliente).
  2. Regla de bien de inversión SOLO por umbral >= INVESTMENT_GOOD_THRESHOLD_EUR (3.005,06 €):
     palabras clave bajo umbral ('reparación furgoneta 200 €') quedan 'Incluida 28/29'.
  3. Abonos y facturas rectificativas (importes negativos o 'factura rectificativa', 'nota de abono',
     'factura de abono', 'credit note'; NUNCA 'abono' suelto como 'abono mediante transferencia'):
     excluidos de 28/29 + aviso exacto 'Hay abonos sin restar: los totales pueden estar inflados' en web y Excel
     con fórmulas dinámicas en inglés IF/COUNTIFS/SUMIFS (sin TEXT()).
  4. Factura multi-IVA (21 % y 10 % simultáneos) -> 'REVISAR fiscalidad' (sin inventar tipo único ni medio).
  5. Límites y seguridad de POST /api/classify-invoices (tamaño 256 KB -> 413, filas 3/60 -> 403/400, rate-limit -> 429).
  6. Detalles Excel con openpyxl: columnas H/J/N/O, DataValidation desplegable en N, nota en pestaña 3,
     cero artículos de ley/BOE y /api/health == v5.3.3.
"""

import base64
import io
import json
import os
import threading
import urllib.error
import urllib.request
import zipfile
from datetime import datetime, timedelta, timezone
from http.server import ThreadingHTTPServer

import openpyxl

# Configurar entorno de test antes de importar app
os.environ.setdefault("SESSION_SECRET", "test_session_secret_modelo303_2026")
os.environ.setdefault("LICENSE_SALT", "test_license_salt_modelo303_2026")
os.environ.setdefault("COOKIE_SECURE", "0")

from verifast_saas import app as vf_app
from verifast_saas.fiscal_classifier import (
    ARITHMETIC_TOLERANCE_EUR,
    CREDIT_NOTE_REASON_TAG,
    CREDIT_NOTE_WARNING_TEXT,
    INVESTMENT_GOOD_THRESHOLD_EUR,
    STATUS_INCLUDED,
    STATUS_REVIEW,
    summarize_invoices_303,
)
from verifast_saas.xlsx_builder import build_aeat_xlsx


def _http_json(opener, url: str, payload: dict = None, headers: dict = None, method: str = "POST"):
    hdrs = dict(headers or {})
    data = None
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        hdrs.setdefault("Content-Type", "application/json")
    req = urllib.request.Request(url, data=data, headers=hdrs, method=method)
    try:
        with opener.open(req, timeout=10) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", errors="ignore")
        try:
            body = json.loads(raw)
        except Exception:
            body = {"raw": raw}
        return e.code, body


def _eval_sheet1_sumifs_openpyxl(ws1, end_row: int, status_filter: str, vat_filter=None, motivo_substr=None):
    """Evalúa de forma independiente SUMIFS/COUNTIFS sobre los valores reales de Hoja 1."""
    cnt = 0
    s_base = 0.0
    s_iva = 0.0
    for r in range(5, end_row + 1):
        status = ws1[f"N{r}"].value
        motivo = str(ws1[f"O{r}"].value or "")
        vat = ws1[f"I{r}"].value
        base = float(ws1[f"H{r}"].value or 0.0)
        iva = float(ws1[f"J{r}"].value or 0.0)
        if status != status_filter:
            continue
        if vat_filter is not None:
            if isinstance(vat, str):
                continue
            if int(round(float(vat or 0))) != int(vat_filter):
                continue
        if motivo_substr is not None and motivo_substr.lower() not in motivo.lower():
            continue
        cnt += 1
        s_base += base
        s_iva += iva
    return cnt, round(s_base, 2), round(s_iva, 2)


def build_raw_cases() -> list:
    """Devuelve lista de (label, raw_text_or_dict, filename, expected_included, expected_abono)."""
    return [
        (
            "1. Nacional IVA 21 %",
            "TELEFONICA DE ESPANA, S.A.U.\nCIF: A-82018474\nMadrid, España\nFACTURA Nº 2026/1001\nFecha: 10/11/2026\nFibra óptica oficina y línea móvil\nBase Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "es_21.pdf", True, False,
        ),
        (
            "2. Nacional IVA 10 %",
            "HOSTAL CENTRAL MADRID, S.L.\nCIF: B84512390\nFACTURA N. 2026/2044\nFecha: 14/11/2026\nAlojamiento desplazamiento profesional\nBase Imponible: 200,00\nIVA 10%: 20,00\nTotal Factura: 220,00",
            "es_10.pdf", True, False,
        ),
        (
            "3. Nacional IVA 4 %",
            "LIBRERIA TECNICA NORTE, S.L.\nCIF: B36123456\nFACTURA Nº 2026/3009\nFecha: 18/11/2026\nManual técnico impreso contabilidad\nBase Imponible: 50,00\nIVA 4%: 2,00\nTotal Factura: 52,00",
            "es_4.pdf", True, False,
        ),
        (
            "4. Reparación furgoneta 200 € (bajo umbral)",
            "TALLERES MECANICOS VIGO, S.L.\nCIF: B36551122\nFACTURA Nº 2026/4102\nFecha: 19/11/2026\nReparación de furgoneta comercial (cambio filtros y frenos)\nBase Imponible: 200,00\nIVA 21%: 42,00\nTotal Factura: 242,00",
            "reparacion_furgoneta_200.pdf", True, False,
        ),
        (
            "5. Normal con 'abono mediante transferencia'",
            "PAPELERIA OFICINA NORTE, S.L.\nCIF: B15443322\nFACTURA Nº 2026/4150\nFecha: 20/11/2026\nSuministro papel y tóner oficina\nForma de pago: abono mediante transferencia bancaria a 30 días\nBase Imponible: 150,00\nIVA 21%: 31,50\nTotal Factura: 181,50",
            "abono_transferencia.pdf", True, False,
        ),
        (
            "6. Google Workspace (Irlanda UE / Reverse Charge)",
            "Google Ireland Limited\nGordon House, Barrow Street, Dublin 4, Ireland\nVAT ID: IE6388047V\nInvoice number: 5123456789\nFecha: 01/11/2026\nCliente:\nFelix Rodriguez Carracedo\nNIF: 53182398G\nGoogle Workspace Business Standard\nServices subject to reverse charge - VAT 0%\nSubtotal: 13,80\nVAT (0%): 0,00\nTotal: 13,80",
            "google_workspace_ie.pdf", False, False,
        ),
        (
            "7. Operación intracomunitaria (Alemania DE)",
            "HETZNER ONLINE GMBH\nIndustriestr. 25, 91710 Gunzenhausen, Germany\nVAT ID: DE812871812\nFactura Nº 08900123456\nFecha: 08/11/2026\nOperación intracomunitaria - Servidor dedicado\nBase Imponible: 64,90\nIVA 0%: 0,00\nTotal: 64,90",
            "hetzner_de.pdf", False, False,
        ),
        (
            "8. Proveedor no UE (EE. UU., sin IVA)",
            "OpenAI, L.L.C.\n3180 18th St, San Francisco, CA 94110, United States\nEIN: 94-3456789\nFactura Nº US-2026-991\nFecha: 05/11/2026\nAPI Subscription Credits\nSubtotal: 45,00\nTotal: 45,00",
            "openai_usa.pdf", False, False,
        ),
        (
            "9. Inversión del sujeto pasivo nacional (ISP)",
            "CONSTRUCCIONES GALICIA REFORMAS, S.L.\nCIF: B36987654\nFACTURA Nº 2026/088\nFecha: 20/11/2026\nEjecución de obra con inversión del sujeto pasivo (ISP)\nBase Imponible: 1.200,00\nIVA 0%: 0,00\nTotal Factura: 1.200,00",
            "isp_nacional.pdf", False, False,
        ),
        (
            "10. Nacional IVA 0 % / Exenta (Seguro)",
            "SEGUROS IBERIA ASISTENCIA, S.A.\nCIF: A28000011\nFactura Nº SEG-2026-7245\nFecha: 1 Marzo 2026\nPrima total seguro responsabilidad civil profesional (operación exenta de IVA)\nTotal: 185,50",
            "seguro_exento.pdf", False, False,
        ),
        (
            "11. Importación / DUA nacional (B36445566, 21%, 420 €)",
            "TRANSITARIOS PUERTO VIGO, S.L.\nCIF: B36445566\nFACTURA Nº DUA-2026-441\nFecha: 22/11/2026\nDespacho aduanero de importación DUA 26ES003611001234\nBase Imponible: 420,00\nIVA 21%: 88,20\nTotal Factura: 508,20",
            "importacion_dua.pdf", False, False,
        ),
        (
            "12a. Bien de inversión >= 3.005,06 € (con palabra clave)",
            "MAQUINARIA INDUSTRIAL NOROESTE, S.L.\nCIF: B15223344\nFACTURA Nº 2026/771\nFecha: 25/11/2026\nCompra de maquinaria industrial para taller (bien de inversión)\nBase Imponible: 3.200,00\nIVA 21%: 672,00\nTotal Factura: 3.872,00",
            "bien_inversion_kw.pdf", False, False,
        ),
        (
            "12b. Bien de inversión >= 3.005,06 € (sin palabra clave)",
            "INFORMATICA EMPRESAS PRO, S.L.\nCIF: B87654321\nFACTURA Nº 2026/772\nFecha: 26/11/2026\nServidor rack alta disponibilidad para oficina\nBase Imponible: 3.500,00\nIVA 21%: 735,00\nTotal Factura: 4.235,00",
            "bien_inversion_umbral.pdf", False, False,
        ),
        (
            "13a. Abono / rectificativa negativo (-100 €, IVA -21 €)",
            "SUMINISTROS TECNOLOGICOS SUR, S.L.\nCIF: B28112233\nFACTURA RECTIFICATIVA Nº R-2026/019\nFecha: 27/11/2026\nDevolución material defectuoso\nBase Imponible: -100,00\nIVA 21%: -21,00\nTotal Factura: -121,00",
            "abono_negativo.pdf", False, True,
        ),
        (
            "13b. Rectificativa sin signo menos (texto FACTURA RECTIFICATIVA)",
            "DISTRIBUIDORA ELECTRICA CENTRO, S.L.\nCIF: B28998877\nFACTURA RECTIFICATIVA Nº R-2026/055\nFecha: 28/11/2026\nRectificación por error en facturación anterior\nBase Imponible: 80,00\nIVA 21%: 16,80\nTotal Factura: 96,80",
            "rectificativa_sin_menos.pdf", False, True,
        ),
        (
            "14. Factura multi-IVA (21 % y 10 % a la vez)",
            "SUPERMERCADO MAYORISTA ESPANA, S.L.\nCIF: B81112233\nFACTURA Nº 2026/4410\nFecha: 28/11/2026\nBase 21%: 100,00  IVA 21%: 21,00\nBase 10%: 200,00  IVA 10%: 20,00\nTotal Factura: 341,00",
            "multi_iva_21_10.pdf", False, False,
        ),
        (
            "15a. Dudosa (NIF en REVISAR)",
            "PROVEEDOR SIN IDENTIFICACION, S.L.\nFACTURA Nº 2026/888\nFecha: 27/11/2026\nServicios de consultoría\nBase Imponible: 300,00\nIVA 21%: 63,00\nTotal Factura: 363,00",
            "dudosa_sin_nif.pdf", False, False,
        ),
        (
            "15b. Dudosa (descuadre aritmético 100+21 != 150)",
            {
                "fecha": "2026-11-28",
                "num_factura": "ERR-2026-09",
                "nif": "B81234567",
                "proveedor": "PAPELERIA CENTRO, S.L.",
                "concepto": "Material de oficina",
                "base_imponible": 100.00,
                "tipo_iva": 21,
                "cuota_iva": 21.00,
                "tipo_irpf": 0,
                "cuota_irpf": 0.00,
                "total": 150.00,
                "huella_sha256": "abc123def456",
            },
            "descuadre.pdf", False, False,
        ),
        (
            "15c. Dudosa (PDF escaneado sin texto)",
            {
                "fecha": "REVISAR",
                "num_factura": "REVISAR",
                "nif": "REVISAR",
                "proveedor": "REVISAR",
                "concepto": "Otros servicios (Cta. 629 · orientativa)",
                "base_imponible": 0.0,
                "tipo_iva": 0,
                "cuota_iva": 0.0,
                "tipo_irpf": 0,
                "cuota_irpf": 0.0,
                "total": 0.0,
                "no_text_detected": True,
                "motivo_lectura": "PDF sin texto (posible escaneo o foto)",
                "huella_sha256": "scan00000000",
            },
            "escaneo.pdf", False, False,
        ),
    ]


def run_all_tests():
    # Limpiar estado de rate-limit/cache para ejecución limpia
    vf_app.AUTH_RATE_LIMIT.clear()
    vf_app.EXTRACTED_SIGNALS_CACHE.clear()

    server = ThreadingHTTPServer(("127.0.0.1", 0), vf_app.VeriFastHandler)
    port = server.server_address[1]
    base_url = f"http://127.0.0.1:{port}"
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))

    exp_iso = (datetime.now(timezone.utc) + timedelta(days=30)).isoformat()
    pro_token = vf_app.sign_session_token("test_pro_v533", "49", exp_iso, None)
    pro_headers = {"Cookie": f"vf_session={pro_token}", "X-Forwarded-For": "10.99.0.1"}

    try:
        # === 0. /api/health == v5.3.5 ===
        st_h, h_data = _http_json(opener, f"{base_url}/api/health", method="GET")
        assert st_h == 200 and "v5.3.5" in h_data.get("service", ""), f"Health inesperado: {h_data}"
        print(f"[OK] /api/health -> {h_data['service']}")

        # === 1. EXTRACCIÓN REAL VÍA /api/extract-pdf + VERIFICACIÓN INDIVIDUAL ===
        print("\n=== VERIFICACIÓN INDIVIDUAL DE LOS 19 CASOS ===")
        raw_cases = build_raw_cases()
        extracted_batch = []
        for label, src, fname, exp_inc, exp_abono in raw_cases:
            if isinstance(src, str):
                st, data = _http_json(
                    opener,
                    f"{base_url}/api/extract-pdf",
                    {"filename": fname, "raw_text": src, "is_demo": False},
                    headers=pro_headers,
                )
                assert st == 200 and data["ok"], f"Falló extract-pdf para {label}: {st} {data}"
                inv = data["invoice"]
            else:
                inv = dict(src)
                vf_app.apply_classification_to_invoice(inv)

            assert inv["incluida_303"] is exp_inc, (
                f"FALLO en {label}: esperada incluida_303={exp_inc}, obtenida {inv['incluida_303']} "
                f"(motivo={inv['motivo_fiscal']}, nif={inv.get('nif')}, iva={inv.get('tipo_iva')}, base={inv.get('base_imponible')})"
            )
            assert bool(inv.get("es_abono")) is exp_abono, (
                f"FALLO es_abono en {label}: esperado {exp_abono}, obtenido {inv.get('es_abono')} ({inv['motivo_fiscal']})"
            )
            expected_status = STATUS_INCLUDED if exp_inc else STATUS_REVIEW
            assert inv["clasificacion_303"] == expected_status
            extracted_batch.append((label, inv, exp_inc, exp_abono))
            iva_fmt = f"{inv['tipo_iva']:>5s}" if isinstance(inv['tipo_iva'], str) else f"{inv['tipo_iva']:4d}%"
            print(
                f"[OK] {label:58s} | Base={inv['base_imponible']:8.2f} | IVA={iva_fmt} ({inv['cuota_iva']:7.2f}) | "
                f"{inv['clasificacion_303']:18s} | Abono={'SÍ' if inv['es_abono'] else 'No':2s} | {inv['motivo_fiscal']}"
            )

        # Comprobación específica: abono negativo extrae exactamente -100, -21, -121
        inv_abono_neg = [inv for lbl, inv, _, _ in extracted_batch if lbl.startswith("13a.")][0]
        assert inv_abono_neg["base_imponible"] == -100.00
        assert inv_abono_neg["cuota_iva"] == -21.00
        assert inv_abono_neg["total"] == -121.00

        # Comprobación específica: multi-IVA muestra 'Mixto', no inventa tipo único ni entra en 28/29
        inv_multi = [inv for lbl, inv, _, _ in extracted_batch if lbl.startswith("14.")][0]
        assert inv_multi["incluida_303"] is False
        assert inv_multi["tipo_iva"] == "Mixto" and inv_multi["es_iva_mixto"] is True
        assert "Varios tipos de IVA" in inv_multi["motivo_fiscal"]

        # === 2. PERSISTENCIA EN FLUJO REAL COMPLETO + ANTI-MANIPULACIÓN ===
        print("\n=== FLUJO REAL END-TO-END (extract-pdf -> editar celda -> classify-invoices -> export-aeat) ===")
        idx_google = next(i for i, (lbl, _, _, _) in enumerate(extracted_batch) if lbl.startswith("6."))
        idx_dua = next(i for i, (lbl, _, _, _) in enumerate(extracted_batch) if lbl.startswith("11."))
        idx_bi_kw = next(i for i, (lbl, _, _, _) in enumerate(extracted_batch) if lbl.startswith("12a."))
        idx_bi_thr = next(i for i, (lbl, _, _, _) in enumerate(extracted_batch) if lbl.startswith("12b."))

        # Simular exactamente el payload real que mantiene index.html al editar una celda (fecha / num_factura / proveedor)
        e2e_invoices = [dict(inv) for _, inv, _, _ in extracted_batch]
        e2e_invoices[idx_google]["fecha"] = "2026-11-02"
        e2e_invoices[idx_dua]["num_factura"] = "DUA-2026-441-EDIT"
        e2e_invoices[idx_bi_kw]["num_factura"] = "2026/771-EDIT"
        e2e_invoices[idx_bi_thr]["fecha"] = "2026-11-29"

        st_cls, cls_data = _http_json(
            opener,
            f"{base_url}/api/classify-invoices",
            {"invoices": e2e_invoices},
            headers=pro_headers,
        )
        assert st_cls == 200 and cls_data["ok"]
        reclassified = cls_data["invoices"]
        api_summary = cls_data["summary"]

        for check_idx, name in [
            (idx_google, "Google Workspace"),
            (idx_dua, "DUA nacional B36445566"),
            (idx_bi_kw, "Bien inversión >= 3.005,06 (con kw)"),
            (idx_bi_thr, "Bien inversión >= 3.005,06 (sin kw)"),
        ]:
            assert reclassified[check_idx]["incluida_303"] is False, f"{name} se escapó tras editar celda!"
            assert reclassified[check_idx]["clasificacion_303"] == STATUS_REVIEW
            print(f"  [OK] Persistencia tras edición -> {name}: {reclassified[check_idx]['clasificacion_303']} ({reclassified[check_idx]['motivo_fiscal']})")

        # Prueba anti-manipulación: el cliente intenta borrar fiscal_signals, fiscal_token y forzar incluida_303=True
        tampered_dua = dict(e2e_invoices[idx_dua])
        tampered_dua["fiscal_signals"] = []
        tampered_dua["fiscal_token"] = "token_falso_manipulado"
        tampered_dua["concepto"] = "Otros servicios (Cta. 629 · orientativa)"
        tampered_dua["incluida_303"] = True
        tampered_dua["clasificacion_303"] = STATUS_INCLUDED

        tampered_google = dict(e2e_invoices[idx_google])
        tampered_google["fiscal_signals"] = []
        tampered_google["fiscal_token"] = ""
        tampered_google["incluida_303"] = True
        tampered_google["clasificacion_303"] = STATUS_INCLUDED

        st_tamp, tamp_data = _http_json(
            opener,
            f"{base_url}/api/classify-invoices",
            {"invoices": [tampered_dua, tampered_google]},
            headers=pro_headers,
        )
        assert st_tamp == 200 and tamp_data["ok"]
        assert tamp_data["invoices"][0]["incluida_303"] is False, "El cliente pudo saltarse DUA manipulando el payload!"
        assert "Importación / DUA" in tamp_data["invoices"][0]["motivo_fiscal"]
        assert tamp_data["invoices"][1]["incluida_303"] is False, "El cliente pudo saltarse Google Workspace manipulando el payload!"
        assert tamp_data["summary"]["base_28"] == 0.0 and tamp_data["summary"]["iva_29"] == 0.0
        print("  [OK] Anti-manipulación: borrar fiscal_signals/fiscal_token y forzar incluida_303=True NO salta las reglas")

        # === 3. EXPORTAR EXCEL DEL LOTE MIXTO Y VALIDAR CON OPENPYXL ===
        # Esperado en 28/29: SOLO casos 1 (100/21), 2 (200/20), 3 (50/2), 4 (200/42), 5 (150/31.50)
        # Base 28 = 700.00 €, IVA 29 = 116.50 € (5 incluidas, 14 excluidas)
        # Abonos en VALOR ABSOLUTO (sin neteo): |-100.00| + |80.00| = 180.00 €; |-21.00| + |16.80| = 37.80 € (1 sin signo negativo)
        expected_base_28 = 700.00
        expected_iva_29 = 116.50
        expected_inc = 5
        expected_exc = len(reclassified) - expected_inc
        expected_abonos_cnt = 2
        expected_abonos_base_abs = 180.00  # |-100.00| + |80.00|
        expected_abonos_iva_abs = 37.80    # |-21.00| + |16.80|
        expected_abonos_pos_cnt = 1

        assert api_summary["base_28"] == expected_base_28, f"API base_28={api_summary['base_28']}"
        assert api_summary["iva_29"] == expected_iva_29, f"API iva_29={api_summary['iva_29']}"
        assert api_summary["included_count"] == expected_inc
        assert api_summary["excluded_count"] == expected_exc
        assert api_summary["abonos_count"] == expected_abonos_cnt
        assert api_summary["abonos_positive_count"] == expected_abonos_pos_cnt
        assert api_summary["abonos_base"] == expected_abonos_base_abs, f"Esperado abs 180.00, obtenido {api_summary['abonos_base']}"
        assert api_summary["abonos_iva"] == expected_abonos_iva_abs, f"Esperado abs 37.80, obtenido {api_summary['abonos_iva']}"
        assert api_summary["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT

        st_exp, exp_data = _http_json(
            opener,
            f"{base_url}/api/export-aeat",
            {"invoices": reclassified, "is_demo_batch": False},
            headers=pro_headers,
        )
        assert st_exp == 200 and exp_data["ok"]
        assert exp_data["summary"]["base_28"] == expected_base_28
        assert exp_data["summary"]["iva_29"] == expected_iva_29
        assert exp_data["summary"]["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT

        xlsx_bytes = base64.b64decode(exp_data["xlsx_base64"])
        wb_f = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
        wb_v = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

        assert wb_f.sheetnames == [
            "1. Libro Registro AEAT",
            "2. Resumen Mod 303 y 130",
            "3. REVISAR fiscalidad",
        ]
        ws1_f, ws1_v = wb_f["1. Libro Registro AEAT"], wb_v["1. Libro Registro AEAT"]
        ws2_f, ws2_v = wb_f["2. Resumen Mod 303 y 130"], wb_v["2. Resumen Mod 303 y 130"]
        ws3_v = wb_v["3. REVISAR fiscalidad"]

        # Verificar columnas exactas en Hoja 1 (H, J, N, O)
        assert ws1_v["H4"].value == "Base Imponible (€)"
        assert ws1_v["J4"].value == "Cuota IVA (€)"
        assert ws1_v["N4"].value == "Clasificación 303"
        assert ws1_v["O4"].value == "Motivo fiscal"

        # Verificar DataValidation desplegable en columna N
        dvs = list(ws1_f.data_validations.dataValidation)
        assert len(dvs) == 1, f"Se esperaba 1 DataValidation en Hoja 1, hay {len(dvs)}"
        end_row = 4 + len(reclassified)
        assert str(dvs[0].sqref) == f"N5:N{end_row}", f"sqref inesperado: {dvs[0].sqref}"
        assert dvs[0].type == "list"
        assert dvs[0].formula1 == f'"{STATUS_INCLUDED},{STATUS_REVIEW}"', f"formula1={dvs[0].formula1}"
        print(f"  [OK] Excel DataValidation en {dvs[0].sqref}: {dvs[0].formula1}")

        # Verificar fórmulas dinámicas en inglés en Hoja 2 (sin TEXT())
        s1_rng = f"'1. Libro Registro AEAT'"
        assert ws2_f["D9"].value == f'=SUMIFS({s1_rng}!$H$5:$H${end_row},{s1_rng}!$N$5:$N${end_row},"Incluida 28/29")'
        assert ws2_f["E9"].value == f'=SUMIFS({s1_rng}!$J$5:$J${end_row},{s1_rng}!$N$5:$N${end_row},"Incluida 28/29")'
        assert ws2_f["C9"].value == f'=COUNTIFS({s1_rng}!$N$5:$N${end_row},"Incluida 28/29")'
        assert ws2_f["B10"].value == (
            f'=IF(COUNTIFS({s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*{CREDIT_NOTE_REASON_TAG}*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*")>0,'
            f'"{CREDIT_NOTE_WARNING_TEXT}",'
            f'IF(COUNTIFS({s1_rng}!$O$5:$O${end_row},"*Emparejado neto 0*")=2,"1 abono emparejado con su factura (neto 0,00 €)",'
            f'IF(COUNTIFS({s1_rng}!$O$5:$O${end_row},"*Emparejado neto 0*")>2,"Abonos emparejados con sus facturas (neto 0,00 €)",'
            f'"Sin abonos ni rectificativas excluidos")))'
        )
        assert ws2_f["C10"].value == f'=COUNTIFS({s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*{CREDIT_NOTE_REASON_TAG}*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*")'
        assert ws2_f["D10"].value == (
            f'=-SUMIFS({s1_rng}!$H$5:$H${end_row},{s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*{CREDIT_NOTE_REASON_TAG}*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*",{s1_rng}!$H$5:$H${end_row},"<0")'
            f'+SUMIFS({s1_rng}!$H$5:$H${end_row},{s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*{CREDIT_NOTE_REASON_TAG}*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*",{s1_rng}!$H$5:$H${end_row},">=0")'
        )
        assert ws2_f["E10"].value == (
            f'=-SUMIFS({s1_rng}!$J$5:$J${end_row},{s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*{CREDIT_NOTE_REASON_TAG}*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*",{s1_rng}!$J$5:$J${end_row},"<0")'
            f'+SUMIFS({s1_rng}!$J$5:$J${end_row},{s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*{CREDIT_NOTE_REASON_TAG}*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*",{s1_rng}!$J$5:$J${end_row},">=0")'
        )
        assert ws2_f["C11"].value == f'=COUNTIFS({s1_rng}!$N$5:$N${end_row},"REVISAR fiscalidad",{s1_rng}!$O$5:$O${end_row},"*sin signo negativo*",{s1_rng}!$O$5:$O${end_row},"<>*Emparejado neto 0*")'

        # Verificar cero uso de TEXT( en Hoja 2 y cero citas de ley / BOE en Excel e index.html
        import re
        with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
            s2_raw = zf.read("xl/worksheets/sheet2.xml").decode("utf-8")
            all_xlsx_xml = "".join(zf.read(n).decode("utf-8", errors="ignore") for n in zf.namelist())
        assert "TEXT(" not in s2_raw, "Hoja 2 no debe usar TEXT() dependiente de idioma"
        law_re = re.compile(r"\b(?:ART\.\s*\d+|RIVA|BOE)\b", re.IGNORECASE)
        assert not law_re.search(all_xlsx_xml), f"Cita legal prohibida en Excel: {law_re.search(all_xlsx_xml).group(0)}"
        index_html = open(os.path.join(os.path.dirname(__file__), "index.html"), encoding="utf-8").read()
        assert not law_re.search(index_html), f"Cita legal prohibida en index.html: {law_re.search(index_html).group(0)}"
        assert CREDIT_NOTE_WARNING_TEXT in index_html

        # Verificar valores cacheados vs evaluación independiente sobre Hoja 1 (excluidas seguras + abonos en valor absoluto)
        c_inc, ev_b28, ev_i29 = _eval_sheet1_sumifs_openpyxl(ws1_v, end_row, STATUS_INCLUDED)
        c_exc = 0
        ev_exb = 0.0
        ev_exi = 0.0
        c_ab = 0
        ev_abb_abs = 0.0
        ev_abi_abs = 0.0
        c_uns = 0
        for r in range(5, end_row + 1):
            st_r = ws1_v[f"N{r}"].value
            mot_r = str(ws1_v[f"O{r}"].value or "")
            h_v = float(ws1_v[f"H{r}"].value or 0.0)
            j_v = float(ws1_v[f"J{r}"].value or 0.0)
            if st_r == STATUS_REVIEW:
                c_exc += 1
                is_p0 = "emparejado neto 0" in mot_r.lower()
                is_u = ("sin signo negativo" in mot_r.lower()) and (not is_p0)
                if not is_p0 and not (is_u and h_v > 0):
                    ev_exb += h_v
                if not is_p0 and not (is_u and j_v > 0):
                    ev_exi += j_v
                if (CREDIT_NOTE_REASON_TAG.lower() in mot_r.lower()) and (not is_p0):
                    c_ab += 1
                    ev_abb_abs += abs(h_v)
                    ev_abi_abs += abs(j_v)
                    if is_u:
                        c_uns += 1
        ev_exb = round(ev_exb, 2)
        ev_exi = round(ev_exi, 2)
        ev_abb_abs = round(ev_abb_abs, 2)
        ev_abi_abs = round(ev_abi_abs, 2)

        assert ws2_v["C9"].value == c_inc == expected_inc
        assert ws2_v["D9"].value == ev_b28 == expected_base_28 == api_summary["base_28"]
        assert ws2_v["E9"].value == ev_i29 == expected_iva_29 == api_summary["iva_29"]
        assert ws2_v["C8"].value == c_exc == expected_exc
        assert ws2_v["D8"].value == ev_exb == api_summary["excluded_base"]
        assert ws2_v["E8"].value == ev_exi == api_summary["excluded_iva"]
        assert ws2_v["B10"].value == CREDIT_NOTE_WARNING_TEXT
        assert ws2_v["C10"].value == c_ab == expected_abonos_cnt
        assert ws2_v["D10"].value == ev_abb_abs == expected_abonos_base_abs
        assert ws2_v["E10"].value == ev_abi_abs == expected_abonos_iva_abs
        assert ws2_v["C11"].value == c_uns == expected_abonos_pos_cnt

        # Verificar nota en Hoja 3 sobre estado al exportar y recálculo de Hoja 2
        s3_note = str(ws3_v["A2"].value or "")
        assert "estado al exportar" in s3_note.lower()
        assert "columna n" in s3_note.lower() and "hoja 2" in s3_note.lower()
        assert ws3_v.max_row == 4 + expected_exc + 1  # cabeceras + 14 excluidas + fila total

        # Verificar también un lote SOLO con 1 factura válida (100 €) + 1 abono negativo (-100 € / -21 €)
        only_neg_batch = [dict(reclassified[0]), dict(inv_abono_neg)]
        neg_xlsx = build_aeat_xlsx(only_neg_batch)
        wb_neg = openpyxl.load_workbook(io.BytesIO(neg_xlsx), data_only=True)
        ws2_neg = wb_neg["2. Resumen Mod 303 y 130"]
        assert ws2_neg["D9"].value == 100.00 and ws2_neg["E9"].value == 21.00
        assert ws2_neg["B10"].value == CREDIT_NOTE_WARNING_TEXT
        assert ws2_neg["C10"].value == 1
        assert ws2_neg["D10"].value == 100.00 and ws2_neg["E10"].value == 21.00
        assert ws2_neg["C11"].value == 0
        print("  [OK] Lote aislado (1 nacional +100 € + 1 abono -100 €): Casilla 28=100,00 € | Aviso activo | |Base abonos|=100,00 € | |IVA abonos|=21,00 €")

        # Verificar también que un cuadro resumen con 10%/4% a 0,00 € NO genera falso multi-IVA
        inv_zero_summary = vf_app.heuristic_parse_spanish_invoice(
            "SUMINISTROS OFICINA IBERIA, S.L.\n"
            "CIF: B84112233\n"
            "FACTURA Nº 2026/6010\n"
            "Fecha: 20/11/2026\n"
            "Cuadro resumen IVA:\n"
            "IVA 21%   100,00   21,00\n"
            "IVA 10%     0,00    0,00\n"
            "IVA  4%     0,00    0,00\n"
            "Total Factura: 121,00",
            "resumen_iva_ceros.pdf",
        )
        assert inv_zero_summary["incluida_303"] is True, f"Falso positivo multi-IVA con filas 0,00: {inv_zero_summary}"
        assert inv_zero_summary["tipo_iva"] == 21

        # Verificar que un descuento total negativo o IRPF negativo NO dispara falso abono
        inv_desc_irpf_neg = vf_app.heuristic_parse_spanish_invoice(
            "Carlos Martín López (Asesor Fiscal)\n"
            "NIF: 53124890H\n"
            "FACTURA Nº 2026/6020\n"
            "Fecha: 21/11/2026\n"
            "Honorarios asesoría mensual: 500,00\n"
            "Descuento total: -50,00\n"
            "Base Imponible: 450,00\n"
            "IVA 21%: 94,50\n"
            "Retención IRPF 15%: -67,50\n"
            "IRPF total: -67,50\n"
            "Total Factura: 477,00",
            "descuento_irpf_negativo.pdf",
        )
        assert inv_desc_irpf_neg["incluida_303"] is True, f"Falso abono por descuento/IRPF negativo: {inv_desc_irpf_neg}"
        assert inv_desc_irpf_neg["es_abono"] is False
        assert inv_desc_irpf_neg["total"] == 477.00

        # Verificar ajuste cosmético PDF #09: emisor con NIF UE (LU...) + texto Hong Kong -> solo "Proveedor extranjero (UE)"
        inv_lu_marketplace = vf_app.heuristic_parse_spanish_invoice(
            "Amazon EU S.a.r.L.\n"
            "R.C.S. Luxemburgo: B 101818\n"
            "Número de Registro de IVA: LU26375245\n"
            "Factura Nº 2026-9988\n"
            "Fecha: 22/01/2026\n"
            "Vendedor tercero: SHENZHEN TECH LTD, HONG KONG\n"
            "Base Imponible: 28,63\n"
            "IVA 21%: 6,01\n"
            "Total: 34,64",
            "amazon_lu_hk.pdf",
        )
        assert inv_lu_marketplace["incluida_303"] is False
        assert "Proveedor extranjero (UE)" in inv_lu_marketplace["motivo_fiscal"]
        assert "Proveedor extranjero (no UE)" not in inv_lu_marketplace["motivo_fiscal"]
        print("  [OK] Anti falsos positivos: cuadro IVA 0,00 € -> Incluida 28/29 | Descuento/IRPF negativo -> Incluida 28/29 | Emisor LU + HK -> solo UE")

        # === PRUEBAS NUEVAS SEGUNDA PASADA: IVA21+No sujeto, F+8 dígitos vs CIF real, abono con base negativa y total positivo ===
        # A. Factura mixta IVA21 (sin '%') + línea NO SUJETO + número F+8 cifras
        inv_mixed_iva21 = vf_app.heuristic_parse_spanish_invoice(
            "CONCESIONARIO AUTOMOCION NORTE, S.L.\n"
            "CIF: B91112204\n"
            "Factura venta F26001234\n"
            "Fecha factura febrero 9, 2026\n"
            "IVA21\n7,381.92\n1,550.20\n"
            "NO SUJETO\n55.70\n0.00\n"
            "Total EUR IVA excl.\n7,437.62\n"
            "Importe IVA\n1,550.20\n"
            "Total EUR IVA incl.\n8,987.82\n"
            "No sujeto: Artículo 7 LIVA",
            "mixta_iva21_no_sujeto.pdf",
        )
        assert inv_mixed_iva21["num_factura"] == "F26001234", f"F+8 no extraído: {inv_mixed_iva21['num_factura']}"
        assert inv_mixed_iva21["nif"] == "B91112204"
        assert inv_mixed_iva21["base_imponible"] == 7437.62, f"base={inv_mixed_iva21['base_imponible']}"
        assert inv_mixed_iva21["cuota_iva"] == 1550.20, f"iva={inv_mixed_iva21['cuota_iva']}"
        assert inv_mixed_iva21["total"] == 8987.82, f"total={inv_mixed_iva21['total']}"
        assert inv_mixed_iva21["incluida_303"] is False
        assert inv_mixed_iva21["clasificacion_303"] == STATUS_REVIEW
        assert "Factura mixta" in inv_mixed_iva21["motivo_fiscal"]

        # B. Un CIF real que sí coincide con emisor o cliente NO se cuela como número de factura
        inv_cif_collision = vf_app.heuristic_parse_spanish_invoice(
            "COOPERATIVA AGRARIA GALICIA S.COOP.\n"
            "CIF: F36123456\n"
            "Cliente:\nEMPRESA CLIENTA S.L.\nCIF: B99887766\n"
            "Factura: F36123456\n"
            "Fecha: 10/11/2026\n"
            "Base Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "cif_real_no_factura.pdf",
        )
        assert inv_cif_collision["nif"] == "F36123456"
        assert inv_cif_collision["num_factura"] == "REVISAR", f"CIF emisor se coló como num_factura: {inv_cif_collision['num_factura']}"

        inv_client_cif_collision = vf_app.heuristic_parse_spanish_invoice(
            "PROVEEDOR NORMAL S.L.\n"
            "CIF: B12345678\n"
            "Cliente:\nEMPRESA CLIENTA S.L.\nCIF: B99887766\n"
            "Factura: B99887766\n"
            "Fecha: 10/11/2026\n"
            "Base Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "cif_cliente_no_factura.pdf",
        )
        assert inv_client_cif_collision["num_factura"] == "REVISAR", f"CIF cliente se coló como num_factura: {inv_client_cif_collision['num_factura']}"

        # C. Abono real donde base y cuota IVA son negativos pero el Total perdió el signo menos
        inv_neg_base_pos_tot = vf_app.heuristic_parse_spanish_invoice(
            "SUMINISTROS TECNOLOGICOS SUR, S.L.\n"
            "CIF: B28112233\n"
            "FACTURA Nº R-2026/099\n"
            "Fecha: 28/11/2026\n"
            "Base Imponible: -100,00\n"
            "IVA 21%: -21,00\n"
            "Total Factura: 121,00",
            "abono_base_neg_total_pos.pdf",
        )
        assert inv_neg_base_pos_tot["incluida_303"] is False
        assert inv_neg_base_pos_tot["es_abono"] is True
        assert inv_neg_base_pos_tot["base_imponible"] == -100.00
        assert inv_neg_base_pos_tot["cuota_iva"] == -21.00
        print("  [OK] Segunda pasada: mixta IVA21+No sujeto (7437.62 / 1550.20 / 8987.82, F+8) | CIF emisor/cliente bloqueado | Abono base neg + total pos -> REVISAR")

        # === PRUEBAS OBLIGATORIAS v5.3.5 (7a, 7b, 7c, 7d) ===
        # 7a. Factura mixta -> 'Mixto' en web y Excel, editar sin perder cuota 1.550,20 €, 0 errores #VALUE! en Hoja 2
        assert inv_mixed_iva21["tipo_iva"] == "Mixto" and inv_mixed_iva21["es_iva_mixto"] is True
        edited_mixed = dict(inv_mixed_iva21)
        edited_mixed["proveedor"] = "CONCESIONARIO EDITADO, S.L."
        edited_mixed["fecha"] = "2026-02-10"
        st_em, r_em = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": [edited_mixed]}, headers=pro_headers)
        assert st_em == 200 and r_em["ok"]
        assert r_em["invoices"][0]["tipo_iva"] == "Mixto" and r_em["invoices"][0]["es_iva_mixto"] is True
        assert r_em["invoices"][0]["cuota_iva"] == 1550.20, "Editar factura Mixto borró cuota_iva!"

        # 7b. Proveedor con nombre de cliente pegado en la misma línea (PDF de 2 columnas) -> NO concatena el cliente
        inv_two_col = vf_app.heuristic_parse_spanish_invoice(
            "AUTOSUBASTAS DE VEHICULOS NORTE SL JUAN PEREZ GARCIA\n"
            "CIF: B91112204\n"
            "Factura venta F26005555\n"
            "Fecha: 09/02/2026\n"
            "Base Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "dos_columnas_cliente.pdf",
        )
        assert inv_two_col["proveedor"] == "AUTOSUBASTAS DE VEHICULOS NORTE SL", f"Cliente pegado en proveedor: {inv_two_col['proveedor']}"

        # 7c. Abono con nº propio distinto de "N.º factura corregida: F19560678" (+ abono sin nº propio -> REVISAR)
        inv_abono_own = vf_app.heuristic_parse_spanish_invoice(
            "AUTOSUBASTAS DE VEHICULOS NORTE SL\n"
            "CIF: B91112204\n"
            "Nº factura F19560678:\n"
            "Abono venta NC2600123\n"
            "Fecha abono abril 17, 2026\n"
            "N.º factura corregida\nF19560678\n"
            "Total EUR IVA excl.\n244.00\nImporte IVA\n51.24\nTotal EUR IVA incl.\n295.24\nIVA21",
            "abono_con_num_propio.pdf",
        )
        assert inv_abono_own["num_factura"] == "NC2600123", f"Debía extraer NC2600123, obtuvo {inv_abono_own['num_factura']}"
        assert inv_abono_own["factura_corregida_ref"] == "F19560678"

        inv_abono_no_own = vf_app.heuristic_parse_spanish_invoice(
            "AUTOSUBASTAS DE VEHICULOS NORTE SL\n"
            "CIF: B91112204\n"
            "Nota de abono\n"
            "Fecha abono abril 17, 2026\n"
            "N.º factura corregida: F19560678\n"
            "Base Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "abono_sin_num_propio.pdf",
        )
        assert inv_abono_no_own["num_factura"] == "REVISAR", f"Duplicó factura corregida en silencio: {inv_abono_no_own['num_factura']}"
        assert inv_abono_no_own["factura_corregida_ref"] == "F19560678"

        # 7d. EMPAREJAMIENTO 1-A-1: Factura BCA 7.437,62 + Abono BCA sin signo 7.437,62 + Google 17,76 -> NETO 17,76 € (sin doble resta)
        inv_bca_buy = dict(inv_mixed_iva21)
        inv_bca_buy["fecha"] = "2026-02-09"
        inv_bca_buy["num_factura"] = "F19560678"

        inv_bca_abono_pos_txt = (
            "AUTOSUBASTAS DE VEHICULOS NORTE SL JUAN PEREZ GARCIA\n"
            "CIF: B91112204\n"
            "Nº factura F19560678:\n"
            "Abono venta NC2600999\n"
            "Fecha abono abril 17, 2026\n"
            "N.º factura corregida\nF19560678\n"
            "IVA21\n7,381.92\n1,550.20\nNO SUJETO\n55.70\n0.00\n"
            "Total EUR IVA excl.\n7,437.62\nImporte IVA\n1,550.20\nTotal EUR IVA incl.\n8,987.82\n"
            "No sujeto: Artículo 7 LIVA"
        )
        inv_bca_buy_txt = (
            "AUTOSUBASTAS DE VEHICULOS NORTE SL\n"
            "CIF: B91112204\n"
            "Factura venta F19560678\n"
            "Fecha factura febrero 9, 2026\n"
            "IVA21\n7,381.92\n1,550.20\nNO SUJETO\n55.70\n0.00\n"
            "Total EUR IVA excl.\n7,437.62\nImporte IVA\n1,550.20\nTotal EUR IVA incl.\n8,987.82\n"
            "No sujeto: Artículo 7 LIVA"
        )
        inv_google_1776_txt = (
            "Google Cloud EMEA Limited\nDublin 4, Ireland\nNúmero de IVA: IE3668997OH\n"
            "Número de factura: 5554218341\nFecha de la factura: 30 abr 2026\n"
            "De acuerdo con el artículo 196 de la Directiva del Consejo 2006/112/CEE\n"
            "Subtotal en EUR: 17,76\nI.V.A. (0%): 0,00\nTotal en EUR: 17,76"
        )
        inv_bca_abono_pos = vf_app.heuristic_parse_spanish_invoice(inv_bca_abono_pos_txt, "abono_bca_sin_signo.pdf")
        inv_google_1776 = vf_app.heuristic_parse_spanish_invoice(inv_google_1776_txt, "google_1776.pdf")

        # Escenario 1: Par exacto (Factura + Abono sin signo + Google) -> neto 17,76 € en todas las hojas (sin doble resta)
        crit_batch = [dict(inv_bca_buy), dict(inv_bca_abono_pos), dict(inv_google_1776)]
        crit_sum = summarize_invoices_303(crit_batch)
        assert crit_sum["paired_count"] == 1 and crit_sum["paired_unsigned_count"] == 1
        assert crit_sum["abonos_count"] == 0 and crit_sum["abonos_positive_count"] == 0
        assert crit_sum["abonos_warning"] == ""
        assert crit_sum["base_gastos_130"] == 17.76, f"D12 esperado 17.76, obtenido {crit_sum['base_gastos_130']}"
        assert crit_sum["total_gross_all"] == 17.76
        assert crit_sum["total_iva_all"] == 0.00
        assert "1T 2026 y 2T 2026" in crit_batch[0]["motivo_fiscal"]
        assert "Emparejado neto 0" in crit_batch[0]["motivo_fiscal"] and "Emparejado neto 0" in crit_batch[1]["motivo_fiscal"]

        crit_xlsx = build_aeat_xlsx(crit_batch)
        wb_cf = openpyxl.load_workbook(io.BytesIO(crit_xlsx), data_only=False)
        wb_cv = openpyxl.load_workbook(io.BytesIO(crit_xlsx), data_only=True)
        ws1_cf, ws1_cv = wb_cf["1. Libro Registro AEAT"], wb_cv["1. Libro Registro AEAT"]
        ws2_cf, ws2_cv = wb_cf["2. Resumen Mod 303 y 130"], wb_cv["2. Resumen Mod 303 y 130"]
        ws3_cf, ws3_cv = wb_cf["3. REVISAR fiscalidad"], wb_cv["3. REVISAR fiscalidad"]

        # Importes originales conservados por trazabilidad en filas 5 y 6, 'Mixto' en I5/I6 y G5/G6
        assert ws1_cv["H5"].value == 7437.62 and ws1_cv["H6"].value == 7437.62
        assert ws1_cv["I5"].value == "Mixto" and ws1_cf["J5"].value == 1550.20
        assert ws1_cv["I6"].value == "Mixto" and ws1_cf["J6"].value == 1550.20
        assert ws3_cv["G5"].value == "Mixto" and ws3_cv["G6"].value == "Mixto"
        # Totales netos exactos = 17,76 € (SIN doble resta -7.419,86 €!)
        assert ws1_cv["H8"].value == 17.76 and ws1_cv["J8"].value == 0.00 and ws1_cv["M8"].value == 17.76
        assert ws2_cv["D8"].value == 17.76 and ws2_cv["E8"].value == 0.00
        assert ws2_cv["D9"].value == 0.00 and ws2_cv["E9"].value == 0.00
        assert ws2_cv["C10"].value == 0 and ws2_cv["D10"].value == 0.00 and ws2_cv["E10"].value == 0.00 and ws2_cv["C11"].value == 0
        assert ws2_cv["D11"].value == 0.00 and ws2_cv["E11"].value == 0.00
        assert "<>*Emparejado neto 0*" in ws2_cf["D11"].value and '">0"' in ws2_cf["D11"].value
        assert "<>*Emparejado neto 0*" in ws2_cf["E11"].value and '">0"' in ws2_cf["E11"].value
        assert ws2_cv["B10"].value == "1 abono emparejado con su factura (neto 0,00 €)"
        assert ws2_cv["D12"].value == 17.76
        assert ws2_cv["E12"].value == "1 abono emparejado con su factura (neto 0,00 €)"
        assert "1T 2026" in str(ws2_cv["A13"].value) and "2T 2026" in str(ws2_cv["A13"].value)
        assert ws3_cv["F8"].value == 17.76 and ws3_cv["H8"].value == 0.00 and ws3_cv["I8"].value == 17.76

        # Escenario 2: Google 17,76 € + Abono BCA sin signo SIN factura original -> mantiene aviso v5.3.5
        sc2_batch = [dict(inv_google_1776), dict(inv_bca_abono_pos)]
        sc2_sum = summarize_invoices_303(sc2_batch)
        assert sc2_sum["paired_count"] == 0 and sc2_sum["abonos_count"] == 1 and sc2_sum["abonos_positive_count"] == 1
        assert sc2_sum["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT
        assert sc2_sum["base_gastos_130"] == 17.76

        # Escenario 3: Factura + Abono parcial (500 €) o NIF distinto -> NO empareja, mantiene aviso
        ab_parcial = dict(inv_bca_abono_pos)
        ab_parcial["base_imponible"] = 500.00
        ab_parcial["cuota_iva"] = 105.00
        ab_parcial["total"] = 605.00
        sc3a_sum = summarize_invoices_303([dict(inv_bca_buy), ab_parcial])
        assert sc3a_sum["paired_count"] == 0 and sc3a_sum["abonos_count"] == 1 and sc3a_sum["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT

        ab_otro_nif = dict(inv_bca_abono_pos)
        ab_otro_nif["nif"] = "B12345678"
        sc3b_sum = summarize_invoices_303([dict(inv_bca_buy), ab_otro_nif])
        assert sc3b_sum["paired_count"] == 0 and sc3b_sum["abonos_count"] == 1 and sc3b_sum["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT

        # Escenario 4: 1 Factura + 2 Abonos iguales sin signo -> solo empareja 1-a-1, el 2º queda con aviso activo (D11=7437.62, NO 14875.24)
        sc4_batch = [dict(inv_bca_buy), dict(inv_bca_abono_pos), dict(inv_bca_abono_pos), dict(inv_google_1776)]
        sc4_sum = summarize_invoices_303(sc4_batch)
        assert sc4_sum["paired_count"] == 1 and sc4_sum["abonos_count"] == 1 and sc4_sum["abonos_positive_count"] == 1
        assert sc4_sum["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT
        assert sc4_sum["base_gastos_130"] == 17.76
        assert sc4_batch[1]["emparejada_neto_cero"] is True and sc4_batch[2]["emparejada_neto_cero"] is False
        wb_sc4 = openpyxl.load_workbook(io.BytesIO(build_aeat_xlsx(sc4_batch)), data_only=True)
        ws2_sc4 = wb_sc4["2. Resumen Mod 303 y 130"]
        assert ws2_sc4["C11"].value == 1 and ws2_sc4["D11"].value == 7437.62 and ws2_sc4["E11"].value == 1550.20

        # Escenario 4b: Factura nacional 'Incluida 28/29' (100 € / 21 €) emparejada con abono sin signo (100 € / 21 €) -> D5:E7 y D9:E9 = 0,00 €
        nat_orig = vf_app.heuristic_parse_spanish_invoice(
            "PROVEEDOR NACIONAL TEST, S.L.\nCIF: B81234567\nFACTURA Nº NAT-2026-01\nFecha: 10/11/2026\n"
            "Servicios de soporte\nBase Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "nat_orig.pdf",
        )
        assert nat_orig["incluida_303"] is True
        nat_abono = vf_app.heuristic_parse_spanish_invoice(
            "PROVEEDOR NACIONAL TEST, S.L.\nCIF: B81234567\nFACTURA RECTIFICATIVA Nº R-NAT-01\n"
            "N.º factura corregida: NAT-2026-01\nFecha: 15/11/2026\n"
            "Anulación servicio\nBase Imponible: 100,00\nIVA 21%: 21,00\nTotal Factura: 121,00",
            "nat_abono.pdf",
        )
        nat_pair_batch = [nat_orig, nat_abono]
        nat_pair_sum = summarize_invoices_303(nat_pair_batch)
        assert nat_pair_sum["paired_count"] == 1
        assert nat_pair_sum["base_28"] == 0.00 and nat_pair_sum["iva_29"] == 0.00
        assert nat_pair_sum["base_gastos_130"] == 0.00 and nat_pair_sum["total_gross_all"] == 0.00
        assert nat_orig["incluida_303"] is False and nat_orig["clasificacion_303"] == STATUS_REVIEW
        wb_np = openpyxl.load_workbook(io.BytesIO(build_aeat_xlsx(nat_pair_batch)), data_only=True)
        ws2_np = wb_np["2. Resumen Mod 303 y 130"]
        assert ws2_np["D5"].value == 0.00 and ws2_np["E5"].value == 0.00
        assert ws2_np["D9"].value == 0.00 and ws2_np["E9"].value == 0.00
        assert ws2_np["D12"].value == 0.00 and ws2_np["D11"].value == 0.00 and ws2_np["E11"].value == 0.00

        # Escenario 5: Factura + Abono YA en negativo (-7.437,62 €) + Google -> 17,76 € sin doble resta
        inv_bca_abono_neg = dict(inv_bca_abono_pos)
        inv_bca_abono_neg["base_imponible"] = -7437.62
        inv_bca_abono_neg["cuota_iva"] = -1550.20
        inv_bca_abono_neg["total"] = -8987.82
        neg_crit_batch = [dict(inv_bca_buy), inv_bca_abono_neg, dict(inv_google_1776)]
        neg_crit_sum = summarize_invoices_303(neg_crit_batch)
        assert neg_crit_sum["paired_count"] == 1 and neg_crit_sum["paired_negative_count"] == 1
        assert neg_crit_sum["base_gastos_130"] == 17.76 and neg_crit_sum["total_gross_all"] == 17.76
        wb_nc = openpyxl.load_workbook(io.BytesIO(build_aeat_xlsx(neg_crit_batch)), data_only=True)
        assert wb_nc["1. Libro Registro AEAT"]["H8"].value == 17.76
        assert wb_nc["1. Libro Registro AEAT"]["M8"].value == 17.76
        assert wb_nc["2. Resumen Mod 303 y 130"]["D8"].value == 17.76
        assert wb_nc["2. Resumen Mod 303 y 130"]["D12"].value == 17.76
        assert wb_nc["3. REVISAR fiscalidad"]["F8"].value == 17.76

        # Escenario 6 (HTTP /api/extract-pdf -> /api/classify-invoices): persistencia HMAC de factura_corregida_ref y ruptura al editar
        _, ex_buy = _http_json(opener, f"{base_url}/api/extract-pdf", {"filename": "buy.pdf", "raw_text": inv_bca_buy_txt, "is_demo": False}, headers=pro_headers)
        _, ex_ab = _http_json(opener, f"{base_url}/api/extract-pdf", {"filename": "ab.pdf", "raw_text": inv_bca_abono_pos_txt, "is_demo": False}, headers=pro_headers)
        _, ex_gg = _http_json(opener, f"{base_url}/api/extract-pdf", {"filename": "gg.pdf", "raw_text": inv_google_1776_txt, "is_demo": False}, headers=pro_headers)
        st_p1, res_p1 = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": [ex_buy["invoice"], ex_ab["invoice"], ex_gg["invoice"]]}, headers=pro_headers)
        assert st_p1 == 200 and res_p1["summary"]["paired_count"] == 1 and res_p1["summary"]["base_gastos_130"] == 17.76

        # Editar importe del abono -> rompe el emparejamiento automáticamente
        ab_edited = dict(ex_ab["invoice"])
        ab_edited["base_imponible"] = 5000.00
        ab_edited["total"] = 6550.20
        st_p2, res_p2 = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": [ex_buy["invoice"], ab_edited, ex_gg["invoice"]]}, headers=pro_headers)
        assert st_p2 == 200 and res_p2["summary"]["paired_count"] == 0 and res_p2["summary"]["abonos_count"] == 1 and res_p2["summary"]["abonos_warning"] == CREDIT_NOTE_WARNING_TEXT

        # Editar NIF del abono -> rompe el emparejamiento automáticamente
        ab_edited_nif = dict(ex_ab["invoice"])
        ab_edited_nif["nif"] = "B99999999"
        st_p3, res_p3 = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": [ex_buy["invoice"], ab_edited_nif, ex_gg["invoice"]]}, headers=pro_headers)
        assert st_p3 == 200 and res_p3["summary"]["paired_count"] == 0 and res_p3["summary"]["abonos_count"] == 1

        print("  [OK] Emparejamiento 1-a-1: los 6 escenarios verificados (neto 17,76 €, sin doble resta, ruptura al editar NIF/importe)")

        # === 4. LÍMITES Y SEGURIDAD DE POST /api/classify-invoices ===
        print("\n=== LÍMITES Y SEGURIDAD DE POST /api/classify-invoices ===")
        free_headers = {"X-Forwarded-For": "10.99.0.20"}
        # a) Usuario sin sesión con > 3 filas -> 403
        st_f4, d_f4 = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": reclassified[:4]}, headers=free_headers)
        assert st_f4 == 403 and d_f4.get("limit_reached") is True, f"Esperado 403, obtenido {st_f4} {d_f4}"
        print("  [OK] Sin sesión > 3 filas -> HTTP 403 (limit_reached=True)")

        # b) Usuario sin sesión con <= 3 filas -> 200 (y NO desbloquea export > 3)
        st_f3, d_f3 = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": reclassified[:3]}, headers=free_headers)
        assert st_f3 == 200 and d_f3["ok"]
        st_exp_free4, _ = _http_json(opener, f"{base_url}/api/export-aeat", {"invoices": reclassified[:4]}, headers=free_headers)
        assert st_exp_free4 == 403
        print("  [OK] Sin sesión <= 3 filas -> HTTP 200, y /api/export-aeat > 3 sigue bloqueado (HTTP 403)")

        # c) Usuario Pro con > 60 filas -> 400
        big_batch = [dict(reclassified[0]) for _ in range(61)]
        st_p61, _ = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": big_batch}, headers=pro_headers)
        assert st_p61 == 400, f"Esperado 400 para >60 filas, obtenido {st_p61}"
        print("  [OK] Con sesión Pro > 60 filas -> HTTP 400 (protección RAM)")

        # d) Payload > 256 KB -> 413
        huge_payload = {"invoices": [{"proveedor": "X" * (270 * 1024)}]}
        st_413, _ = _http_json(opener, f"{base_url}/api/classify-invoices", huge_payload, headers=pro_headers)
        assert st_413 == 413, f"Esperado 413 para payload > 256 KB, obtenido {st_413}"
        print("  [OK] Payload > 256 KB -> HTTP 413 Payload Too Large")

        # e) Rate limit > 60 req/60s -> 429
        rl_headers = {"X-Forwarded-For": "10.99.0.77"}
        got_429 = False
        for _ in range(65):
            st_rl, _ = _http_json(opener, f"{base_url}/api/classify-invoices", {"invoices": []}, headers=rl_headers)
            if st_rl == 429:
                got_429 = True
                break
        assert got_429, "No saltó rate-limit 429 tras >60 peticiones en 60s"
        print("  [OK] Rate limit > 60 peticiones/min -> HTTP 429 Too Many Requests")

        print("\n=== RESUMEN LOTE MIXTO (WEB/API vs EXCEL OPENPYXL) ===")
        print(f"Umbral bien de inversión: >= {INVESTMENT_GOOD_THRESHOLD_EUR:.2f} € | Tolerancia aritmética: +/- {ARITHMETIC_TOLERANCE_EUR:.2f} €")
        print(f"Total facturas lote: {len(reclassified)} | Incluidas 28/29: {api_summary['included_count']} | REVISAR fiscalidad: {api_summary['excluded_count']}")
        print(f"Casilla 28 (Base) -> API/Web: {api_summary['base_28']:.2f} € | Excel D9: {ws2_v['D9'].value:.2f} € | SUMIFS eval: {ev_b28:.2f} €")
        print(f"Casilla 29 (IVA)  -> API/Web: {api_summary['iva_29']:.2f} € | Excel E9: {ws2_v['E9'].value:.2f} € | SUMIFS eval: {ev_i29:.2f} €")
        print(f"Excluidas 28/29   -> API/Web: Base {api_summary['excluded_base']:.2f} €, IVA {api_summary['excluded_iva']:.2f} € | Excel D8/E8: Base {ws2_v['D8'].value:.2f} €, IVA {ws2_v['E8'].value:.2f} €")
        print(f"Abonos excluidos  -> Conteo: {ws2_v['C10'].value} (sin signo -: {ws2_v['C11'].value}) | Aviso B10: '{ws2_v['B10'].value}' | |Base| D10: {ws2_v['D10'].value:.2f} € | |IVA| E10: {ws2_v['E10'].value:.2f} €")
        print("\nALL MODELO 303 v5.3.3 TESTS PASSED!")
    finally:
        server.shutdown()


if __name__ == "__main__":
    run_all_tests()
