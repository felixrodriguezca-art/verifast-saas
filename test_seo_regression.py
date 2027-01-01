"""
Tests de regresión SEO y cumplimiento de contenido para VeriFast.es.
Valida /pasar-facturas-pdf-a-excel-aeat (HTML visible y JSON-LD parseado) y el resto de rutas SEO/portada.
"""

import json
import re
import threading
import urllib.request
from http.server import HTTPServer

try:
    import verifast_saas.app as vf
except ImportError:
    import app as vf


def _extract_json_ld_blocks(html: str) -> list:
    matches = re.findall(
        r'<script[^>]*type="application/ld\+json"[^>]*>(.*?)</script>',
        html,
        flags=re.IGNORECASE | re.DOTALL,
    )
    return [json.loads(block.strip()) for block in matches]


def test_pasar_facturas_pdf_a_excel_aeat():
    srv = HTTPServer(("127.0.0.1", 0), vf.VeriFastHandler)
    port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    base = f"http://127.0.0.1:{port}"

    try:
        # 1. Validar /pasar-facturas-pdf-a-excel-aeat
        html = opener.open(f"{base}/pasar-facturas-pdf-a-excel-aeat", timeout=10).read().decode("utf-8")
        low = html.lower()

        assert "¿Puedo enviar este Excel a mi gestoría?" in html
        assert "en nuestro servidor de Frankfurt" in html

        for forbidden in (
            "presentar requerimientos",
            "requerimientos",
            "100 % en local",
            "100% en local",
            "100% local",
            "100 % local",
            "oficial aeat",
            "excel oficial",
            "homologado",
            "verifactu",
            "facturae",
        ):
            assert forbidden not in low, f"Texto prohibido encontrado en /pasar-facturas-pdf-a-excel-aeat: {forbidden}"

        # 2. Validar JSON-LD parseable y coherente
        ld_blocks = _extract_json_ld_blocks(html)
        assert len(ld_blocks) >= 1, "No se encontró bloque JSON-LD en /pasar-facturas-pdf-a-excel-aeat"
        faq_page = next((b for b in ld_blocks if b.get("@type") == "FAQPage"), None)
        assert faq_page is not None, "Falta esquema FAQPage en JSON-LD"

        entities = faq_page.get("mainEntity", [])
        ld_text = json.dumps(faq_page, ensure_ascii=False)
        assert "¿Puedo enviar este Excel a mi gestoría?" in ld_text
        assert "en nuestro servidor de Frankfurt" in ld_text
        assert "presentar requerimientos" not in ld_text.lower()
        assert "en local" not in ld_text.lower()

        gestoria_q = next((e for e in entities if e.get("name") == "¿Puedo enviar este Excel a mi gestoría?"), None)
        assert gestoria_q is not None
        ans_text = gestoria_q["acceptedAnswer"]["text"]
        assert "No es un fichero oficial ni se presenta solo ante la AEAT" in ans_text

        # 3. Validar resto de páginas SEO y portada sin claims prohibidos
        for route in ("/", "/modelo-303-excel-autonomos", "/libro-registro-facturas-recibidas-excel", "/blog"):
            page_html = opener.open(f"{base}{route}", timeout=10).read().decode("utf-8")
            p_low = page_html.lower()
            for forbidden in ("presentar requerimientos", "100 % en local", "100% en local", "100% local", "oficial aeat", "homologado"):
                assert forbidden not in p_low, f"Texto prohibido '{forbidden}' en {route}"
            # Verificar que todo JSON-LD de la página es JSON válido
            _extract_json_ld_blocks(page_html)

        print("TEST_SEO_REGRESSION_PASSED")
        print("JSON-LD Pregunta gestoria:", gestoria_q["name"])
        print("JSON-LD Respuesta gestoria:", ans_text)
    finally:
        srv.shutdown()


if __name__ == "__main__":
    test_pasar_facturas_pdf_a_excel_aeat()
