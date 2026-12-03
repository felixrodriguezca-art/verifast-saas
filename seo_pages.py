"""
Páginas SEO programáticas de alta intención para captación orgánica gratuita en Google España.
Se sirven automáticamente desde app.py e integran Schema.org (FAQPage + SoftwareApplication) y sitemap.xml.
"""


def _render_seo_template(
    slug: str,
    title: str,
    meta_desc: str,
    badge: str,
    h1: str,
    subtitle: str,
    cta_text: str,
    cta_href: str,
    steps: list,
    benefits: list,
    faqs: list,
) -> str:
    faq_json_items = []
    faq_html_items = []
    for q, a in faqs:
        q_esc = q.replace('"', '\\"')
        a_esc = a.replace('"', '\\"')
        faq_json_items.append(
            f'{{"@type":"Question","name":"{q_esc}","acceptedAnswer":{{"@type":"Answer","text":"{a_esc}"}}}}'
        )
        faq_html_items.append(
            f"""
            <div class="bg-slate-900/70 border border-slate-800 rounded-2xl p-5">
              <h3 class="font-bold text-white text-base">{q}</h3>
              <p class="text-slate-300 text-sm mt-2 leading-relaxed">{a}</p>
            </div>
            """
        )

    steps_html = "".join(
        f"""
        <div class="bg-slate-900/60 border border-slate-800 rounded-2xl p-5">
          <div class="w-8 h-8 rounded-lg bg-emerald-500/20 text-emerald-400 font-black flex items-center justify-center text-sm mb-3">{i + 1}</div>
          <h3 class="font-bold text-white text-base">{st_title}</h3>
          <p class="text-slate-400 text-sm mt-1.5 leading-relaxed">{st_desc}</p>
        </div>
        """
        for i, (st_title, st_desc) in enumerate(steps)
    )

    benefits_html = "".join(
        f'<li class="flex items-start gap-2.5 text-sm text-slate-200"><span class="text-emerald-400 font-bold">✓</span><span>{b}</span></li>'
        for b in benefits
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{title}</title>
  <meta name="description" content="{meta_desc}" />
  <meta name="robots" content="index, follow" />
  <link rel="canonical" href="https://verifast.es/{slug}" />
  <meta property="og:type" content="article" />
  <meta property="og:url" content="https://verifast.es/{slug}" />
  <meta property="og:title" content="{title}" />
  <meta property="og:description" content="{meta_desc}" />
  <script type="application/ld+json">
  {{
    "@context": "https://schema.org",
    "@type": "FAQPage",
    "mainEntity": [{",".join(faq_json_items)}]
  }}
  </script>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>body {{ font-family: 'Inter', sans-serif; }}</style>
</head>
<body class="bg-slate-950 text-slate-100 min-h-screen">
  <header class="max-w-5xl mx-auto px-4 sm:px-6 py-5 flex items-center justify-between border-b border-slate-800/80">
    <a href="/" class="flex items-center gap-3">
      <div class="w-9 h-9 rounded-xl bg-emerald-500 flex items-center justify-center text-slate-950 font-black text-lg">V</div>
      <span class="font-extrabold text-lg tracking-tight text-white">VeriFast<span class="text-emerald-400">.es</span></span>
    </a>
    <a href="{cta_href}" class="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-4 py-2 rounded-lg text-xs sm:text-sm transition">
      Abrir Herramienta Gratis →
    </a>
  </header>

  <main class="max-w-5xl mx-auto px-4 sm:px-6 py-12 space-y-12">
    <section class="text-center space-y-4">
      <div class="inline-block px-3 py-1 rounded-full bg-emerald-500/10 border border-emerald-500/30 text-emerald-300 text-xs font-semibold">
        {badge}
      </div>
      <h1 class="text-3xl sm:text-5xl font-extrabold text-white leading-tight max-w-3xl mx-auto">{h1}</h1>
      <p class="text-slate-400 text-base sm:text-lg max-w-2xl mx-auto">{subtitle}</p>
      <div class="pt-3 flex flex-col sm:flex-row items-center justify-center gap-3">
        <a href="{cta_href}" class="w-full sm:w-auto bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-black px-7 py-3.5 rounded-xl text-sm sm:text-base shadow-lg shadow-emerald-500/20 transition">
          ⚡ {cta_text}
        </a>
      </div>
      <p class="text-xs text-slate-400">
        🔒 Sin registro ni correo · Tus PDFs se procesan al vuelo en memoria RAM y se borran al instante.
      </p>
    </section>

    <section class="grid grid-cols-1 md:grid-cols-3 gap-5">
      {steps_html}
    </section>

    <section class="bg-slate-900/50 border border-slate-800 rounded-2xl p-6 sm:p-8 grid grid-cols-1 md:grid-cols-2 gap-6 items-center">
      <div class="space-y-3">
        <h2 class="text-xl sm:text-2xl font-extrabold text-white">Diseñado específicamente para la normativa de la AEAT en España</h2>
        <p class="text-sm text-slate-400 leading-relaxed">
          A diferencia de los conversores genéricos de PDF a Excel que descuadran las tablas y mezclan el DNI del cliente con el CIF del proveedor, VeriFast.es entiende la estructura fiscal española.
        </p>
      </div>
      <ul class="space-y-2.5">
        {benefits_html}
      </ul>
    </section>

    <section class="space-y-4">
      <h2 class="text-2xl font-extrabold text-white text-center">Preguntas frecuentes</h2>
      <div class="space-y-3 max-w-3xl mx-auto">
        {''.join(faq_html_items)}
      </div>
    </section>

    <section class="bg-emerald-500/10 border border-emerald-500/30 rounded-2xl p-8 text-center space-y-4">
      <h2 class="text-2xl font-extrabold text-white">Pruébalo ahora mismo con tus 3 primeras facturas gratis</h2>
      <p class="text-sm text-slate-300 max-w-xl mx-auto">
        Comprueba en 10 segundos cómo genera tu Libro Registro Excel (.xlsx) con las 2 pestañas oficiales antes de decidir si quieres desbloquear el trimestre completo desde solo 19 €.
      </p>
      <a href="{cta_href}" class="inline-block bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-black px-8 py-3.5 rounded-xl text-sm shadow-lg shadow-emerald-500/20 transition">
        Ir al Conversor Gratuito en VeriFast.es →
      </a>
    </section>
  </main>

  <footer class="border-t border-slate-900 py-8 px-4 text-center text-xs text-slate-500 space-y-3">
    <div class="flex flex-wrap items-center justify-center gap-3 text-slate-400">
      <a href="/" class="hover:text-emerald-400">Inicio</a> ·
      <a href="/pasar-facturas-pdf-a-excel-aeat" class="hover:text-emerald-400">Pasar Facturas PDF a Excel AEAT</a> ·
      <a href="/modelo-303-excel-autonomos" class="hover:text-emerald-400">Modelo 303 Excel Autónomos</a> ·
      <a href="/generador-qr-verifactu-gratis" class="hover:text-emerald-400">Generador QR VeriFactu</a> ·
      <a href="/libro-registro-facturas-recibidas-excel" class="hover:text-emerald-400">Libro Registro Facturas Recibidas</a>
    </div>
    <div class="flex flex-wrap items-center justify-center gap-4 text-slate-400">
      <a href="/aviso-legal" rel="nofollow" class="hover:text-emerald-400 underline">Aviso Legal</a> ·
      <a href="/privacidad" rel="nofollow" class="hover:text-emerald-400 underline">Política de Privacidad</a> ·
      <a href="/terminos" rel="nofollow" class="hover:text-emerald-400 underline">Términos y Condiciones</a> ·
      <a href="/cookies" rel="nofollow" class="hover:text-emerald-400 underline">Política de Cookies</a> ·
      <a href="mailto:info@verifast.es" class="hover:text-emerald-400">Soporte: info@verifast.es</a>
    </div>
    <div>VeriFast.es © 2026 · Software de Automatización Fiscal España</div>
  </footer>
</body>
</html>"""


SEO_PAGES = {
    "pasar-facturas-pdf-a-excel-aeat": _render_seo_template(
        slug="pasar-facturas-pdf-a-excel-aeat",
        title="Pasar Facturas PDF a Excel Contable AEAT en 10 Segundos | VeriFast.es",
        meta_desc="Convierte tus facturas y tickets en PDF directamente al Libro Registro Excel (.xlsx) oficial de la AEAT con Base, IVA, IRPF y casillas del Modelo 303 y 130. Prueba gratis 3 facturas sin registro.",
        badge="Conversor Contable España · Sin Registro",
        h1="Cómo pasar facturas en PDF a Excel oficial de la AEAT sin picar datos a mano",
        subtitle="Arrastra tus facturas de luz, fibra, Amazon o proveedores en PDF y descarga en segundos un archivo Excel (.xlsx) limpio con dos pestañas y fórmulas listas para Hacienda o tu gestoría.",
        cta_text="Subir 3 Facturas PDF y Descargar Excel Gratis",
        cta_href="/#herramienta",
        steps=[
            ("1. Sube tus PDFs (o usa la demo)", "Arrastra tus facturas en PDF desde el ordenador o pulsa el botón de 3 facturas de ejemplo desde el móvil sin crear cuenta."),
            ("2. Extracción fiscal inteligente", "Detecta automáticamente Fecha, Nº de Factura, CIF del emisor, Base Imponible, IVA (21%, 10%, 4%) y retención de IRPF."),
            ("3. Descarga tu Excel .XLSX nativo", "Obtén el Libro Registro Art. 64 RIVA con fórmulas =SUMA() y una segunda pestaña con las casillas exactas de los Modelos 303 y 130."),
        ],
        benefits=[
            "Distingue automáticamente el CIF del proveedor frente a tu DNI de cliente.",
            "Ignora tarifas unitarias (como €/kWh en facturas de luz) y extrae el total real.",
            "Genera huella SHA-256 encadenada conforme al estándar técnico VeriFactu.",
            "Procesamiento efímero en memoria RAM: tus facturas se borran al instante.",
        ],
        faqs=[
            ("¿Puedo descargar el archivo Excel gratis para comprobar cómo queda?", "Sí. Puedes subir hasta 3 facturas reales (o cargar las 3 facturas de demostración) y descargar gratis el archivo .xlsx completo con las 2 pestañas y fórmulas antes de pagar nada."),
            ("¿Sirve este Excel para enviarlo a mi gestoría o presentar requerimientos de la AEAT?", "Sí. El archivo sigue la estructura de campos exigida por el Artículo 64 del Reglamento del IVA (Nº Orden, Fecha, Nº Factura, NIF Emisor, Razón Social, Base, Tipo y Cuota de IVA e IRPF)."),
            ("¿Tengo que pagar una suscripción mensual obligatoria?", "No. Tienes un Pase Trimestral de pago único por 19 € (sin suscripción) o el plan anual completo por 49 €/año."),
        ],
    ),
    "modelo-303-excel-autonomos": _render_seo_template(
        slug="modelo-303-excel-autonomos",
        title="Calcular Modelo 303 y Modelo 130 en Excel desde Facturas PDF | VeriFast.es",
        meta_desc="Calcula automáticamente las casillas [28] y [29] del Modelo 303 (IVA) y la casilla [02] del Modelo 130 (IRPF) subiendo tus facturas de gastos en PDF. Descarga Excel gratis de prueba.",
        badge="Liquidación Trimestral Autónomos · AEAT",
        h1="Calcula tu Modelo 303 (IVA) y Modelo 130 (IRPF) en Excel en 30 segundos",
        subtitle="Olvídate de sumar bases imponibles y desglosar tramos de IVA al 21%, 10% y 4% con calculadora. Sube tus PDFs y obtén el resumen exacto por casillas oficiales de la Agencia Tributaria.",
        cta_text="Calcular mi Modelo 303 y 130 Gratis",
        cta_href="/#herramienta",
        steps=[
            ("1. Carga tus facturas de gastos", "Sube los PDFs del trimestre (suministros, software, alquiler, proveedores) sin registrarte."),
            ("2. Separación automática por tipo de IVA", "El motor agrupa las bases y cuotas al 21% (general), 10% (reducido), 4% (superreducido) y exentas."),
            ("3. Copia directa a la Sede Electrónica AEAT", "La Pestaña 2 del Excel te muestra el importe exacto de las Casillas [28] y [29] del Modelo 303 y la Casilla [02] del Modelo 130."),
        ],
        benefits=[
            "Cálculo en vivo del ahorro fiscal total (IVA deducible + 20% pago fraccionado IRPF).",
            "Control separado de retenciones profesionales practicadas para el Modelo 111 (IRPF).",
            "Tabla interactiva editable: corrige cualquier importe y todo se recalcula al vuelo.",
            "Ideal para autónomos que presentan sus propios impuestos sin pagar 50 €/mes de gestoría.",
        ],
        faqs=[
            ("¿Qué casillas del Modelo 303 calcula automáticamente el Excel?", "Desglosa las operaciones interiores corrientes por tipos impositivos y totaliza la Casilla [28] (Base imponible de gastos deducibles) y la Casilla [29] (Cuota de IVA soportado deducible)."),
            ("¿También calcula los gastos deducibles del Modelo 130 de IRPF?", "Sí. Suma el total de bases imponibles deducibles para la Casilla [02] del Modelo 130 y estima el ahorro directo del 20% en tu pago fraccionado trimestral."),
        ],
    ),
    "generador-qr-verifactu-gratis": _render_seo_template(
        slug="generador-qr-verifactu-gratis",
        title="Generador de Facturas con Código QR VeriFactu AEAT y Facturae XML | VeriFast.es",
        meta_desc="Emite facturas legales con huella encadenada SHA-256, código QR oficial de cotejo de la Agencia Tributaria (VeriFactu RD 1007/2023) y descarga en PDF y XML Facturae 3.2.2.",
        badge="Normativa Antifraude RD 1007/2023 · VERI*FACTU",
        h1="Generador de Facturas con Código QR VeriFactu AEAT y Huella SHA-256",
        subtitle="Emite facturas conformes al reglamento VeriFactu con código QR tributario verificable en la sede de la AEAT y exportación a Facturae 3.2.2 sin atarte a cuotas mensuales de ERP.",
        cta_text="Generar Factura con QR VeriFactu Ahora",
        cta_href="/#herramienta",
        steps=[
            ("1. Rellena los datos del emisor y cliente", "Introduce NIF/CIF, número de serie, concepto, base imponible y porcentajes de IVA e IRPF."),
            ("2. Cálculo criptográfico SHA-256", "Se genera al instante la huella encadenada oficial y la URL tributaria de validación QR de la AEAT."),
            ("3. Imprime en PDF o exporta XML Facturae", "Obtén tu factura lista para enviar en PDF con el sello QR VERI*FACTU o descarga el fichero estructurado XML Facturae 3.2.2."),
        ],
        benefits=[
            "URL del código QR construida según la especificación técnica TIKE-CONT de la Agencia Tributaria.",
            "Cálculo automático de retenciones de IRPF (15% profesional, 7% nuevos autónomos o 0%).",
            "Generación instantánea en navegador sin instalaciones complejas ni certificados pesados.",
            "Sin permanencia: úsalo gratis en vista previa o desbloquea exportaciones XML desde 19 €.",
        ],
        faqs=[
            ("¿Qué incluye el código QR VeriFactu que genera la herramienta?", "Incluye los parámetros exigidos por la AEAT: NIF del emisor, número y serie de la factura, fecha de expedición, importe total y los primeros caracteres de la huella SHA-256 apuntando al validador oficial."),
            ("¿Puedo imprimir la factura en PDF directamente?", "Sí. Desde la pestaña 'Generador Factura QR VeriFactu + XML' puedes generar e imprimir directamente la factura maquetada en PDF con su código QR tributario."),
        ],
    ),
    "libro-registro-facturas-recibidas-excel": _render_seo_template(
        slug="libro-registro-facturas-recibidas-excel",
        title="Libro Registro de Facturas Recibidas AEAT en Excel (.XLSX Oficial) | VeriFast.es",
        meta_desc="Genera automáticamente el Libro Registro de Facturas Recibidas y Gastos en formato Excel (.xlsx) según el Art. 64 RIVA de la AEAT directamente desde tus PDFs.",
        badge="Formato Oficial Art. 64 RIVA · Autónomos y Gestorías",
        h1="Libro Registro de Facturas Recibidas AEAT en Excel: de PDF a .XLSX en 1 clic",
        subtitle="Automatiza la creación del Libro Registro obligatorio de IVA e IRPF para autónomos, pymes y despachos profesionales sin plantillas rotas ni errores de formato.",
        cta_text="Crear mi Libro Registro Excel Gratis (3 Facturas)",
        cta_href="/#herramienta",
        steps=[
            ("1. Sube tus facturas recibidas en PDF", "Selecciona los PDFs de tus proveedores o prueba el generador con 3 facturas de ejemplo."),
            ("2. Asignación automática de cuenta contable", "Clasifica suministros (628), servicios profesionales (623), alquileres (621) y software/explotación (629)."),
            ("3. Exporta el libro .XLSX listo para inspección o gestoría", "Incluye numeración correlativa, trimestre fiscal, desglose de cuotas, huella SHA-256 y fila de sumatorios reales."),
        ],
        benefits=[
            "Cumple con los campos obligatorios del Libro Registro de Facturas Recibidas de Hacienda.",
            "Formato numérico y monetario nativo de Microsoft Excel (sin errores de comas ni CSV rotos).",
            "Licencia especial Multi-NIF (99 €/año) para gestorías y asesorías que procesan decenas de clientes.",
            "100% confidencial: procesamiento en memoria sin guardar documentos de tus clientes.",
        ],
        faqs=[
            ("¿Por qué es mejor un .XLSX nativo que un CSV para el Libro Registro de la AEAT?", "Los archivos CSV suelen desconfigurar los decimales en euros y mostrar avisos de pérdida de formato en Excel. Nuestro .xlsx nativo incluye anchos de columna ajustados, formato moneda (€), fórmulas =SUM() activas y una segunda hoja de liquidación tributaria."),
            ("¿Soy una gestoría, puedo usarlo con facturas de múltiples clientes y NIFs?", "Sí. La Licencia Gestoría Multi-NIF permite procesar lotes ilimitados de facturas PDF de cualquier número de clientes y sociedades durante todo el año."),
        ],
    ),
}
