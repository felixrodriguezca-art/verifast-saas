"""
Páginas SEO programáticas de alta intención para captación orgánica gratuita en Google España.
Se sirven automáticamente desde app.py e integran Schema.org (FAQPage) y sitemap.xml.
"""

import json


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
    faq_entities = [
        {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}}
        for q, a in faqs
    ]
    faq_json_ld = json.dumps(
        {"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": faq_entities},
        ensure_ascii=False,
    )
    faq_html_items = [
        f"""
            <div class="bg-slate-900/70 border border-slate-800 rounded-2xl p-5">
              <h3 class="font-bold text-white text-base">{q}</h3>
              <p class="text-slate-300 text-sm mt-2 leading-relaxed">{a}</p>
            </div>
            """
        for q, a in faqs
    ]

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
  {faq_json_ld}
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
        🔒 Sin registro ni correo · Tus PDFs se procesan en nuestro servidor de Frankfurt (UE), en memoria RAM, sin guardar los PDFs en disco ni enviarlos a APIs de IA externas.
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
        Comprueba en 10 segundos cómo genera tu Libro Registro Excel (.xlsx) con las 2 pestañas compatibles con la AEAT antes de decidir si quieres desbloquear el trimestre completo desde solo 19 €.
      </p>
      <a href="{cta_href}" class="inline-block bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-black px-8 py-3.5 rounded-xl text-sm shadow-lg shadow-emerald-500/20 transition">
        Ir al Conversor Gratuito en VeriFast.es →
      </a>
    </section>
  </main>

  <footer class="border-t border-slate-900 py-8 px-4 text-center text-xs text-slate-500 space-y-3">
    <div class="flex flex-wrap items-center justify-center gap-3 text-slate-400">
      <a href="/" class="hover:text-emerald-400">Inicio</a> ·
      <a href="/pasar-facturas-pdf-a-excel-aeat" class="hover:text-emerald-400">Pasar Facturas PDF a Excel</a> ·
      <a href="/modelo-303-excel-autonomos" class="hover:text-emerald-400">Modelo 303 Excel Autónomos</a> ·
      <a href="/libro-registro-facturas-recibidas-excel" class="hover:text-emerald-400">Libro Registro de Facturas Recibidas</a> ·
      <a href="/blog" class="hover:text-emerald-400">Blog</a>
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


def _render_guide_pdf_to_excel() -> str:
    title = "Pasar facturas PDF a Excel: libro registro de recibidas"
    meta_desc = "Cómo pasar una carpeta de facturas PDF a un Excel de libro registro: qué campos pide Hacienda, cuáles hay que revisar a mano y cómo ahorrarte el tecleo."
    faqs = [
        (
            "¿Cuánto se tarda en pasar 100 facturas?",
            "Con la herramienta, la subida y la extracción van en segundos. Lo que lleva tiempo es la revisión, y esa no te la quita nadie: es la parte que evita errores antes de presentar.",
        ),
        (
            "¿Sirve para las facturas que emito yo?",
            "No. La herramienta solo trabaja con facturas recibidas, las de gastos, y no distingue unas de otras: si subes una factura tuya de venta, la cuenta como gasto y te descuadra el 303 y el 130. El libro de facturas expedidas es otro listado y se hace aparte.",
        ),
        (
            "¿Puedo enviar este Excel a mi gestoría?",
            "Sí. Sirve para enviarlo a tu gestoría para revisión como hoja de trabajo auxiliar con columnas compatibles para facturas recibidas, sin macros ni formatos raros, y se abre en Excel, LibreOffice y Google Sheets. No es un fichero oficial ni se presenta solo ante la AEAT, por lo que conviene revisar siempre los datos y las cuotas antes de presentar nada.",
        ),
        (
            "¿Qué hago con las facturas en papel o escaneadas?",
            "Meterlas a mano en la tabla o pedir el PDF original al proveedor. Un escaneo sin texto no se puede leer.",
        ),
        (
            "¿Hay que registrarse y dónde se procesan los PDFs?",
            "No hace falta registrarse. Los PDFs se procesan en nuestro servidor de Frankfurt (UE), en memoria RAM, sin guardar los PDFs en disco ni enviarlos a APIs de IA externas; tras generar y devolver el Excel, los archivos se borran al terminar la petición.",
        ),
        (
            "¿Esto sustituye a la AEAT o a mi gestoría?",
            "No. Te ahorra el tecleo y el orden. La presentación y la decisión de qué es deducible siguen siendo tuyas.",
        ),
    ]
    faq_entities = [
        {"@type": "Question", "name": q, "acceptedAnswer": {"@type": "Answer", "text": a}}
        for q, a in faqs
    ]
    faq_json_ld = json.dumps(
        {"@context": "https://schema.org", "@type": "FAQPage", "mainEntity": faq_entities},
        ensure_ascii=False,
    )
    faq_html = "".join(
        f"""
        <div class="bg-slate-900/70 border border-slate-800 rounded-2xl p-5">
          <h3 class="font-bold text-white text-base">{q}</h3>
          <p class="text-slate-300 text-sm mt-2 leading-relaxed">{a}</p>
        </div>"""
        for q, a in faqs
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{title}</title>
  <meta name="description" content="{meta_desc}" />
  <meta name="robots" content="index, follow" />
  <link rel="canonical" href="https://verifast.es/pasar-facturas-pdf-a-excel-aeat" />
  <meta property="og:type" content="article" />
  <meta property="og:site_name" content="VeriFast.es" />
  <meta property="og:url" content="https://verifast.es/pasar-facturas-pdf-a-excel-aeat" />
  <meta property="og:title" content="{title}" />
  <meta property="og:description" content="{meta_desc}" />
  <script type="application/ld+json">
  {faq_json_ld}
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
    <a href="/" class="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-4 py-2 rounded-lg text-xs sm:text-sm transition">
      Probar con 3 facturas gratis →
    </a>
  </header>

  <main class="max-w-4xl mx-auto px-4 sm:px-6 py-12 space-y-10">
    <article class="space-y-8 text-slate-300 text-sm sm:text-base leading-relaxed">
      <header class="space-y-4 border-b border-slate-800/80 pb-6">
        <div class="inline-block px-3 py-1 rounded-full bg-emerald-500/10 border border-emerald-500/30 text-emerald-300 text-xs font-semibold">
          Guía práctica · Libro registro de facturas recibidas
        </div>
        <h1 class="text-3xl sm:text-5xl font-extrabold text-white leading-tight">Pasar facturas PDF a Excel sin picar datos a mano</h1>
        <p class="text-slate-300">
          Si eres autónomo, cada trimestre se repite la misma tarde: abres la carpeta de facturas de gastos, vas una por una copiando el NIF, la base, el IVA y el IRPF a una hoja de cálculo, y al final te queda la duda de si te has saltado alguna. Con 40 o 50 facturas eso son horas, y el error típico no es de suma: es un NIF mal copiado o un tipo de IVA que no era.
        </p>
        <p class="text-slate-300">
          Esta guía cuenta qué campos pide Hacienda en el libro registro de facturas recibidas, cuáles puede sacar una máquina y cuáles tienes que mirar tú. Al final está la forma más rápida de hacerlo con VeriFast y, también, sus límites.
        </p>
      </header>

      <section class="space-y-3">
        <h2 class="text-2xl font-extrabold text-white">Qué es el libro registro de facturas recibidas</h2>
        <p>
          Es el listado donde se anotan, una por una, las facturas de bienes y servicios que has recibido para tu actividad. Lo exige el Reglamento del IVA (artículo 64) y sirve para dos cosas: calcular el IVA que te puedes deducir en el modelo 303 y sacar los gastos que van al pago fraccionado del IRPF, el modelo 130.
        </p>
        <p>
          Se anotan también las facturas de adquisiciones intracomunitarias y las de inversión del sujeto pasivo, y las rectificativas van aparte, con su propia numeración. La referencia oficial está en la sede de la AEAT: <span class="text-slate-200 font-mono text-xs sm:text-sm">sede.agenciatributaria.gob.es &gt; IVA &gt; Libros registro &gt; Libro registro de facturas recibidas</span>.
        </p>
      </section>

      <section class="space-y-4">
        <h2 class="text-2xl font-extrabold text-white">Los campos que pide Hacienda, uno a uno</h2>
        <div class="overflow-x-auto border border-slate-800 rounded-xl bg-slate-900/50">
          <table class="w-full text-left border-collapse text-xs sm:text-sm min-w-[560px]">
            <thead>
              <tr class="bg-slate-900 text-slate-200 border-b border-slate-800">
                <th class="py-3 px-4 font-bold">Campo</th>
                <th class="py-3 px-4 font-bold">De dónde sale</th>
                <th class="py-3 px-4 font-bold">Qué conviene revisar</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-slate-800/80">
              <tr><td class="py-3 px-4 font-semibold text-white">Número de recepción</td><td class="py-3 px-4">Lo pones tú, en orden</td><td class="py-3 px-4">Que no se repita ni salte. Es distinto del número de factura.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Fecha de expedición</td><td class="py-3 px-4">La fecha de la factura</td><td class="py-3 px-4">No es la fecha en la que te llega ni la del pago.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Fecha de realización de la operación</td><td class="py-3 px-4">Solo si es distinta y consta</td><td class="py-3 px-4">Muchas facturas no la traen. Ningún extractor la adivina.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Nombre y NIF del emisor</td><td class="py-3 px-4">Cabecera de la factura</td><td class="py-3 px-4">El NIF del proveedor, no tu DNI por ser el cliente.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Base imponible</td><td class="py-3 px-4">Línea de base</td><td class="py-3 px-4">En las de luz y gas, no cojas el consumo en kWh.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Tipo impositivo</td><td class="py-3 px-4">21 %, 10 %, 4 % o 0 %</td><td class="py-3 px-4">Una misma factura puede llevar dos tipos.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Cuota de IVA</td><td class="py-3 px-4">Línea de IVA</td><td class="py-3 px-4">En las exentas va a cero, no en blanco.</td></tr>
              <tr><td class="py-3 px-4 font-semibold text-white">Cuota deducible</td><td class="py-3 px-4">Normalmente, la cuota</td><td class="py-3 px-4">Cambia con la prorrata o si el gasto es de afectación parcial.</td></tr>
            </tbody>
          </table>
        </div>
      </section>

      <section class="space-y-4">
        <h2 class="text-2xl font-extrabold text-white">Tres formas de hacerlo, con lo bueno y lo malo</h2>
        <div class="grid grid-cols-1 md:grid-cols-3 gap-4">
          <div class="bg-slate-900/60 border border-slate-800 rounded-2xl p-5 space-y-2">
            <h3 class="font-bold text-white">Plantilla de Excel y teclear</h3>
            <p class="text-sm text-slate-300">Control total y coste cero, pero una carpeta de 40 facturas son varias horas, y los errores aparecen justo en los campos que no se ven a simple vista: el NIF, el tipo y la cuota deducible.</p>
          </div>
          <div class="bg-slate-900/60 border border-slate-800 rounded-2xl p-5 space-y-2">
            <h3 class="font-bold text-white">Un conversor genérico de PDF a Excel</h3>
            <p class="text-sm text-slate-300">Rápido, pero saca la tabla tal cual está maquetada. En una factura de la luz eso significa arrastrar direcciones, potencias y precios por kWh a la hoja, y luego recolocar todo. No entiende qué es base, qué es tipo y qué es cuota.</p>
          </div>
          <div class="bg-slate-900/60 border border-emerald-500/30 rounded-2xl p-5 space-y-2">
            <h3 class="font-bold text-emerald-300">Un extractor pensado para facturas españolas</h3>
            <p class="text-sm text-slate-300">Va directamente a los campos fiscales: NIF del emisor, base, tipo, cuota e IRPF. Es el camino corto, siempre que el PDF tenga texto dentro. Si es un escaneo o una foto, no hay nada que leer y hay que meterlo a mano.</p>
          </div>
        </div>
      </section>

      <section class="space-y-4">
        <h2 class="text-2xl font-extrabold text-white">Cómo lo hace VeriFast, y dónde se queda corto</h2>
        <p>
          Subes los PDFs, se leen los datos fiscales en nuestro servidor de Frankfurt (UE), en memoria RAM, sin guardar los PDFs en disco ni enviarlos a APIs de IA externas, y descargas un Excel con una fila por factura, los totales por tipo de IVA, la base y cuota orientativa del 303 (referencia para operaciones interiores corrientes; bienes de inversión e intracomunitarias van aparte), las retenciones de IRPF (revisar Modelo 111 en profesionales o Modelo 115 en alquileres) y el total de gastos del trimestre para el Modelo 130. Antes de pagar puedes probarlo con tres facturas reales y descargar el Excel de muestra.
        </p>
        <div class="bg-amber-500/5 border border-amber-500/25 rounded-2xl p-5 space-y-2">
          <h3 class="font-bold text-amber-300 text-base">Lo que no hace, y conviene saberlo antes:</h3>
          <ul class="list-disc pl-5 space-y-1.5 text-sm text-slate-300">
            <li>No lee escaneos ni fotos. Solo PDFs con capa de texto.</li>
            <li>No presenta nada en la AEAT. El Excel es para ti o para tu gestoría.</li>
            <li>No decide la deducibilidad. Un vehículo, la parte de casa o una comida son decisión tuya o de tu asesor.</li>
            <li><strong class="text-amber-300">No separa facturas emitidas de recibidas:</strong> todo lo que subes entra como gasto. No subas tus facturas de venta, o el IVA y los gastos te saldrán inflados.</li>
            <li>Rectificativas, intracomunitarias, inversión del sujeto pasivo y recargo de equivalencia hay que corregirlas a mano en la tabla.</li>
            <li>No es asesoramiento fiscal.</li>
          </ul>
        </div>
      </section>

      <section class="space-y-3">
        <h2 class="text-2xl font-extrabold text-white">Revisión de cinco minutos antes de presentar</h2>
        <ul class="list-disc pl-5 space-y-2 text-slate-300">
          <li>Que el NIF de cada fila sea el del proveedor y no el tuyo.</li>
          <li>Que no falte ninguna factura del trimestre: cuenta los PDFs de la carpeta y compara con las filas del Excel.</li>
          <li>Que cada tipo de IVA sea el que pone la factura, sobre todo en suministros y en productos con IVA reducido.</li>
          <li>Que la cuota deducible coincida con la soportada, salvo prorrata o afectación parcial.</li>
          <li>Que las rectificativas estén aparte y con signo correcto.</li>
          <li>Que las retenciones de IRPF estén donde toca (Modelo 111 en profesionales o Modelo 115 en alquileres de inmuebles).</li>
        </ul>
      </section>

      <section class="space-y-3">
        <h2 class="text-2xl font-extrabold text-white">Cuándo se presenta el 303 y el 130</h2>
        <ul class="list-disc pl-5 space-y-2 text-slate-300">
          <li>Primer, segundo y tercer trimestre: del 1 al 20 de abril, julio y octubre.</li>
          <li>Cuarto trimestre: del 1 al 30 de enero del año siguiente.</li>
          <li>Si el último día cae en sábado o festivo, el plazo se traslada al siguiente día hábil. El 30 de enero de 2027 es sábado, así que el cierre del cuarto trimestre de 2026 acaba el lunes 1 de febrero de 2027.</li>
          <li>El 303 va por trimestre. El 130 va acumulado desde el 1 de enero: en el segundo, tercer y cuarto trimestre hay que sumar también los gastos de los trimestres anteriores.</li>
        </ul>
      </section>

      <section class="space-y-4">
        <h2 class="text-2xl font-extrabold text-white">Preguntas frecuentes</h2>
        <div class="space-y-3">
          {faq_html}
        </div>
      </section>

      <section class="bg-emerald-500/10 border border-emerald-500/30 rounded-2xl p-8 text-center space-y-4">
        <h2 class="text-2xl font-extrabold text-white">Prueba con tres facturas tuyas antes de decidir nada</h2>
        <p class="text-sm text-slate-300 max-w-xl mx-auto">
          Prueba con tres facturas tuyas y mira el Excel antes de decidir nada. Si te sirve, el pase trimestral son 19 € y el año completo, 49 € (todos los planes son de pago único sin renovación automática).
        </p>
        <a href="/" class="inline-block bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-black px-8 py-3.5 rounded-xl text-sm shadow-lg shadow-emerald-500/20 transition">
          Probar con 3 facturas gratis →
        </a>
      </section>
    </article>
  </main>

  <footer class="border-t border-slate-900 py-8 px-4 text-center text-xs text-slate-500 space-y-3">
    <p class="text-slate-400 max-w-2xl mx-auto">
      VeriFast es una herramienta de extracción de datos. No presta asesoramiento fiscal ni presenta declaraciones en la AEAT. Comprueba siempre los importes antes de presentar.
    </p>
    <div class="flex flex-wrap items-center justify-center gap-3 text-slate-400">
      <a href="/" class="hover:text-emerald-400">Inicio</a> ·
      <a href="/pasar-facturas-pdf-a-excel-aeat" class="hover:text-emerald-400">Pasar Facturas PDF a Excel</a> ·
      <a href="/modelo-303-excel-autonomos" class="hover:text-emerald-400">Modelo 303 Excel Autónomos</a> ·
      <a href="/libro-registro-facturas-recibidas-excel" class="hover:text-emerald-400">Libro Registro de Facturas Recibidas</a> ·
      <a href="/blog" class="hover:text-emerald-400">Blog</a>
    </div>
    <div class="flex flex-wrap items-center justify-center gap-4 text-slate-400">
      <a href="/aviso-legal" rel="nofollow" class="hover:text-emerald-400 underline">Aviso Legal</a> ·
      <a href="/privacidad" rel="nofollow" class="hover:text-emerald-400 underline">Política de Privacidad</a> ·
      <a href="/terminos" rel="nofollow" class="hover:text-emerald-400 underline">Términos y Condiciones</a> ·
      <a href="/cookies" rel="nofollow" class="hover:text-emerald-400 underline">Política de Cookies</a> ·
      <a href="mailto:info@verifast.es" class="hover:text-emerald-400">Soporte: info@verifast.es</a>
    </div>
    <div>VeriFast.es © 2026 · España</div>
  </footer>
</body>
</html>"""


SEO_PAGES = {
    "pasar-facturas-pdf-a-excel-aeat": _render_guide_pdf_to_excel(),
    "modelo-303-excel-autonomos": _render_seo_template(
        slug="modelo-303-excel-autonomos",
        title="Calcular Modelo 303 y gastos para el Modelo 130 en Excel desde Facturas PDF | VeriFast.es",
        meta_desc="Calcula la base y cuota orientativa del Modelo 303 (casillas 28 y 29 para operaciones interiores corrientes) y el total de gastos del trimestre para el Modelo 130 subiendo tus facturas recibidas en PDF.",
        badge="Liquidación Trimestral Autónomos · Estructura compatible AEAT",
        h1="Organiza tu Modelo 303 (IVA) y gastos del Modelo 130 (IRPF) en Excel desde PDFs",
        subtitle="Olvídate de sumar bases imponibles y desglosar tramos de IVA al 21%, 10% y 4% con calculadora. Sube tus PDFs de gastos (solo facturas recibidas) y obtén el resumen orientativo para revisar y trasladar.",
        cta_text="Probar con 3 facturas gratis",
        cta_href="/#herramienta",
        steps=[
            ("1. Carga tus facturas de gastos", "Sube los PDFs recibidos del trimestre (suministros, software, alquiler, proveedores) sin registrarte. No subas facturas emitidas de venta."),
            ("2. Separación automática por tipo de IVA", "El motor agrupa las bases y cuotas al 21% (general), 10% (reducido), 4% (superreducido) y exentas (0%)."),
            ("3. Revisa y traslada a la AEAT o gestoría", "La Hoja 2 del Excel muestra la referencia orientativa de las casillas [28] y [29] del 303 (op. interiores corrientes), las retenciones (111/115) y el total de gastos del trimestre para el 130."),
        ],
        benefits=[
            "Referencia orientativa para operaciones interiores corrientes del 303 (bienes de inversión e intracomunitarias van aparte).",
            "Suma del total de gastos del trimestre para trasladar al Modelo 130 (acumulado desde el 1 de enero).",
            "Control de retenciones IRPF practicadas para revisar si van al Modelo 111 (profesionales) o 115 (alquileres).",
            "Tabla interactiva editable: corrige cualquier importe y los totales se actualizan al instante.",
        ],
        faqs=[
            ("¿Qué casillas del Modelo 303 muestra el Excel?", "Desglosa las operaciones interiores corrientes por tipos impositivos y ofrece una referencia orientativa de las casillas [28] (Base) y [29] (Cuota de IVA soportado deducible). Los bienes de inversión y las operaciones intracomunitarias van aparte."),
            ("¿Calcula directamente el 20 % del Modelo 130?", "No. El Modelo 130 es acumulado desde el 1 de enero y combina ingresos, gastos acumulados de todos los trimestres, pagos previos y retenciones. El Excel te da el total de base de gastos de este trimestre para que lo traslades a tu cálculo acumulado."),
        ],
    ),
    "libro-registro-facturas-recibidas-excel": _render_seo_template(
        slug="libro-registro-facturas-recibidas-excel",
        title="Libro Registro de Facturas Recibidas en Excel (.XLSX Compatible AEAT) | VeriFast.es",
        meta_desc="Genera automáticamente el Libro Registro de Facturas Recibidas y Gastos en formato Excel (.xlsx) con estructura compatible AEAT (Art. 64 RIVA) directamente desde tus PDFs.",
        badge="Estructura Compatible Art. 64 RIVA · Autónomos y Gestorías",
        h1="Libro Registro de Facturas Recibidas en Excel: de PDF a .XLSX en 1 clic",
        subtitle="Automatiza la creación del Libro Registro obligatorio de IVA e IRPF para autónomos, pymes y despachos profesionales sin plantillas rotas ni errores de formato.",
        cta_text="Crear mi Libro Registro Excel Gratis (3 Facturas)",
        cta_href="/#herramienta",
        steps=[
            ("1. Sube tus facturas recibidas en PDF", "Selecciona los PDFs de tus proveedores o prueba el generador con 3 facturas de ejemplo. No subas facturas emitidas de venta."),
            ("2. Cuenta contable orientativa (621–629, a revisar)", "Sugiere cuentas orientativas (alquileres 621, reparaciones 622, profesionales 623, transporte 624, seguros 625, banco 626, publicidad 627, suministros 628 y otros servicios 629) para revisar en el Excel."),
            ("3. Exporta el libro .XLSX para revisarlo o enviarlo a tu gestoría", "Incluye numeración correlativa, trimestre fiscal, desglose de cuotas, huella SHA-256 y fila de sumatorios reales."),
        ],
        benefits=[
            "Estructura compatible AEAT con los campos habituales de un libro registro de facturas recibidas.",
            "Formato numérico y monetario nativo de Microsoft Excel (sin errores de comas ni CSV rotos).",
            "Licencia especial Multi-NIF (99 €/año, pago único) para gestorías y asesorías que procesan decenas de clientes.",
            "Procesamiento en nuestro servidor de Frankfurt (UE), en memoria RAM, sin guardar los PDFs en disco ni enviarlos a APIs de IA externas.",
        ],
        faqs=[
            ("¿Por qué es mejor un .XLSX nativo que un CSV para el Libro Registro?", "Los archivos CSV suelen desconfigurar los decimales en euros y mostrar avisos de pérdida de formato en Excel. Nuestro .xlsx nativo incluye anchos de columna ajustados, formato moneda (€), fórmulas =SUM() activas y una segunda hoja resumen orientativa (303, retenciones 111/115 y gastos del trimestre para el 130)."),
            ("¿Soy una gestoría, puedo usarlo con facturas de múltiples clientes y NIFs?", "Sí. La Licencia Gestoría Multi-NIF (pago único anual) permite procesar lotes de facturas PDF recibidas de cualquier número de clientes y sociedades durante 12 meses."),
        ],
    ),
}
