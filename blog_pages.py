"""
Sección de Blog minimalista y optimizada para SEO en VeriFast.es.
Reutiliza exactamente el mismo sistema visual (Tailwind, Inter, header y footer) que la portada.
"""

BLOG_LASTMOD = "2026-12-26"
BLOG_DATE_DISPLAY = "26 de diciembre de 2026"


def _render_blog_shell(
    path: str,
    meta_title: str,
    meta_desc: str,
    og_type: str,
    main_html: str,
    json_ld: str = "",
) -> str:
    canonical = f"https://verifast.es/{path.lstrip('/')}"
    json_ld_block = (
        f'\n  <script type="application/ld+json">\n  {json_ld}\n  </script>'
        if json_ld
        else ""
    )
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{meta_title}</title>
  <meta name="description" content="{meta_desc}" />
  <meta name="robots" content="index, follow" />
  <link rel="canonical" href="{canonical}" />
  <meta property="og:type" content="{og_type}" />
  <meta property="og:site_name" content="VeriFast.es" />
  <meta property="og:locale" content="es_ES" />
  <meta property="og:url" content="{canonical}" />
  <meta property="og:title" content="{meta_title}" />
  <meta property="og:description" content="{meta_desc}" />{json_ld_block}
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>
    body {{ font-family: 'Inter', sans-serif; }}
    .glass-card {{ background: rgba(255, 255, 255, 0.04); backdrop-filter: blur(12px); border: 1px solid rgba(255, 255, 255, 0.1); }}
  </style>
</head>
<body class="bg-slate-950 text-slate-100 min-h-screen flex flex-col justify-between">
  <div>
    <!-- Barra Superior -->
    <div class="bg-emerald-500/10 border-b border-emerald-500/30 text-emerald-300 text-xs sm:text-sm py-2 px-4 text-center font-medium">
      ⚡ Cierre Trimestral sin Picar Datos a Mano: Convierte lotes de facturas recibidas en PDF a un Libro Registro Excel (estructura compatible AEAT) para el Modelo 303 y 130.
    </div>

    <!-- Navegación -->
    <header class="max-w-7xl mx-auto px-4 sm:px-6 py-5 flex items-center justify-between border-b border-slate-800/80">
      <a href="/" class="flex items-center gap-3">
        <div class="w-10 h-10 rounded-xl bg-emerald-500 flex items-center justify-center text-slate-950 font-black text-xl shadow-lg shadow-emerald-500/20">V</div>
        <div>
          <span class="font-extrabold text-xl tracking-tight text-white">VeriFast<span class="text-emerald-400">.es</span></span>
          <span class="hidden sm:inline-block ml-2 text-xs px-2 py-0.5 rounded-full bg-slate-800 text-slate-300 border border-slate-700">Servidor en la UE (Frankfurt)</span>
        </div>
      </a>
      <nav class="flex items-center gap-4 text-sm" aria-label="Navegación principal">
        <a href="/#herramienta" class="hidden sm:inline text-slate-300 hover:text-white transition">Conversor PDF a Excel</a>
        <a href="/#precios" class="hidden sm:inline text-slate-300 hover:text-white transition">Precios</a>
        <a href="/blog" class="text-emerald-400 font-semibold hover:text-emerald-300 transition">Blog</a>
        <a href="/" class="bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-bold px-4 py-2 rounded-lg transition shadow-md shadow-emerald-500/20">
          Probar Gratis →
        </a>
      </nav>
    </header>

    {main_html}
  </div>

  <footer class="border-t border-slate-900 py-8 px-4 text-center text-xs text-slate-500 space-y-3 mt-12">
    <div class="flex flex-wrap items-center justify-center gap-3 text-slate-400">
      <a href="/pasar-facturas-pdf-a-excel-aeat" class="hover:text-emerald-400 transition">Pasar Facturas PDF a Excel</a>
      <span>·</span>
      <a href="/modelo-303-excel-autonomos" class="hover:text-emerald-400 transition">Calcular Modelo 303 y 130 en Excel</a>
      <span>·</span>
      <a href="/libro-registro-facturas-recibidas-excel" class="hover:text-emerald-400 transition">Libro Registro de Facturas Recibidas</a>
      <span>·</span>
      <a href="/blog" class="hover:text-emerald-400 transition">Blog</a>
    </div>
    <div class="flex flex-wrap items-center justify-center gap-4 text-slate-400">
      <a href="/aviso-legal" rel="nofollow" class="hover:text-emerald-400 underline transition">Aviso Legal</a>
      <span>·</span>
      <a href="/privacidad" rel="nofollow" class="hover:text-emerald-400 underline transition">Política de Privacidad RGPD</a>
      <span>·</span>
      <a href="/terminos" rel="nofollow" class="hover:text-emerald-400 underline transition">Términos y Condiciones</a>
      <span>·</span>
      <a href="/cookies" rel="nofollow" class="hover:text-emerald-400 underline transition">Política de Cookies</a>
      <span>·</span>
      <a href="mailto:info@verifast.es" class="hover:text-emerald-400 transition">Soporte: info@verifast.es</a>
    </div>
    <div>
      🔒 Procesamiento efímero en memoria RAM (sin almacenamiento en disco) · Pagos cifrados vía Stripe · VeriFast.es © 2026 · España
    </div>
  </footer>
</body>
</html>"""


def _render_article_page(
    slug: str,
    meta_title: str,
    meta_desc: str,
    h1: str,
    body_html: str,
    related_slug: str,
    related_title: str,
    related_summary: str,
) -> str:
    path = f"blog/{slug}"
    escaped_h1 = h1.replace('"', '\\"')
    escaped_desc = meta_desc.replace('"', '\\"')
    json_ld = (
        '{"@context":"https://schema.org","@type":"Article",'
        f'"headline":"{escaped_h1}",'
        f'"description":"{escaped_desc}",'
        f'"datePublished":"{BLOG_LASTMOD}","dateModified":"{BLOG_LASTMOD}",'
        '"author":{"@type":"Organization","name":"VeriFast.es"},'
        '"publisher":{"@type":"Organization","name":"VeriFast.es","url":"https://verifast.es"},'
        f'"mainEntityOfPage":{{"@type":"WebPage","@id":"https://verifast.es/{path}"}}}}'
    )

    main_html = f"""
    <main class="max-w-3xl mx-auto px-4 sm:px-6 py-10 sm:py-14">
      <nav aria-label="Ruta de navegación" class="text-xs text-slate-400 mb-6 flex items-center gap-2">
        <a href="/" class="hover:text-emerald-400 transition">Inicio</a>
        <span>/</span>
        <a href="/blog" class="hover:text-emerald-400 transition">Blog</a>
      </nav>

      <article class="space-y-6">
        <header class="space-y-4 pb-6 border-b border-slate-800/80">
          <div class="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-500/10 border border-emerald-500/30 text-emerald-300 text-xs font-semibold">
            <span>Guía práctica para autónomos</span>
            <span>·</span>
            <time datetime="{BLOG_LASTMOD}">{BLOG_DATE_DISPLAY}</time>
          </div>
          <h1 class="text-2xl sm:text-4xl font-extrabold tracking-tight text-white leading-tight">{h1}</h1>
        </header>

        <div class="space-y-5 text-slate-300 text-[15px] sm:text-base leading-relaxed">
          {body_html}
        </div>
      </article>

      <!-- Artículo relacionado -->
      <aside class="mt-12 pt-8 border-t border-slate-800/80">
        <p class="text-xs font-bold uppercase tracking-wider text-emerald-400 mb-3">Artículo relacionado</p>
        <a href="/blog/{related_slug}" class="block glass-card rounded-2xl p-5 sm:p-6 hover:border-emerald-500/50 transition group">
          <h2 class="text-lg font-bold text-white group-hover:text-emerald-400 transition">{related_title}</h2>
          <p class="text-sm text-slate-400 mt-2 leading-relaxed">{related_summary}</p>
          <span class="inline-block mt-3 text-xs font-semibold text-emerald-400">Leer artículo →</span>
        </a>
      </aside>

      <!-- CTA limpio hacia la portada -->
      <section class="mt-8 bg-emerald-500/10 border border-emerald-500/30 rounded-2xl p-6 sm:p-8 text-center space-y-4">
        <h2 class="text-xl sm:text-2xl font-extrabold text-white">Comprueba el Excel resultante en menos de un minuto</h2>
        <p class="text-sm text-slate-300 max-w-xl mx-auto">
          Prueba las facturas de ejemplo directamente en la portada o sube hasta 3 PDFs reales para descargar tu Libro Registro en Excel con estructura compatible AEAT, sin registrarte ni dejar tarjeta.
        </p>
        <a href="/" class="inline-block bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-black px-7 py-3.5 rounded-xl text-sm sm:text-base shadow-lg shadow-emerald-500/20 transition">
          Probar con facturas de ejemplo en VeriFast.es →
        </a>
      </section>
    </main>"""

    return _render_blog_shell(
        path=path,
        meta_title=meta_title,
        meta_desc=meta_desc,
        og_type="article",
        main_html=main_html,
        json_ld=json_ld,
    )


ARTICLE_1_SLUG = "preparar-facturas-gastos-cierre-cuarto-trimestre"
ARTICLE_1_H1 = "Cómo preparar tus facturas de gastos para el cierre del 4º trimestre sin pasar el fin de semana picando datos"
ARTICLE_1_SUMMARY = (
    "Método práctico en tres pasos para recopilar tus PDFs de gastos, separar los campos clave "
    "y volcar el 4º trimestre a un Libro Registro en Excel con estructura compatible AEAT."
)

ARTICLE_2_SLUG = "excel-erp-o-herramienta-ligera-facturas-recibidas"
ARTICLE_2_H1 = "Excel a mano, ERP con cuota mensual o herramienta ligera: qué te compensa para registrar tus facturas recibidas"
ARTICLE_2_SUMMARY = (
    "Comparativa directa de coste, tiempo, encaje con tu gestoría y privacidad para decidir si te compensa "
    "seguir con Excel a mano, pagar un ERP mensual o usar una herramienta auxiliar ligera."
)

ARTICLE_1_BODY = """
          <p>Llega el final del año y el guion se repite para casi cualquier autónomo en España: carpeta de descargas llena de PDFs con nombres indescifrables, correos de suministros sin abrir, facturas de telefonía perdidas en portales de clientes y la sensación de que el domingo por la tarde tocará abrir un Excel y empezar a teclear cifras una por una.</p>

          <p>Tanto si llevas tus cuentas por tu cuenta como si tienes que entregarlo todo ordenado a tu gestoría, el cuello de botella casi nunca es emitir tus propias facturas; es recopilar y pasar a limpio las facturas recibidas (proveedores, luz, internet, software, combustible, material).</p>

          <p>Aquí tienes un método práctico para dejar ese bloque cerrado en el menor tiempo posible y con menos riesgo de errores de tecleo.</p>

          <h2 class="text-xl sm:text-2xl font-bold text-white pt-4">Paso 1: Reúne todos los PDFs en una sola carpeta antes de abrir Excel</h2>
          <p>El mayor ladrón de tiempo en un cierre trimestral es ir saltando entre el correo, la web de la eléctrica y la hoja de cálculo. Separa la fase de recopilación de la fase de registro:</p>
          <ul class="list-disc pl-6 space-y-2 text-slate-300">
            <li>Crea una carpeta única para el trimestre (por ejemplo, <code class="px-1.5 py-0.5 rounded bg-slate-900 border border-slate-800 text-emerald-300 text-sm">Gastos_4T</code>).</li>
            <li>Descarga de golpe las facturas recurrentes (telefonía, internet, electricidad, alquiler, suscripciones de trabajo) y las de proveedores puntuales.</li>
            <li>Revisa que no hayas metido dos veces el mismo archivo ni pedidos/albaranes que en realidad no son factura.</li>
          </ul>

          <h2 class="text-xl sm:text-2xl font-bold text-white pt-4">Paso 2: Separa los datos que realmente necesitas registrar</h2>
          <p>No hace falta transcribir media página de cada PDF. Para llevar un control limpio de tus facturas recibidas —y entregárselo masticado a tu asesor si trabajas con gestoría— los campos clave que no pueden bailar son siempre los mismos:</p>
          <ul class="list-disc pl-6 space-y-2 text-slate-300">
            <li>Fecha de expedición y número de factura.</li>
            <li>Nombre o razón social y NIF/CIF del proveedor.</li>
            <li>Base imponible, tipo y cuota de IVA, retención de IRPF (si aplica) y total.</li>
          </ul>
          <p>Un fallo habitual al picar datos de noche o con prisa es bailar un decimal, confundir el total con la base imponible o copiar mal un CIF. Si ese error se cuela en el Excel, arrastras el descuadre al resumen del trimestre y al anual.</p>

          <h2 class="text-xl sm:text-2xl font-bold text-white pt-4">Paso 3: Evita el trabajo repetitivo de copiar y pegar a mano</h2>
          <p>Si solo tienes 6 u 8 facturas en todo el trimestre, abrir una hoja de cálculo y copiarlas a mano te llevará diez minutos y no merece la pena complicarse.</p>
          <p>El problema empieza cuando juntas 30, 60 o más de 100 PDFs acumulados en tres meses. Pasar esos documentos uno a uno a columnas de Excel consume horas de trabajo administrativo que no te genera ingresos y aumenta la probabilidad de cometer errores por cansancio.</p>
          <p>Para automatizar justo ese paso mecánico nació <a href="https://verifast.es/" class="text-emerald-400 underline hover:text-emerald-300 font-semibold">VeriFast</a>: una herramienta auxiliar pensada para subir tus lotes de facturas recibidas en PDF y obtener en segundos un Libro Registro en Excel con estructura compatible AEAT, listo para revisar y utilizar.</p>

          <p>Tres detalles prácticos si te preocupa qué pasa con tus documentos o no quieres sumar otra cuota fija:</p>
          <ul class="list-disc pl-6 space-y-2 text-slate-300">
            <li><strong class="text-white">Privacidad por diseño:</strong> los archivos se procesan de forma efímera en memoria RAM en un servidor ubicado en Fráncfort (Unión Europea). No se guardan en disco ni se envían a APIs de inteligencia artificial externas.</li>
            <li><strong class="text-white">Sin suscripciones mensuales obligatorias:</strong> no hace falta atarse a una cuota fija todos los meses para algo que necesitas sobre todo en los cierres trimestrales.</li>
            <li><strong class="text-white">Siempre bajo tu revisión:</strong> ninguna extracción automática sustituye el ojo humano; la herramienta te ahorra el picado manual para que tú (o tu gestoría) dediquéis ese tiempo simplemente a verificar que los importes cuadran.</li>
          </ul>

          <p>Si quieres ver qué aspecto tiene el Excel resultante antes de subir ningún documento tuyo, puedes probar el botón con facturas de ejemplo directamente en la portada de <a href="https://verifast.es/" class="text-emerald-400 underline hover:text-emerald-300 font-semibold">verifast.es</a>, sin registrarte ni meter ninguna tarjeta.</p>
"""

ARTICLE_2_BODY = """
          <p>Cuando llevas un tiempo como autónomo, tarde o temprano te enfrentas a la misma decisión con tus facturas de gastos: seguir pasándolas a mano a una hoja de cálculo, pagar un programa de facturación completo con cuota mensual o buscar algo intermedio que te quite el trabajo sucio sin complicarte la vida.</p>

          <p>No hay una única opción buena para todo el mundo. Depende de cuántas facturas recibes al mes, de si trabajas con gestoría y de cuánto valoras tu tiempo frente al coste fijo mensual.</p>

          <h2 class="text-xl sm:text-2xl font-bold text-white pt-4">Comparativa directa</h2>
          <div class="overflow-x-auto border border-slate-800 rounded-xl bg-slate-900/50">
            <table class="w-full text-left border-collapse text-xs sm:text-sm min-w-[600px]">
              <thead>
                <tr class="bg-slate-900 text-slate-200 border-b border-slate-800">
                  <th class="py-3 px-4 font-bold">Criterio</th>
                  <th class="py-3 px-4 font-bold">Excel a mano</th>
                  <th class="py-3 px-4 font-bold">ERP / Software completo con cuota</th>
                  <th class="py-3 px-4 font-bold text-emerald-400">Herramienta auxiliar ligera (VeriFast)</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-800/80 text-slate-300">
                <tr class="hover:bg-slate-900/40">
                  <td class="py-3 px-4 font-semibold text-white">Coste fijo mensual</td>
                  <td class="py-3 px-4">0 €</td>
                  <td class="py-3 px-4">Cuota fija todos los meses, uses o no el programa</td>
                  <td class="py-3 px-4 text-emerald-300">Sin suscripción mensual obligatoria</td>
                </tr>
                <tr class="hover:bg-slate-900/40">
                  <td class="py-3 px-4 font-semibold text-white">Tiempo para 50 PDFs</td>
                  <td class="py-3 px-4">1 a 2 horas tecleando y repasando</td>
                  <td class="py-3 px-4">Depende de la configuración y subida manual o escaneo</td>
                  <td class="py-3 px-4 text-emerald-300">Segundos para generar el volcado + revisión rápida</td>
                </tr>
                <tr class="hover:bg-slate-900/40">
                  <td class="py-3 px-4 font-semibold text-white">Curva de aprendizaje</td>
                  <td class="py-3 px-4">Ninguna</td>
                  <td class="py-3 px-4">Media-alta (configurar cuentas, categorías, bancos)</td>
                  <td class="py-3 px-4 text-emerald-300">Inmediata: subir PDFs y descargar Excel</td>
                </tr>
                <tr class="hover:bg-slate-900/40">
                  <td class="py-3 px-4 font-semibold text-white">Encaje con tu gestoría</td>
                  <td class="py-3 px-4">Bueno, si respetas las columnas que te piden</td>
                  <td class="py-3 px-4">A veces duplica trabajo o te obliga a cambiar de flujo</td>
                  <td class="py-3 px-4 text-emerald-300">Alto: entrega un Excel con estructura compatible AEAT</td>
                </tr>
                <tr class="hover:bg-slate-900/40">
                  <td class="py-3 px-4 font-semibold text-white">Privacidad de los datos</td>
                  <td class="py-3 px-4">En tu ordenador</td>
                  <td class="py-3 px-4">Almacenamiento permanente en la nube del proveedor</td>
                  <td class="py-3 px-4 text-emerald-300">Procesamiento efímero en RAM (Fráncfort, UE), sin guardar en disco ni usar APIs de IA externas</td>
                </tr>
              </tbody>
            </table>
          </div>

          <h2 class="text-xl sm:text-2xl font-bold text-white pt-4">Cuándo te compensa cada opción</h2>

          <div class="space-y-4">
            <div class="glass-card rounded-2xl p-5 space-y-2">
              <h3 class="text-base sm:text-lg font-bold text-white">1. Quédate con Excel a mano si...</h3>
              <p>Recibes menos de 10 facturas de gastos al mes y ya tienes una plantilla que dominas. En ese volumen, el tiempo que tardas en picar los datos es asumible y no necesitas ninguna herramienta extra.</p>
            </div>

            <div class="glass-card rounded-2xl p-5 space-y-2">
              <h3 class="text-base sm:text-lg font-bold text-white">2. Paga un ERP completo si...</h3>
              <p>Tienes una estructura más grande, necesitas gestionar inventario, proyectos, múltiples usuarios, conciliación bancaria diaria o quieres llevar toda tu operativa dentro de un mismo ecosistema y no te importa asumir una cuota fija todos los meses ni dedicar tiempo a configurarlo.</p>
            </div>

            <div class="glass-card rounded-2xl p-5 space-y-2">
              <h3 class="text-base sm:text-lg font-bold text-white">3. Usa una herramienta auxiliar ligera si...</h3>
              <p>Ya trabajas con tu gestoría (o te organizas con tus propias hojas de cálculo), no quieres pagar otra suscripción mensual ni aprender a usar un programa gigante, y tu único dolor real es perder horas cada trimestre pasando PDFs de proveedores y suministros a Excel.</p>
            </div>
          </div>

          <h2 class="text-xl sm:text-2xl font-bold text-white pt-4">Un punto importante sobre el control</h2>
          <p>Uno de los mayores frenos al probar cualquier herramienta nueva con facturas es el miedo a perder el control o a que un fallo automático pase desapercibido. Por eso una herramienta auxiliar funciona mejor cuando no actúa como una caja negra: vuelca los datos de tus PDFs a un Excel limpio para quitarte el tecleo repetitivo, y eres tú (o tu asesor) quien revisa el archivo final antes de darlo por bueno.</p>

          <p>Si estás justo en ese punto intermedio —demasiadas facturas para teclearlas a mano, pero sin ganas de pagar un ERP sobredimensionado—, puedes comprobar cómo funciona <a href="https://verifast.es/" class="text-emerald-400 underline hover:text-emerald-300 font-semibold">VeriFast</a> en menos de un minuto usando las facturas de ejemplo en portada, sin crear cuenta ni dejar tarjeta.</p>
"""


def _render_blog_index() -> str:
    main_html = f"""
    <main class="max-w-4xl mx-auto px-4 sm:px-6 py-12 space-y-10">
      <header class="text-center space-y-3 max-w-2xl mx-auto">
        <div class="inline-block px-3 py-1 rounded-full bg-emerald-500/10 border border-emerald-500/30 text-emerald-300 text-xs font-semibold">
          Blog · Guías prácticas para autónomos y gestorías
        </div>
        <h1 class="text-3xl sm:text-4xl font-extrabold tracking-tight text-white">Recursos sobre facturas recibidas y cierres trimestrales</h1>
        <p class="text-slate-400 text-sm sm:text-base">
          Artículos claros y directos para organizar tus facturas en PDF y preparar tu Libro Registro en Excel con estructura compatible AEAT.
        </p>
      </header>

      <section class="grid grid-cols-1 gap-5" aria-label="Listado de artículos">
        <article class="glass-card rounded-2xl p-6 sm:p-7 hover:border-emerald-500/50 transition">
          <div class="text-xs text-emerald-400 font-semibold mb-2">
            <time datetime="{BLOG_LASTMOD}">{BLOG_DATE_DISPLAY}</time>
          </div>
          <h2 class="text-xl sm:text-2xl font-bold text-white leading-snug">
            <a href="/blog/{ARTICLE_1_SLUG}" class="hover:text-emerald-400 transition">{ARTICLE_1_H1}</a>
          </h2>
          <p class="text-sm text-slate-300 mt-3 leading-relaxed">{ARTICLE_1_SUMMARY}</p>
          <a href="/blog/{ARTICLE_1_SLUG}" class="inline-block mt-4 text-sm font-semibold text-emerald-400 hover:text-emerald-300 transition">
            Leer artículo completo →
          </a>
        </article>

        <article class="glass-card rounded-2xl p-6 sm:p-7 hover:border-emerald-500/50 transition">
          <div class="text-xs text-emerald-400 font-semibold mb-2">
            <time datetime="{BLOG_LASTMOD}">{BLOG_DATE_DISPLAY}</time>
          </div>
          <h2 class="text-xl sm:text-2xl font-bold text-white leading-snug">
            <a href="/blog/{ARTICLE_2_SLUG}" class="hover:text-emerald-400 transition">{ARTICLE_2_H1}</a>
          </h2>
          <p class="text-sm text-slate-300 mt-3 leading-relaxed">{ARTICLE_2_SUMMARY}</p>
          <a href="/blog/{ARTICLE_2_SLUG}" class="inline-block mt-4 text-sm font-semibold text-emerald-400 hover:text-emerald-300 transition">
            Leer artículo completo →
          </a>
        </article>
      </section>

      <section class="bg-emerald-500/10 border border-emerald-500/30 rounded-2xl p-6 sm:p-8 text-center space-y-3">
        <h2 class="text-xl font-extrabold text-white">¿Quieres probar cómo convierte tus PDFs a Excel?</h2>
        <p class="text-sm text-slate-300 max-w-xl mx-auto">
          Abre la herramienta en portada y prueba al instante las facturas de ejemplo sin registrarte ni introducir tarjeta.
        </p>
        <a href="/" class="inline-block bg-emerald-500 hover:bg-emerald-400 text-slate-950 font-black px-7 py-3 rounded-xl text-sm shadow-lg shadow-emerald-500/20 transition">
          Ir al conversor PDF a Excel →
        </a>
      </section>
    </main>"""

    return _render_blog_shell(
        path="blog",
        meta_title="Blog de VeriFast | Guías para autónomos sobre facturas PDF y Excel",
        meta_desc="Artículos prácticos para autónomos en España sobre cómo organizar facturas recibidas en PDF y generar un Libro Registro en Excel con estructura compatible AEAT.",
        og_type="website",
        main_html=main_html,
    )


BLOG_ARTICLE_SLUGS = [
    f"blog/{ARTICLE_1_SLUG}",
    f"blog/{ARTICLE_2_SLUG}",
]

BLOG_PAGES = {
    "blog": _render_blog_index(),
    f"blog/{ARTICLE_1_SLUG}": _render_article_page(
        slug=ARTICLE_1_SLUG,
        meta_title="Cómo preparar tus facturas de gastos del 4T sin picar datos a mano | VeriFast",
        meta_desc="Método práctico para organizar tus facturas recibidas en PDF antes del cierre trimestral y pasarlas a un Libro Registro en Excel compatible AEAT sin errores.",
        h1=ARTICLE_1_H1,
        body_html=ARTICLE_1_BODY,
        related_slug=ARTICLE_2_SLUG,
        related_title=ARTICLE_2_H1,
        related_summary=ARTICLE_2_SUMMARY,
    ),
    f"blog/{ARTICLE_2_SLUG}": _render_article_page(
        slug=ARTICLE_2_SLUG,
        meta_title="Excel, ERP o herramienta ligera para registrar facturas recibidas | VeriFast",
        meta_desc="Comparativa real para autónomos en España: cuándo te compensa seguir con Excel, pagar un ERP mensual o usar una herramienta ligera para pasar PDFs a Excel.",
        h1=ARTICLE_2_H1,
        body_html=ARTICLE_2_BODY,
        related_slug=ARTICLE_1_SLUG,
        related_title=ARTICLE_1_H1,
        related_summary=ARTICLE_1_SUMMARY,
    ),
}
