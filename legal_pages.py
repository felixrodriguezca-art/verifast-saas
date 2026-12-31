"""
Páginas legales obligatorias (LSSI-CE, RGPD, LOPDGDD y Condiciones de Contratación) para VeriFast.es.
Incluyen <meta name="robots" content="noindex, nofollow, noarchive, nosnippet"> para proteger los datos
personales del titular frente a la indexación en buscadores (Google, Bing, etc.).
"""


def _render_legal_layout(slug: str, badge: str, title: str, updated_date: str, body_html: str) -> str:
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta name="robots" content="noindex, nofollow, noarchive, nosnippet" />
  <meta name="googlebot" content="noindex, nofollow, noarchive, nosnippet" />
  <title>{title} | VeriFast.es</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <style>body {{ font-family: 'Inter', sans-serif; }}</style>
</head>
<body class="bg-slate-950 text-slate-200 min-h-screen flex flex-col justify-between">
  <div>
    <header class="max-w-4xl mx-auto px-4 sm:px-6 py-5 flex items-center justify-between border-b border-slate-800/80">
      <a href="/" class="flex items-center gap-3">
        <div class="w-9 h-9 rounded-xl bg-emerald-500 flex items-center justify-center text-slate-950 font-black text-lg">V</div>
        <span class="font-extrabold text-lg tracking-tight text-white">VeriFast<span class="text-emerald-400">.es</span></span>
      </a>
      <a href="/" class="bg-slate-800 hover:bg-slate-700 text-slate-200 font-semibold px-4 py-2 rounded-lg text-xs sm:text-sm border border-slate-700 transition">
        ← Volver a la herramienta
      </a>
    </header>

    <main class="max-w-4xl mx-auto px-4 sm:px-6 py-10">
      <div class="mb-8 border-b border-slate-800 pb-6">
        <span class="inline-block px-2.5 py-1 rounded-full bg-emerald-500/10 border border-emerald-500/30 text-emerald-300 text-xs font-semibold mb-3">
          {badge}
        </span>
        <h1 class="text-2xl sm:text-4xl font-extrabold text-white">{title}</h1>
        <p class="text-xs text-slate-400 mt-2">Última actualización: {updated_date} · Sitio web: https://verifast.es</p>
      </div>

      <article class="space-y-6 text-sm text-slate-300 leading-relaxed">
        {body_html}
      </article>
    </main>
  </div>

  <footer class="border-t border-slate-900 py-8 px-4 text-center text-xs text-slate-500 space-y-3 mt-12">
    <div class="flex flex-wrap items-center justify-center gap-4 text-slate-400">
      <a href="/blog" class="hover:text-emerald-400 transition">Blog</a>
      <span>·</span>
      <a href="/aviso-legal" class="hover:text-emerald-400 transition">Aviso Legal</a>
      <span>·</span>
      <a href="/privacidad" class="hover:text-emerald-400 transition">Política de Privacidad</a>
      <span>·</span>
      <a href="/terminos" class="hover:text-emerald-400 transition">Términos y Condiciones</a>
      <span>·</span>
      <a href="/cookies" class="hover:text-emerald-400 transition">Política de Cookies</a>
      <span>·</span>
      <a href="mailto:info@verifast.es" class="hover:text-emerald-400 transition">Contacto: info@verifast.es</a>
    </div>
    <div>VeriFast.es © 2026 · España</div>
  </footer>
</body>
</html>"""


LEGAL_PAGES = {
    "aviso-legal": _render_legal_layout(
        slug="aviso-legal",
        badge="Ley 34/2002 (LSSI-CE)",
        title="Aviso Legal e Información General",
        updated_date="Diciembre 2026",
        body_html="""
        <section class="bg-slate-900/70 border border-slate-800 rounded-2xl p-6 space-y-2">
          <h2 class="text-lg font-bold text-white mb-2">1. Datos Identificativos del Titular (Art. 10 LSSI-CE)</h2>
          <p>En cumplimiento del deber de información recogido en el artículo 10 de la Ley 34/2002, de 11 de julio, de Servicios de la Sociedad de la Información y del Comercio Electrónico (LSSI-CE), se hacen constar los siguientes datos identificativos del prestador del servicio:</p>
          <ul class="space-y-1.5 pt-2 text-slate-200">
            <li><strong>Titular:</strong> Félix Rodríguez Carracedo (trabajador autónomo)</li>
            <li><strong>NIF:</strong> 53182398G</li>
            <li><strong>Domicilio:</strong> Vigo (Pontevedra), España. <span class="text-slate-400 italic">(Domicilio fiscal completo disponible en las facturas emitidas y bajo solicitud legítima a través del correo de contacto.)</span></li>
            <li><strong>Correo electrónico de contacto y soporte:</strong> <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a></li>
            <li><strong>Dominio / Sitio web:</strong> <a href="https://verifast.es" class="text-emerald-400 underline">https://verifast.es</a></li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">2. Objeto y Ámbito de Aplicación</h2>
          <p>El presente Aviso Legal regula el acceso, navegación y uso del sitio web <strong>https://verifast.es</strong>, que pone a disposición de autónomos, pymes y profesionales una herramienta informática web para la extracción automatizada de datos contables a partir de documentos PDF y la generación de libros registro en formato Excel (<code>.xlsx</code>).</p>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">3. Propiedad Intelectual e Industrial</h2>
          <p>El código fuente, diseño gráfico, algoritmos de análisis documental, estructura de plantillas OpenXML, textos e interfaz de usuario que conforman VeriFast.es son titularidad exclusiva de su creador y están protegidos por la legislación española e internacional sobre propiedad intelectual e industrial. Queda prohibida su reproducción, distribución, ingeniería inversa o comercialización no autorizada. Los documentos PDF subidos por el usuario y los archivos Excel resultantes pertenecen en todo momento de forma exclusiva al propio usuario.</p>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">4. Condiciones de Uso y Seguridad</h2>
          <p>El usuario se compromete a hacer un uso adecuado y lícito de la plataforma, absteniéndose de realizar ataques automatizados de denegación de servicio, vulneración de límites técnicos o subida de ficheros maliciosos.</p>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">5. Legislación Aplicable y Jurisdicción</h2>
          <p>Las relaciones establecidas entre el titular de VeriFast.es y los usuarios se regirán por la normativa española vigente. Para la resolución de cualquier controversia que pudiera derivarse del acceso o contratación profesional del servicio, las partes se someten a los Juzgados y Tribunales de la ciudad de Vigo (Pontevedra), salvo que por imperativo legal resulte aplicable otro fuero.</p>
        </section>
        """,
    ),
    "privacidad": _render_legal_layout(
        slug="privacidad",
        badge="RGPD (UE 2016/679) y LOPDGDD (LO 3/2018)",
        title="Política de Privacidad y Protección de Datos",
        updated_date="Diciembre 2026",
        body_html="""
        <section class="bg-emerald-500/10 border border-emerald-500/30 rounded-2xl p-6 space-y-2">
          <h2 class="text-lg font-bold text-emerald-300">Resumen Técnico de Privacidad ("Zero-Retention" y Cero IA Externa)</h2>
          <p><strong>VeriFast.es</strong> ha sido diseñado bajo el principio de privacidad desde el diseño (Art. 25 RGPD):</p>
          <ul class="list-disc pl-5 space-y-1 text-slate-200">
            <li><strong>Procesamiento propio en servidor de la UE (Frankfurt) sin APIs de IA de terceros:</strong> La lectura y extracción de datos de los PDFs se ejecuta íntegramente en nuestro propio servidor Python mediante la librería de código abierto <code>pypdf</code> y reglas deterministas propias. <strong>Jamás se envía ningún documento ni texto a OpenAI, Google Gemini ni servicios externos de OCR.</strong></li>
            <li><strong>Procesamiento efímero en Memoria RAM (Sin almacenamiento en disco ni base de datos):</strong> Los archivos PDF y los libros Excel generados se procesan exclusivamente en buffers de memoria volátil (<code>io.BytesIO</code>) y <strong>se destruyen de forma inmediata y automática</strong> en cuanto concluye la petición HTTP.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">1. Responsable del Tratamiento</h2>
          <p>En lo relativo a los datos de contacto de soporte y facturación de licencias contratadas en VeriFast.es, el Responsable del Tratamiento es:</p>
          <ul class="list-disc pl-5 space-y-1">
            <li><strong>Responsable:</strong> Félix Rodríguez Carracedo (NIF: 53182398G)</li>
            <li><strong>Localidad:</strong> Vigo (Pontevedra), España</li>
            <li><strong>Correo electrónico para privacidad y derechos RGPD:</strong> <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a></li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">2. Cláusula de Encargado del Tratamiento sobre Facturas Subidas (Art. 28 RGPD)</h2>
          <p>Cuando el usuario (autónomo, sociedad mercantil o gestoría, en su condición de <em>Responsable del Tratamiento</em>) utiliza VeriFast.es para procesar facturas recibidas que puedan contener datos personales de terceros (tales como nombres, NIFs o direcciones de sus proveedores o profesionales independientes), el titular de VeriFast.es actúa exclusivamente en calidad de <strong>Encargado del Tratamiento</strong> conforme al artículo 28 del RGPD, asumiendo las siguientes obligaciones contractuales:</p>
          <ul class="list-disc pl-5 space-y-1.5">
            <li><strong>Finalidad exclusiva:</strong> Tratar los datos contenidos en el documento únicamente siguiendo la instrucción técnica automatizada del usuario consistente en extraer los campos fiscales y devolver el archivo Excel (<code>.xlsx</code>) en esa misma respuesta web.</li>
            <li><strong>Ausencia de conservación (Supresión instantánea):</strong> No almacenar copias temporales en disco duro, no registrar el contenido de las facturas en logs ni bases de datos, y destruir los bytes en memoria RAM al finalizar los milisegundos de ejecución de la solicitud.</li>
            <li><strong>Confidencialidad y no cesión:</strong> No comunicar, ceder ni transferir el contenido de las facturas a ningún tercero, ni utilizarlo para entrenar modelos algorítmicos.</li>
            <li><strong>Seguridad técnica (Art. 32 RGPD):</strong> Todas las comunicaciones entre el navegador del usuario y el servidor viajan cifradas extremo a extremo mediante protocolo seguro HTTPS / TLS 1.3.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">3. Datos Tratados en la Navegación, Compras y Soporte</h2>
          <ul class="list-disc pl-5 space-y-1.5">
            <li><strong>Control técnico anti-abuso de la prueba gratuita (Interés legítimo, Art. 6.1.f RGPD):</strong> Para evitar el uso abusivo automatizado sin exigir registro de usuario, el servidor mantiene temporalmente en memoria RAM (sin base de datos ni escritura en disco) una huella hash irreversible (<code>SHA-256</code> truncado con sal criptográfica, sin guardar la IP en claro) asociada a un contador numérico (0 a 3) y una cookie técnica <code>vf_sid</code> (<code>HttpOnly</code>, duración 30 días).</li>
            <li><strong>Contratación de licencias Pro (Ejecución de contrato y obligación legal tributaria, Arts. 6.1.b y 6.1.c RGPD):</strong> Al adquirir un plan de pago, la pasarela <strong>Stripe</strong> recopila los datos necesarios para procesar el cobro y emitir el justificante o factura legal (email, importe, plan y datos fiscales). VeriFast.es nunca tiene acceso al número completo de tarjeta bancaria. Los registros contables de ventas se conservan durante los plazos legales exigidos por la normativa fiscal y mercantil española (4 a 6 años).</li>
            <li><strong>Comunicaciones de soporte (Art. 6.1.b/f RGPD):</strong> Si escribe a <code>info@verifast.es</code>, trataremos su dirección de correo y el contenido de su consulta únicamente para responderle y prestarle soporte técnico.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">4. Ubicación Europea del Servidor y Subencargados Técnicos</h2>
          <p>Para operar la infraestructura técnica con las máximas garantías de soberanía y protección de datos dentro del Espacio Económico Europeo (EEE), VeriFast.es utiliza los siguientes proveedores:</p>
          <ul class="list-disc pl-5 space-y-1.5">
            <li><strong>Alojamiento en la Unión Europea — Render Services, Inc. (Región Frankfurt, Alemania — EU Central):</strong> El servidor de producción de VeriFast.es corre físicamente en el centro de datos de <strong>Frankfurt (Alemania, Unión Europea)</strong>, garantizando que el procesamiento en memoria RAM de las facturas no sale del Espacio Económico Europeo, bajo acuerdo de procesamiento de datos (DPA) conforme al RGPD.</li>
            <li><strong>Stripe Payments Europe, Limited (Stripe):</strong> Entidad de pago regulada con sede en la Unión Europea (Dublín, Irlanda) y certificación de seguridad PCI-DSS Nivel 1, encargada del procesamiento de pagos y facturación.</li>
            <li><strong>Hostinger International Ltd.:</strong> Proveedor europeo (Chipre/Lituania, UE) de alojamiento del buzón de soporte corporativo <code>info@verifast.es</code>.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">5. Ejercicio de Derechos de Protección de Datos (ARCO / RGPD)</h2>
          <p>Cualquier interesado puede ejercer gratuitamente sus derechos de <strong>acceso, rectificación, supresión, oposición, limitación del tratamiento y portabilidad</strong> enviando una solicitud por correo electrónico a <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a> indicando el derecho que desea ejercer. Asimismo, tiene derecho a presentar una reclamación ante la autoridad de control competente en España: la <strong>Agencia Española de Protección de Datos (AEPD)</strong> a través de <a href="https://www.aepd.es" target="_blank" rel="noopener noreferrer" class="text-emerald-400 underline">www.aepd.es</a>.</p>
        </section>
        """,
    ),
    "terminos": _render_legal_layout(
        slug="terminos",
        badge="Condiciones Generales de Uso y Contratación",
        title="Términos y Condiciones del Servicio",
        updated_date="Diciembre 2026",
        body_html="""
        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">1. Aceptación de los Términos</h2>
          <p>El uso de la herramienta web <strong>VeriFast.es</strong> (tanto en su modalidad de prueba gratuita como mediante la adquisición de cualquiera de sus licencias Pro) implica la lectura y aceptación íntegra de los presentes Términos y Condiciones, así como de la <a href="/privacidad" class="text-emerald-400 underline">Política de Privacidad</a>. El servicio está dirigido fundamentalmente a profesionales autónomos, pymes, sociedades y gestorías administrativas o contables que actúan en el marco de su actividad económica o profesional.</p>
        </section>

        <section class="bg-amber-500/10 border border-amber-500/30 rounded-2xl p-6 space-y-2">
          <h2 class="text-lg font-bold text-amber-300">2. Exención Expresa de Responsabilidad Fiscal y Obligación de Revisión</h2>
          <p><strong>VeriFast.es es una herramienta informática auxiliar de productividad y automatización de datos, y NO presta servicios de asesoramiento fiscal, contable ni tributario.</strong></p>
          <ul class="list-disc pl-5 space-y-1.5 text-slate-200">
            <li><strong>Solo facturas recibidas (gastos):</strong> La herramienta no distingue facturas emitidas de facturas recibidas; todo PDF subido se registra como gasto. No deben subirse facturas de venta emitidas por el propio usuario.</li>
            <li>La extracción automática se basa en la capa de texto digital contenida en los archivos PDF mediante <code>pypdf</code>. Facturas escaneadas como imagen pura o fotos no pueden leerse. Facturas rectificativas, operaciones intracomunitarias, inversión del sujeto pasivo, recargo de equivalencia o gastos con deducibilidad parcial (ej. suministros de vivienda afecta o vehículos) requieren corrección manual en la tabla editable.</li>
            <li>Las cuentas contables (621–629), la referencia a las casillas 28 y 29 del Modelo 303 (operaciones interiores corrientes; bienes de inversión e intracomunitarias van aparte), el resumen de retenciones (revisar Modelo 111 en profesionales o Modelo 115 en alquileres) y el total de gastos del trimestre para el Modelo 130 (que es acumulado desde el 1 de enero) son exclusivamente orientativos.</li>
            <li><strong>El usuario (o su asesoría/gestoría colegiada) es el único y exclusivo responsable de comprobar, editar si procede y verificar la exactitud de todos los NIFs, fechas, bases imponibles, tipos impositivos, retenciones y criterios de deducibilidad fiscal</strong> antes de presentar cualquier autoliquidación o declaración ante la Agencia Estatal de Administración Tributaria (AEAT — Modelos 303, 130, 111, 115, 390 u otros).</li>
            <li>El titular de VeriFast.es no asume responsabilidad alguna por errores declarativos, recargos, liquidaciones paralelas o sanciones tributarias derivadas del uso de datos volcados sin la debida supervisión del obligado tributario.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">3. Planes, Precios e Impuestos</h2>
          <p>Todos los precios publicados en VeriFast.es se expresan en euros (€) e <strong>incluyen el IVA aplicable (precio final cerrado sin recargos adicionales en pasarela)</strong>. <strong>Todos los planes son de pago único sin renovación automática: al finalizar el periodo decides tú si quieres volver a activarlo.</strong></p>
          <ul class="list-disc pl-5 space-y-1.5">
            <li><strong>Muestra Gratuita (0,00 €):</strong> Permite procesar hasta 3 facturas reales recibidas en PDF y descargar 1 archivo Excel Libro Registro (<code>.xlsx</code>) de muestra limitado a 3 registros para evaluar íntegramente la herramienta antes de comprar.</li>
            <li><strong>Pase Trimestral Express (19,00 € IVA incluido):</strong> <strong>Pago único sin renovación automática.</strong> Habilita el procesamiento de hasta 150 facturas PDF recibidas y la exportación completa a Excel Libro Registro (estructura compatible AEAT) durante un trimestre (90 días).</li>
            <li><strong>Licencia Autónomo Pro Anual (49,00 € IVA incluido):</strong> <strong>Pago único sin renovación automática.</strong> Licencia anual (12 meses) para un autónomo o pyme con procesamiento ilimitado de facturas PDF recibidas y exportación a Excel Libro Registro (estructura compatible AEAT).</li>
            <li><strong>Licencia Gestoría / Agencia Multi-NIF (99,00 € IVA incluido):</strong> <strong>Pago único sin renovación automática.</strong> Licencia anual (12 meses) para despachos, gestorías o titulares con múltiples sociedades/NIFs ilimitados y soporte prioritario en <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a>.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">4. Activación Digital, Garantía Técnica y Reembolsos</h2>
          <ul class="list-disc pl-5 space-y-1.5">
            <li><strong>Entrega inmediata:</strong> Tras completarse el pago seguro en Stripe, el sistema redirige automáticamente al usuario desbloqueando al instante las funciones Pro en su navegador y facilitando su clave de licencia.</li>
            <li><strong>Garantía técnica de 7 días:</strong> Si el comprador experimentara cualquier incidencia técnica verificable imputable a la plataforma que impida la descarga o el funcionamiento del servicio contratado y esta no pudiera solucionarse por el soporte técnico en un plazo razonable, podrá solicitar el <strong>reembolso íntegro del 100 % del pago</strong> escribiendo a <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a> dentro de los 7 días naturales siguientes a la compra.</li>
            <li><strong>Prueba previa y solicitudes de desistimiento:</strong> VeriFast.es está orientado a autónomos, pymes y gestorías en el marco de su actividad profesional (contratación B2B) y ofrece una prueba gratuita funcional con 3 facturas antes de cualquier pago. Para cualquier consulta o solicitud relacionada con devoluciones o desistimiento conforme a la normativa aplicable, el comprador puede escribir directamente a <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a>.</li>
          </ul>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">5. Disponibilidad y Atención al Cliente</h2>
          <p>El titular procura mantener la plataforma operativa las 24 horas del día, reservándose la facultad de realizar breves tareas de mantenimiento o mejora. Cualquier consulta o solicitud de soporte será atendida por correo electrónico en <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a>.</p>
        </section>
        """,
    ),
    "cookies": _render_legal_layout(
        slug="cookies",
        badge="Art. 22.2 LSSI-CE · Guía de Cookies AEPD",
        title="Política de Cookies Técnicas",
        updated_date="Diciembre 2026",
        body_html="""
        <section class="bg-slate-900/70 border border-slate-800 rounded-2xl p-6 space-y-2">
          <h2 class="text-lg font-bold text-emerald-400">Sitio Web Libre de Cookies Publicitarias y de Rastreo</h2>
          <p>En <strong>VeriFast.es</strong> respetamos tu privacidad y tu tiempo: <strong>NO utilizamos cookies publicitarias, ni cookies analíticas de terceros (como Google Analytics), ni píxeles de seguimiento de redes sociales.</strong></p>
          <p>Por este motivo, y en virtud de la excepción prevista en el <strong>artículo 22.2 (párrafo segundo) de la Ley 34/2002 (LSSI-CE)</strong> y las directrices de la Agencia Española de Protección de Datos (AEPD), este sitio web está legalmente exento de mostrar banners emergentes intrusivos de consentimiento de cookies.</p>
        </section>

        <section class="space-y-3">
          <h2 class="text-lg font-bold text-white">Detalle de Cookies y Almacenamiento Local Estríctamente Necesarios</h2>
          <p>Únicamente empleamos los siguientes elementos técnicos propios, indispensables para el funcionamiento básico de la aplicación solicitada por el usuario:</p>

          <div class="overflow-x-auto border border-slate-800 rounded-xl">
            <table class="w-full text-left border-collapse text-xs sm:text-sm">
              <thead>
                <tr class="bg-slate-900 text-slate-300 border-b border-slate-800">
                  <th class="py-3 px-4">Nombre</th>
                  <th class="py-3 px-4">Tipo / Titular</th>
                  <th class="py-3 px-4">Duración</th>
                  <th class="py-3 px-4">Finalidad Técnica Estricta</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-800">
                <tr>
                  <td class="py-3 px-4 font-mono text-emerald-400">vf_sid</td>
                  <td class="py-3 px-4">Cookie HTTP (<code>HttpOnly</code>, propia)</td>
                  <td class="py-3 px-4">30 días</td>
                  <td class="py-3 px-4">Identificador técnico aleatorio usado junto con un hash SHA-256 truncado y con sal en memoria RAM temporal para gestionar el límite de las 3 facturas de prueba gratuita sin obligar al usuario a registrarse.</td>
                </tr>
                <tr>
                  <td class="py-3 px-4 font-mono text-emerald-400">vf_session</td>
                  <td class="py-3 px-4">Cookie HTTP firmada con HMAC-SHA256 (<code>HttpOnly</code>, <code>Secure</code>, <code>SameSite=Lax</code>, propia)</td>
                  <td class="py-3 px-4">Hasta 90 días (pase trimestral) o 12 meses (licencias anuales), según caducidad de la licencia</td>
                  <td class="py-3 px-4">Mantiene de forma segura y verificada en el servidor la sesión activa de una licencia contratada (tras el retorno de Stripe o alta manual), sin guardar claves en <code>localStorage</code>.</td>
                </tr>
              </tbody>
            </table>
          </div>
          <p class="text-xs text-slate-400 pt-1">Nota: Cuando el usuario pulsa voluntariamente en el botón de pago y es redirigido a la pasarela externa de <strong>Stripe</strong> (<code>buy.stripe.com</code>), dicha pasarela aplica sus propias cookies técnicas de prevención de fraude bancario conforme a la política de privacidad de Stripe.</p>
        </section>

        <section class="space-y-2">
          <h2 class="text-lg font-bold text-white">Cómo borrar o desactivar las cookies desde tu navegador</h2>
          <p>El usuario puede eliminar en cualquier momento las cookies desde los ajustes de privacidad de su navegador (Chrome, Firefox, Safari o Edge) o pulsar "Cerrar sesión" en la portada. Si borras las cookies tras activar una licencia con Stripe, puedes recuperar tu acceso reabriendo tu enlace de retorno de Stripe o escribiendo a <a href="mailto:info@verifast.es" class="text-emerald-400 underline">info@verifast.es</a>.</p>
        </section>
        """,
    ),
}

