# Estado

Negocio: Planillas Listas — plantillas Excel/Sheets en español, pago único, venta global.
Precios: Stock 7 · Finanzas 5 · Quincena 7 · Presupuestos 7 · Caja 5 · Agenda 7 · Emprendimiento 7 · Deudas 5 · Alquileres 9 · Pack (las 9) 19 USD.
Prioridad actual: VENDER. Cada 2 corridas, 1 debe ser de marketing (posts listos para publicar). Pausar productos nuevos hasta que haya ventas.
Ventas: ver motor/VENTAS.md (las carga el dueño).
Links de pago Hotmart: cargados en docs/config.js (2026-12-02). Productos nuevos (presupuestos, caja, agenda, emprendimiento, deudas, alquileres) pendientes de subir a Hotmart por el dueño.

## Log
- 2026-11-28: MVP creado: 3 planillas verificadas, landing, calculadora de precio de venta, motor diario.
- 2026-11-29: SEO: guía "Cómo llevar el control de stock en Excel" (docs/guia-control-de-stock-excel.html) + sitemap.
- 2026-11-30: Producto: planilla "Presupuestos y cotizaciones" (productos/presupuestos.xlsx) en build_products.py, verificada 0 errores. Falta cargarla en Hotmart.
- 2026-12-01: SEO: calculadora de sueldo por hora y quincena (docs/calculadora-sueldo-hora-quincena.html) + sitemap, CTA a Quincena.
- 2026-12-02: Producto: planilla "Control de caja diaria" (productos/caja.xlsx) en build_products.py, verificada 0 errores y probada con datos. Falta cargarla en Hotmart.
- 2026-12-03: SEO: guía "Cómo armar un presupuesto mensual personal" (docs/guia-presupuesto-mensual-personal.html) + sitemap, CTA a Finanzas.
- 2026-12-04: Producto: planilla "Agenda de turnos y clientes" (productos/agenda.xlsx) en build_products.py, verificada 0 errores. Falta cargarla en Hotmart.
- 2026-12-05: SEO: calculadora de punto de equilibrio (docs/calculadora-punto-de-equilibrio.html) + sitemap, CTA a Stock, verificada.
- 2026-12-06: Producto: planilla "Control de gastos de un emprendimiento" (productos/emprendimiento.xlsx) en build_products.py, verificada 0 errores y probada con datos. Falta cargarla en Hotmart.
- 2026-12-07: Mejora: revisado docs/sitemap.xml, ya tenía las 6 páginas públicas y valida; sin cambios.
- 2026-12-08: Producto: planilla "Planificador de deudas y cuotas" (productos/deudas.xlsx) en build_products.py, verificada 0 errores con datos de ejemplo (avalancha/bola de nieve). Falta cargarla en Hotmart.
- 2026-12-09: SEO: calculadora de cuotas e interés de tarjeta (docs/calculadora-cuotas-interes-tarjeta.html) + sitemap, CTA a Deudas ("Muy pronto" hasta tener link) y Pack, verificada.
- 2026-12-10: Producto: planilla "Gestión de alquileres" (productos/alquileres.xlsx) en build_products.py: propiedades, cobros con estado/atraso, ajustes y resumen con vencimientos; verificada 0 errores. Falta cargarla en Hotmart.
- 2026-12-11: Mejora: sección "Recursos gratis" en docs/index.html con links a las 5 guías/calculadoras, verificada (0 errores de consola).
- 2026-12-12: Mejora: calculadora-precio-venta.html unificada (canonical, og, CTA vía config.js → Stock), verificada 0 errores de consola. robots.txt ya existía.
- 2026-12-13: SEO: guía "Cómo calcular la rentabilidad de un emprendimiento" (docs/guia-rentabilidad-emprendimiento.html) + sitemap + link en index, CTA a Emprendimiento ("Muy pronto" hasta tener link) y Pack, verificada 0 errores.
- 2026-12-14: SEO: guía "Cómo calcular el ajuste del alquiler" con calculadora (docs/guia-ajuste-alquiler.html) + sitemap + link en index, CTA a Alquileres ("Muy pronto" hasta tener link) y Pack, verificada 0 errores.
- 2026-12-14: 6 planillas nuevas sumadas al index, pack pasa a 9 planillas USD 19, página afiliados.html (50%), links nuevos pendientes de Hotmart.
- 2026-12-14: Hotmart: creados 6 productos en borrador (portada, precio USD, página externa, afiliados 50%). Pack renombrado a 9 planillas, USD 19, afiliados 50%. FALTA que el dueño suba el archivo de cada uno y toque "Finalizar registro"; después pasar estos links a docs/config.js:
  presupuestos https://pay.hotmart.com/S108969763O · caja https://pay.hotmart.com/S108969864B · agenda https://pay.hotmart.com/R108969935K · emprendimiento https://pay.hotmart.com/P108969973E · deudas https://pay.hotmart.com/N108970020S · alquileres https://pay.hotmart.com/N108970066M
- 2026-12-15: Marketing: 7 posts listos en marketing/semana-01/ (PNG 1000x1500 + posts.md), solo productos con link activo y calculadoras; generador reutilizable tools/build_posts.py. Falta que el dueño los publique.
- 2026-12-16: Marketing: kit de afiliados en marketing/afiliados-kit/ (3 PNG: Pack, Stock, Finanzas + kit.md), generador tools/build_afiliados.py, verificado. Antes de repartirlo, el dueño debe: cargar el link `afiliados` (vacío en docs/config.js), confirmar en Hotmart 50% activo en Stock y Finanzas, y que el Pack entregue las 9 planillas.
- 2026-12-17: Marketing: 7 posts en marketing/semana-02/ (PNG + posts.md; 2 problema, 2 antes/después, 3 guías gratis), layouts nuevos en tools/build_posts.py, verificados. El post 3 (Quincena) queda en espera por un error abierto en ERRORES.md. Falta que el dueño los publique.
- 2026-12-18: Error: fórmula de Quincena independiente del idioma de Excel (TEXT mm/yyyy → MONTH/YEAR), recalculada 0 errores. Aviso del post 3 de semana-02 quitado. Falta que el dueño reemplace el xlsx en Hotmart (Quincena y Pack).
- 2026-12-20: Marketing: 7 posts en marketing/semana-03/ enfocados en el Pack (9 planillas USD 19, ahorro USD 40 vs sueltas) + problema Quincena, antes/después Finanzas y 2 calculadoras con CTA al Pack; visuales nuevos en tools/build_posts.py, verificados. Antes de publicar: confirmar que el Pack en Hotmart entrega las 9 planillas.
- 2026-12-21: SEO: calculadora de aguinaldo/SAC proporcional (docs/calculadora-aguinaldo.html) + sitemap + link en index, CTA a Quincena y Pack, verificada 0 errores (1.000.000 → 500.000; ingreso 1/10 → 250.000).
- 2026-12-21: archivos (ZIP + manual PDF) subidos y registro finalizado de las 6 planillas nuevas; pack con zip de 9 planillas; links cargados en docs/config.js. Hotmart revisa cada producto (15 min a 1 día).
- 2026-12-21: comisión de afiliados subida a 65% en los 10 productos.
- 2026-12-21: Google Search Console verificado + sitemap enviado. Pinterest 'Planillas Listas' creado y conectado a Metricool; tablero 'Planillas Excel para emprendedores' (id 286541663731044485); 1 pin publicado, 3 programados (22, 23, 24/12). Prioridad: 1 pin por día.
- 2026-12-21: el dueño pidió NO crear más planillas. El motor solo hace pines, SEO y mejoras chicas.
- 2026-12-22: kit de afiliados (marketing/afiliados-kit/kit.md) pasado de 50% a 65%. Falta el link `afiliados` en docs/config.js: Hotmart no abre desde el navegador de Claude (bloqueo por región), lo tiene que pasar el dueño.
- 2026-12-23: pin "Presupuestos" (¿Cuánto le cobrás al cliente?) diseñado, renderizado y sumado a docs/pines.html; programado en Pinterest (Metricool) para el 25/12 20:14.
- 2026-12-23: kit de afiliados (docs/kit-afiliados.html) con sección por producto; link de reclutamiento Hotmart en config.js. Premio: >USD 200/mes vendidos => 70% el mes siguiente (se aplica a mano en Hotmart, comisión personalizada).
- 2026-12-23: el dueño autorizó volver a crear planillas, correr todos los días y mejorar/cambiar sin pedir permiso (límites: no gastar, no tocar precios/links de pago, solo Pinterest).
- 2026-12-25: pin "Agenda" (Clientes que faltan y no avisan) programado 26/12 20:17. Planilla nueva ventas-instagram-whatsapp.xlsx (ventas_redes() en build_products.py), 0 errores; tarjeta "Próximamente" en index. Falta: dueño la sube a Hotmart y carga el link `ventas` en config.js + data-buy.
- 2026-12-26: pin "Deudas" (Salí de las deudas con un plan) programado 27/12 20:11. SEO: docs/guia-ventas-instagram-whatsapp-excel.html + sitemap + link en index (CTA a index#productos hasta que haya link de pago de ventas).
- 2026-12-27: pin "Alquileres" (¿Quién te debe el alquiler?) programado 28/12 20:13. SEO: docs/calculadora-margen-ganancia.html (margen vs markup, CTA a Stock y Pack) + sitemap + link en index, verificada (1000/1500 → 33,3% margen, 50% markup).
- 2026-12-28: pin "Stock" (Nunca más te quedes sin stock) programado 29/12 20:16. SEO: docs/calculadora-meta-ahorro.html (CTA Finanzas y Pack) + sitemap + link en index, verificada (1.200.000/12 → 100.000; con 200.000 → 83.333). BACKLOG +5.
- 2026-12-29: pin "Finanzas" (Tu plata ordenada en 2027) programado 30/12 20:12 → index#p-finanzas. Mejora: anclas #p-<producto> en cada tarjeta de index (con resaltado :target); pines.html y pinLinks apuntan a la ficha específica.
- 2026-12-30: pin "Quincena" (¿Cuánto le pagás a cada uno esta quincena?) programado 31/12 20:15 → index#p-quincena. SEO: docs/guia-sueldos-quincena-comisiones-excel.html + sitemap + link en index (CTA Quincena y Pack).
- 2026-12-31: pin "Pack" (Arrancá 2027 con todo tu negocio ordenado) programado 01/01 20:18 → index#p-pack. Planilla nueva metas-ahorro.xlsx (Planificador de Metas de Ahorro) en build_products.py, 0 errores; tarjeta "Próximamente" en index (#p-metas). Falta: dueño la sube a Hotmart y carga link `metas` en config.js + data-buy.
- 2027-01-01: pin "Cierre" (¿Cerró la caja o falta plata?) programado 02/01 20:14 → index#p-caja. SEO: docs/guia-metas-de-ahorro-excel.html (CTA a #p-metas y Finanzas) + sitemap + link en index.
- 2027-01-02: pin "Ajustes" (¿Cuándo aumenta el alquiler y cuánto?) programado 03/01 20:16 → index#p-alquileres. SEO: docs/guia-cierre-de-caja-excel.html (CTA #p-caja y Pack) + sitemap + link en index.
