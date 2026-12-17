# Errores abiertos
- 2026-12-17 Quincena (producto a la venta): la columna Quincena de 'Registro diario' usa TEXT(A,"mm/yyyy") (tools/build_products.py, def quincena). En Excel con configuración regional en español el código de año suele ser "aaaa", así que puede devolver "01/yyyy" y la Liquidación daría 0. Detectado leyendo la fórmula, sin probar en Excel en español. Arreglo: TEXT(MONTH(A),"00")&"/"&YEAR(A). Después: recalcular con datos, mandar el xlsx al dueño para reemplazarlo en Hotmart (Quincena y Pack) y sacar el aviso del post 3 de marketing/semana-02/posts.md.

# Resueltos
