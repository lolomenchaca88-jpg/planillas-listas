"""Genera las 3 imágenes del kit de afiliados (HTML + Playwright).

Uso: python3 tools/build_afiliados.py
Escribe en marketing/afiliados-kit/: feed-pack.png (1080x1080), historia-stock.png (1080x1920,
250 px libres arriba y abajo) y pinterest-finanzas.png (1000x1500).
Los precios y links se leen de motor/ESTADO.md y docs/config.js: solo se usan productos con link activo.
Los números de los ejemplos se calculan acá. El CTA es genérico: sirve a cualquier afiliado.
"""
import html
import re
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "marketing" / "afiliados-kit"
E = html.escape


def num(n, dec=0):
    s = f"{abs(n):,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if n < 0 and round(n, dec) != 0 else "") + s


def money(n):
    return "$ " + num(n)


def pct(x):
    return num(x, 1) + "%"


# ---------- datos reales ----------
def precios():
    txt = (ROOT / "motor" / "ESTADO.md").read_text(encoding="utf-8")
    linea = next(l for l in txt.splitlines() if l.startswith("Precios"))
    p = {}
    for k, v in re.findall(r"(\w+)(?: \(las 9\))? (\d+)", linea.split(":", 1)[1]):
        p[k.lower()] = int(v)
    return p


def links_activos():
    js = (ROOT / "docs" / "config.js").read_text(encoding="utf-8")
    return {k for k, v in re.findall(r'(\w+):\s*"(https?://[^"]+)"', js)}


PRECIO = precios()
ACTIVOS = links_activos()
for k in ("pack", "stock", "finanzas"):
    assert k in ACTIVOS, f"{k} no tiene link de pago activo"
    assert k in PRECIO, f"{k} sin precio en ESTADO.md"

NOMBRES9 = ["Stock y ventas", "Finanzas personales", "Pagos por quincena", "Presupuestos y cotizaciones",
            "Caja diaria", "Agenda de turnos", "Gastos de emprendimiento", "Deudas y cuotas", "Alquileres"]

CSS = """
:root{--v:#1f7a4d;--vd:#165a38;--vdd:#0f3f28;--vc:#e8f5ee;--y:#ffd84d;--t:#1b1b1b;--g:#5f6b64;--r:#c0392b;--yc:#fff3c4;--crema:#fbf7ec}
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:Inter,system-ui,sans-serif;color:var(--t);-webkit-font-smoothing:antialiased;overflow:hidden}
h1{font-weight:900;letter-spacing:-2px;line-height:1.03}
.ej{display:inline-block;font-size:20px;font-weight:800;letter-spacing:1.5px;text-transform:uppercase;padding:4px 14px;border-radius:8px;background:var(--yc);color:#7a5b00}
.cta{display:inline-block;font-weight:800;border-radius:999px;background:var(--y);color:var(--t)}
.card{background:#fff;border-radius:24px;border:2px solid #dcebe2;box-shadow:0 10px 30px rgba(31,122,77,.12);overflow:hidden}
.pill{display:inline-block;font-weight:800;font-size:21px;padding:4px 14px;border-radius:999px}
.ok{background:#d6eedf;color:var(--vd)}.rep{background:var(--yc);color:#7a5b00}.sin{background:#fde4e1;color:var(--r)}
table{border-collapse:collapse;width:100%}
th{font-size:20px;font-weight:800;text-transform:uppercase;letter-spacing:.5px;text-align:left;padding:14px 14px;background:var(--vc);color:var(--vd)}
td{font-size:27px;font-weight:600;padding:15px 14px;border-top:2px solid #eef3f0}
.r{text-align:right}
.f{font-size:22px;font-weight:700}
"""


def doc(w, h, body, extra=""):
    return (f'<!doctype html><html lang="es"><head><meta charset="utf-8"><style>{CSS}'
            f'html,body{{width:{w}px;height:{h}px}}{extra}</style></head><body>{body}</body></html>')


# ---------- 1) Feed 1080x1080: Pack ----------
def feed_pack():
    chips = "".join(f'<div class="chip"><span>{i+1}</span>{E(n)}</div>' for i, n in enumerate(NOMBRES9))
    css = """
body{background:var(--vdd);color:#fff;padding:64px 70px;display:flex;flex-direction:column}
.k{font-size:30px;font-weight:700;color:var(--y);letter-spacing:.3px}
h1{font-size:104px;margin-top:12px}
h1 em{font-style:normal;color:var(--y)}
.sub{font-size:31px;font-weight:600;opacity:.92;margin-top:18px}
.grid{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-top:34px}
.chip{background:rgba(255,255,255,.1);border:2px solid rgba(255,255,255,.18);border-radius:18px;padding:16px 16px;font-size:25px;font-weight:700;line-height:1.15;display:flex;gap:12px;align-items:center;min-height:92px}
.chip span{flex:none;width:36px;height:36px;border-radius:50%;background:var(--y);color:var(--t);font-weight:900;font-size:22px;display:flex;align-items:center;justify-content:center}
.bot{margin-top:auto;display:flex;align-items:flex-end;justify-content:space-between}
.pr small{display:block;font-size:26px;font-weight:700;opacity:.9}
.pr b{font-size:112px;font-weight:900;letter-spacing:-3px;line-height:1;color:var(--y)}
.pr b i{font-style:normal;font-size:46px;letter-spacing:0;margin-right:8px}
.bot .cta{font-size:32px;padding:18px 34px}
"""
    body = f"""<div class="k">Excel y Google Sheets · en español</div>
<h1>9 planillas <em>listas para usar</em></h1>
<div class="sub">Stock, caja, sueldos, deudas, alquileres y más. Todo se calcula solo.</div>
<div class="grid">{chips}</div>
<div class="bot"><div class="pr"><small>Pack completo · pago único</small><b><i>USD</i>{PRECIO['pack']}</b></div>
<span class="cta">Link en la descripción</span></div>"""
    return doc(1080, 1080, body, css)


# ---------- 2) Historia 1080x1920: Stock (250 px libres arriba y abajo) ----------
def historia_stock():
    prods = [("Remera lisa", 20, 14, 6, 8, 9000, 5400), ("Taza blanca", 30, 0, 27, 5, 4000, 2200),
             ("Gorra negra", 12, 8, 20, 5, 7000, 3800)]
    rows, valor = "", 0
    for n, ini, comp, vent, minimo, precio, costo in prods:
        actual = ini + comp - vent
        margen = (precio - costo) / precio * 100
        est = ('<span class="pill sin">SIN STOCK</span>' if actual <= 0 else
               '<span class="pill rep">REPONER</span>' if actual <= minimo else '<span class="pill ok">OK</span>')
        valor += actual * costo
        rows += (f'<tr><td>{E(n)}</td><td class="r">{pct(margen)}</td><td class="r"><b>{actual}</b></td><td>{est}</td></tr>')
    n, ini, comp, vent, minimo, precio, costo = prods[0]
    cant = 3
    total = cant * precio
    gan = total - cant * costo
    css = """
body{background:var(--crema)}
.safe{position:absolute;left:0;right:0;top:250px;bottom:250px;padding:0 64px;display:flex;flex-direction:column;justify-content:space-between}
.tag{display:inline-block;background:var(--v);color:#fff;font-weight:800;font-size:30px;padding:12px 28px;border-radius:999px}
h1{font-size:118px;margin-top:22px;color:var(--vdd)}
h1 em{font-style:normal;display:inline-block;line-height:1;background:var(--y);padding:0 12px 10px;margin-top:14px;border-radius:12px}
.lead{font-size:38px;font-weight:600;line-height:1.25;margin-top:20px;color:#333}
.hd{display:flex;justify-content:space-between;align-items:center;margin-bottom:14px;font-size:27px;font-weight:800;color:var(--vd)}
.venta{margin-top:18px;padding:22px 28px;font-size:28px;font-weight:600;line-height:1.4}
.pts{list-style:none;display:flex;flex-direction:column;gap:14px}
.pts li{display:flex;gap:18px;font-size:34px;font-weight:700;line-height:1.2;align-items:flex-start}
.ck{flex:none;width:44px;height:44px;border-radius:50%;background:var(--v);color:#fff;font-weight:900;font-size:28px;display:flex;align-items:center;justify-content:center}
.pie{display:flex;align-items:center;justify-content:space-between;background:var(--vdd);color:#fff;border-radius:28px;padding:26px 34px}
.pie .p{font-size:30px;font-weight:700;line-height:1.2}.pie .p b{display:block;font-size:68px;color:var(--y);font-weight:900;letter-spacing:-2px}
.pie .cta{font-size:30px;padding:16px 28px}
"""
    body = f"""<div class="safe">
<div><span class="tag">Planilla de Excel</span><h1>Tu stock, sin <em>cuentas a mano</em></h1>
<div class="lead">Control de Stock y Ventas: sabés qué tenés, qué reponer y cuánto ganás.</div></div>
<div><div class="hd"><span>Hoja Productos</span><span class="ej">Ejemplo</span></div>
<div class="card"><table><tr><th>Producto</th><th class="r">Margen</th><th class="r">Stock</th><th>Estado</th></tr>{rows}
<tr><td colspan="4" style="background:var(--vc);font-size:24px">Valor del stock: <b>{money(valor)}</b></td></tr></table></div>
<div class="card venta">Una venta: {cant} × {E(n)} a {money(precio)} = <b>{money(total)}</b><br>Ganancia: <b style="color:var(--v)">{money(gan)}</b></div></div>
<ul class="pts"><li><span class="ck">✓</span>Alertas de reposición</li><li><span class="ck">✓</span>Ganancia por venta y margen por producto</li><li><span class="ck">✓</span>Resumen mensual de ventas y compras</li></ul>
<div class="pie"><div class="p">Excel y Google Sheets<br>Pago único<b>USD {PRECIO['stock']}</b></div><span class="cta">Tocá el link</span></div>
</div>"""
    return doc(1080, 1920, body, css)


# ---------- 3) Pinterest 1000x1500: Finanzas ----------
def pinterest_finanzas():
    cats = [("Alquiler", 300000, 300000), ("Supermercado", 180000, 150000), ("Transporte", 60000, 80000), ("Salidas", 90000, 60000)]
    ing = 700000
    gastos = sum(g for _, g, _ in cats)
    queda = ing - gastos
    ahorro = queda / ing * 100
    mx = max(max(g, p) for _, g, p in cats)
    bars = ""
    for n, g, p in cats:
        over = g > p
        col = "var(--r)" if over else "var(--v)"
        est = '<span class="pill sin">TE PASASTE</span>' if over else '<span class="pill ok">OK</span>'
        bars += f"""<div class="bar"><div class="bl"><span>{E(n)}</span>{est}</div>
<div class="tr"><div style="width:{g/mx*100:.1f}%;background:{col}"></div><i style="left:min({p/mx*100:.1f}%,calc(100% - 4px))"></i></div>
<div class="bs">Gastado {money(g)} · Presupuesto {money(p)}</div></div>"""
    css = """
body{background:var(--vc);display:flex;flex-direction:column}
.top{padding:56px 64px 28px}
.badge{display:inline-block;background:var(--y);font-weight:800;font-size:30px;padding:11px 26px;border-radius:999px}
h1{font-size:92px;margin-top:22px;color:var(--vdd)}
h1 em{font-style:normal;color:var(--v)}
.lead{font-size:33px;font-weight:600;margin-top:16px;color:#333;line-height:1.25}
.mid{padding:0 64px;flex:1;display:flex;flex-direction:column;gap:16px}
.hd{display:flex;justify-content:space-between;align-items:center;font-size:26px;font-weight:800;color:var(--vd)}
.tiles{display:flex;gap:12px}
.tile{flex:1;border-radius:20px;padding:12px 16px 14px;background:#fff}
.tile div{font-size:21px;font-weight:700;color:var(--g)}.tile b{display:block;font-size:30px;font-weight:900;margin-top:2px}
.tile.a{background:var(--v);color:#fff}.tile.a div{color:#fff}.tile.y{background:var(--y)}.tile.y div{color:var(--t)}
.bar{padding:11px 22px;border-top:2px solid #eef3f0}.bar:first-child{border-top:0}
.bl{display:flex;justify-content:space-between;align-items:center;font-size:27px;font-weight:700}
.tr{position:relative;height:16px;background:#eef3f0;border-radius:8px;margin:9px 0 5px}
.tr div{height:100%;border-radius:8px}.tr i{position:absolute;top:-6px;width:4px;height:28px;background:var(--t);border-radius:2px}
.bs{font-size:21px;color:var(--g);font-weight:600}
.leg{padding:9px 22px;background:var(--vc);font-size:20px;font-weight:600;color:var(--vd)}
.pts{list-style:none;display:flex;flex-direction:column;gap:10px;padding:6px 0}
.pts li{display:flex;gap:16px;font-size:31px;font-weight:700;align-items:center}
.ck{flex:none;width:40px;height:40px;border-radius:50%;background:var(--v);color:#fff;font-weight:900;font-size:26px;display:flex;align-items:center;justify-content:center}
.foot{margin-top:18px;background:var(--vdd);color:#fff;display:flex;align-items:center;justify-content:space-between;padding:0 64px;height:150px}
.foot .p{font-size:27px;font-weight:700;line-height:1.15}.foot .p b{display:block;font-size:64px;color:var(--y);font-weight:900;letter-spacing:-2px}
.foot .cta{font-size:28px;padding:16px 26px}
"""
    body = f"""<div class="top"><span class="badge">Planilla de Excel · Google Sheets</span>
<h1>¿A dónde se fue <em>la plata</em> este mes?</h1>
<div class="lead">Anotás ingresos y gastos, y la planilla te dice cuánto te queda.</div></div>
<div class="mid"><div class="hd"><span>Tablero del mes</span><span class="ej">Ejemplo</span></div>
<div class="tiles"><div class="tile"><div>Ingresos</div><b>{money(ing)}</b></div><div class="tile"><div>Gastos</div><b>{money(gastos)}</b></div>
<div class="tile a"><div>Te queda</div><b>{money(queda)}</b></div><div class="tile y"><div>% ahorrado</div><b>{pct(ahorro)}</b></div></div>
<div class="card">{bars}<div class="leg">Barra = gastado · Raya negra = presupuesto</div></div>
<ul class="pts"><li><span class="ck">✓</span>Alerta "te pasaste" por categoría</li><li><span class="ck">✓</span>Gráfico de gasto vs presupuesto</li><li><span class="ck">✓</span>% de ahorro automático</li></ul></div>
<div class="foot"><div class="p">Pago único<b>USD {PRECIO['finanzas']}</b></div><span class="cta">Link en la descripción</span></div>"""
    return doc(1000, 1500, body, css)


JOBS = [("feed-pack.png", 1080, 1080, feed_pack), ("historia-stock.png", 1080, 1920, historia_stock),
        ("pinterest-finanzas.png", 1000, 1500, pinterest_finanzas)]


def main():
    from playwright.sync_api import sync_playwright
    OUT.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.mkdtemp(prefix="afil_html_"))
    problems = []
    with sync_playwright() as pw:
        br = pw.chromium.launch()
        for name, w, h, fn in JOBS:
            pg = br.new_page(viewport={"width": w, "height": h}, device_scale_factor=1)
            f = tmp / (Path(name).stem + ".html")
            f.write_text(fn(), encoding="utf-8")
            pg.goto(f.as_uri())
            pg.wait_for_timeout(150)
            bad = pg.evaluate("""() => {
              const bad = [];
              const b = document.body;
              if (b.scrollHeight > b.clientHeight + 1) bad.push('desborda alto: ' + b.scrollHeight);
              document.querySelectorAll('body *').forEach(e => {
                if (e.scrollWidth > e.clientWidth + 1 && getComputedStyle(e).display !== 'inline' && e.clientWidth > 0)
                  bad.push('ancho: ' + e.className + ' ' + e.textContent.slice(0, 30));
              });
              return bad;
            }""")
            if name.startswith("historia"):
                r = pg.evaluate("""() => { const s = document.querySelector('.safe').getBoundingClientRect();
                  const l = [...document.querySelectorAll('.safe > *')].map(e => e.getBoundingClientRect());
                  return {top: Math.min(...l.map(x => x.top)), bottom: Math.max(...l.map(x => x.bottom)), s: [s.top, s.bottom]}; }""")
                if r["top"] < 250 or r["bottom"] > 1670:
                    bad.append(f"fuera de zona segura {r}")
            if bad:
                problems.append((name, bad))
            pg.screenshot(path=str(OUT / name), clip={"x": 0, "y": 0, "width": w, "height": h})
            print("ok", name, w, h)
            pg.close()
        br.close()
    for f, b in problems:
        print("PROBLEMA", f, b)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
