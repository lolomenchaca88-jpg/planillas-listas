"""Genera los posts (PNG 1000x1500) de Planillas Listas con HTML + Playwright.

Uso: python3 tools/build_posts.py marketing/semana-01
Lee <carpeta>/posts.json (textos y datos de ejemplo) y escribe los PNG en la misma carpeta.
Todos los números de los visuales se calculan acá a partir de los datos de entrada,
así la aritmética de los ejemplos siempre cierra. Para otra semana: copiar posts.json y editar.
"""
import html
import json
import math
import sys
import tempfile
from pathlib import Path

W, H = 1000, 1500
E = html.escape


# ---------- formato es-AR ----------
def num(n, dec=0):
    s = f"{abs(n):,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if n < 0 and round(n, dec) != 0 else "") + s


def money(n, dec=0):
    return "$ " + num(n, dec)


def pct(x, dec=1):
    return num(x, dec) + "%"


# ---------- CSS ----------
CSS = """
:root{--v:#1f7a4d;--vd:#165a38;--vc:#e8f5ee;--y:#ffd84d;--t:#1b1b1b;--g:#666;--r:#c0392b;--rc:#fde4e1;--yc:#fff3c4}
*{box-sizing:border-box;margin:0;padding:0}
html,body{width:1000px;height:1500px;overflow:hidden}
body{font-family:Inter,system-ui,sans-serif;color:var(--t);-webkit-font-smoothing:antialiased}
.post{width:1000px;height:1500px;display:flex;flex-direction:column;overflow:hidden}
.pad{padding-left:64px;padding-right:64px}
.badge{display:inline-block;font-weight:800;font-size:32px;padding:12px 28px;border-radius:999px;background:var(--y);color:var(--t);letter-spacing:.2px}
.kicker{font-size:30px;font-weight:600}
h1{font-weight:900;letter-spacing:-2px;line-height:1.04}
.ej{display:inline-block;font-size:22px;font-weight:800;letter-spacing:1.5px;text-transform:uppercase;padding:5px 16px;border-radius:8px;background:var(--yc);color:#7a5b00}
.card{background:#fff;border-radius:26px;border:2px solid #dcebe2;box-shadow:0 10px 30px rgba(31,122,77,.12);overflow:hidden}
.pts{list-style:none;display:flex;flex-direction:column;gap:14px}
.pts li{display:flex;gap:20px;align-items:flex-start;font-size:34px;font-weight:600;line-height:1.2}
.pts .ck{flex:none;width:46px;height:46px;border-radius:50%;background:var(--v);color:#fff;font-size:30px;font-weight:900;display:flex;align-items:center;justify-content:center;margin-top:1px}
.foot{display:flex;align-items:center;justify-content:space-between;padding:0 64px;height:92px;flex:none}
.foot .brand{font-weight:900;font-size:36px;letter-spacing:-.5px}
.foot .url{font-weight:700;font-size:25px}
.pill{display:inline-block;font-weight:800;font-size:22px;padding:5px 14px;border-radius:999px}
.ok{background:#d6eedf;color:var(--vd)}.rep{background:var(--yc);color:#7a5b00}.sin{background:var(--rc);color:var(--r)}
table{border-collapse:collapse;width:100%}
th{font-size:21px;font-weight:800;text-transform:uppercase;letter-spacing:.5px;text-align:left;padding:16px 14px;background:var(--vc);color:var(--vd)}
td{font-size:27px;font-weight:600;padding:16px 14px;border-top:2px solid #eef3f0}
.r{text-align:right}
/* layout producto */
.producto .top{background:var(--v);color:#fff;padding:48px 64px 44px}
.producto .top .kicker{margin-top:18px;opacity:.92}
.producto h1{font-size:94px;margin-top:10px}
.producto .mid{flex:1;background:#fff;display:flex;flex-direction:column;justify-content:space-between;padding:34px 64px 32px;gap:24px}
.producto .vis{flex:1;display:flex;flex-direction:column;justify-content:space-between;gap:16px}
.producto .foot{background:var(--v);color:#fff}
.producto .foot .url{opacity:.95}
/* layout calculadora */
.calculadora{background:var(--vc)}
.calculadora .top{padding:46px 64px 0}
.calculadora .kick{display:flex;align-items:center;gap:20px;margin-bottom:18px}
.calculadora .kicker{color:var(--vd);font-weight:800}
.calculadora h1{font-size:88px;color:var(--t)}
.calculadora .vis{flex:1;display:flex;flex-direction:column;justify-content:space-between;gap:14px;padding:26px 64px 20px}
.calculadora .cards3{display:flex;gap:18px;padding:0 64px 28px}
.calculadora .c3{flex:1;background:#fff;border-radius:22px;padding:16px 20px 18px;font-size:28px;font-weight:700;line-height:1.2;border-bottom:8px solid var(--v)}
.calculadora .c3 b{display:block;font-size:34px;color:var(--v);margin-bottom:2px;font-weight:900}
.calculadora .foot{background:var(--t);color:#fff}
.calculadora .foot .brand{color:var(--y)}
.calculadora .note{font-size:22px;color:var(--g);font-weight:600}
.inrow{display:flex;justify-content:space-between;align-items:center;padding:12px 24px;border-top:2px solid #eef3f0;font-size:27px;font-weight:600}
.inrow:first-child{border-top:0}
.inrow .lab{color:#444}
.inrow .val{font-weight:800;background:var(--yc);padding:6px 18px;border-radius:10px;min-width:150px;text-align:right}
.res{background:var(--v);color:#fff;border-radius:26px;padding:24px 34px}
.res .lab{font-size:25px;font-weight:700;opacity:.9}
.res .big{font-size:76px;font-weight:900;letter-spacing:-2px;line-height:1.05}
.res .sm{font-size:27px;font-weight:600;margin-top:8px}
.res .sm b{font-weight:800}
.resrow{display:flex;justify-content:space-between;align-items:baseline;padding:9px 0;border-top:2px solid rgba(255,255,255,.25);font-size:27px;font-weight:600}
.resrow b{font-size:32px;font-weight:900}
.hd{display:flex;align-items:center;justify-content:space-between;padding:0 4px}
.hd .t{font-size:26px;font-weight:800;color:var(--vd)}
"""


# ---------- visuales ----------
def v_stock(p):
    rows, valor = "", 0
    for pr in p["products"]:
        actual = pr["inicial"] + pr["compras"] - pr["ventas"]
        margen = (pr["precio"] - pr["costo"]) / pr["precio"] * 100
        if actual <= 0:
            est = '<span class="pill sin">SIN STOCK</span>'
        elif actual <= pr["minimo"]:
            est = '<span class="pill rep">REPONER</span>'
        else:
            est = '<span class="pill ok">OK</span>'
        valor += actual * pr["costo"]
        rows += (f'<tr><td>{E(pr["nombre"])}</td><td class="r">{pct(margen)}</td>'
                 f'<td class="r"><b>{actual}</b></td><td class="r">{pr["minimo"]}</td><td>{est}</td></tr>')
    v = p["venta"]; pr = p["products"][v["producto"]]
    total = v["cantidad"] * pr["precio"]
    gan = total - v["cantidad"] * pr["costo"]
    return f"""
<div class="hd"><span class="t">Hoja Productos</span><span class="ej">Ejemplo</span></div>
<div class="card"><table>
<tr><th>Producto</th><th class="r">Margen</th><th class="r">Stock</th><th class="r">Mín.</th><th>Estado</th></tr>{rows}
<tr><td colspan="5" style="background:var(--vc);font-size:25px">Valor del stock: <b>{money(valor)}</b></td></tr>
</table></div>
<div class="card" style="padding:20px 24px;font-size:26px;font-weight:600;line-height:1.35">
<span style="color:var(--g);font-weight:800;font-size:21px;text-transform:uppercase;letter-spacing:.5px">Una venta</span><br>
{v["cantidad"]} × {E(pr["nombre"])} a {money(pr["precio"])} = <b>{money(total)}</b><br>
Ganancia: <b style="color:var(--v)">{money(gan)}</b> (costo {money(pr["costo"])} c/u)</div>"""


def v_finanzas(p):
    cats = p["categorias"]
    gastos = sum(c["gastado"] for c in cats)
    ing = p["ingresos"]
    queda = ing - gastos
    ahorro = queda / ing * 100
    mx = max(max(c["gastado"], c["presupuesto"]) for c in cats)
    rows = ""
    for c in cats:
        over = c["gastado"] > c["presupuesto"]
        w = c["gastado"] / mx * 100
        mk = c["presupuesto"] / mx * 100
        col = "var(--r)" if over else "var(--v)"
        est = '<span class="pill sin">TE PASASTE</span>' if over else '<span class="pill ok">OK</span>'
        rows += f"""<div style="padding:10px 22px;border-top:2px solid #eef3f0">
<div style="display:flex;justify-content:space-between;align-items:center;font-size:27px;font-weight:700">
<span>{E(c["nombre"])}</span>{est}</div>
<div style="position:relative;height:18px;background:#eef3f0;border-radius:9px;margin:10px 0 6px">
<div style="width:{w:.1f}%;height:100%;background:{col};border-radius:9px"></div>
<div style="position:absolute;left:min({mk:.1f}%,calc(100% - 4px));top:-5px;width:4px;height:28px;background:var(--t);border-radius:2px"></div></div>
<div style="font-size:22px;color:var(--g);font-weight:600">Gastado {money(c["gastado"])} · Presupuesto {money(c["presupuesto"])}</div></div>"""
    def tile(lab, val, bg="var(--vc)", fg="var(--vd)"):
        return (f'<div style="flex:1;background:{bg};color:{fg};border-radius:20px;padding:12px 16px 14px">'
                f'<div style="font-size:21px;font-weight:700">{lab}</div><div style="font-size:31px;font-weight:900;margin-top:2px">{val}</div></div>')
    return f"""
<div class="hd"><span class="t">Tablero del mes</span><span class="ej">Ejemplo</span></div>
<div style="display:flex;gap:12px">{tile("Ingresos", money(ing))}{tile("Gastos", money(gastos))}{tile("Te queda", money(queda), "var(--v)", "#fff")}{tile("% ahorrado", pct(ahorro), "var(--y)", "var(--t)")}</div>
<div class="card">{rows.replace('border-top:2px solid #eef3f0', 'border-top:2px solid #eef3f0', 1)}
<div style="padding:9px 22px;background:var(--vc);font-size:21px;font-weight:600;color:var(--vd)">Barra = gastado · Raya negra = presupuesto</div></div>"""


def v_quincena(p):
    rows, tot, calc = "", 0, ""
    for i, ps in enumerate(p["personas"]):
        a = ps["tareas"] * ps["tarifa_tarea"]
        b = ps["horas"] * ps["tarifa_hora"]
        c = ps["ventas"] * ps["comision"]
        total = a + b + c - ps["adelanto"]
        tot += total
        rows += (f'<tr><td><b>{E(ps["nombre"])}</b></td><td class="r">{ps["tareas"]}</td><td class="r">{ps["horas"]}</td>'
                 f'<td class="r">{money(ps["ventas"])}</td><td class="r">{money(ps["adelanto"])}</td>'
                 f'<td class="r"><b>{money(total)}</b></td></tr>')
        if i == 0:
            adel = f' − adelanto {money(ps["adelanto"])}' if ps["adelanto"] else ""
            calc = f"""<div class="card" style="padding:16px 26px;font-size:25px;font-weight:600;line-height:1.4">
<span style="color:var(--g);font-weight:800;font-size:21px;text-transform:uppercase;letter-spacing:.5px">Cómo sale lo de {E(ps["nombre"])}</span><br>
{ps["tareas"]} tareas × {money(ps["tarifa_tarea"])} = {money(a)}<br>
{ps["horas"]} horas × {money(ps["tarifa_hora"])} = {money(b)}<br>
{pct(ps["comision"]*100, 0)} de {money(ps["ventas"])} en ventas = {money(c)}<br>
Menos adelanto: − {money(ps["adelanto"])}<br>
<span style="font-size:30px;color:var(--v);font-weight:900">A pagar: {money(total)}</span></div>"""
    return f"""
<div class="hd"><span class="t">Liquidación · {E(p["quincena"])}</span><span class="ej">Ejemplo</span></div>
<div class="card"><table style="table-layout:fixed">
<colgroup><col style="width:15%"><col style="width:12%"><col style="width:11%"><col style="width:20%"><col style="width:19%"><col style="width:23%"></colgroup>
<tr><th>Nombre</th><th class="r">Tareas</th><th class="r">Horas</th><th class="r">Ventas</th><th class="r">Adel.</th><th class="r">A pagar</th></tr>{rows}
<tr style="background:var(--v);color:#fff"><td colspan="5" class="r" style="font-weight:800;border:0">TOTAL QUINCENA</td><td class="r" style="font-weight:900;border:0">{money(tot)}</td></tr>
</table></div>{calc}"""


def inputs(rows):
    h = "".join(f'<div class="inrow"><span class="lab">{E(l)}</span><span class="val">{E(v)}</span></div>' for l, v in rows)
    return f'<div class="card">{h}</div>'


def v_precio(p):
    c, m, k, i = p["costo"], p["margen"] / 100, p["comision"] / 100, p["impuestos"] / 100
    d = 1 - m - k - i
    precio = c / d
    return f"""
<div style="text-align:right"><span class="ej">Ejemplo</span></div>
{inputs([("Costo del producto", money(c)), ("Margen de ganancia", pct(p["margen"], 0)), ("Comisión plataforma o tarjeta", pct(p["comision"], 0)), ("Impuestos sobre la venta", pct(p["impuestos"], 0))])}
<div style="text-align:center;font-size:54px;color:var(--v);font-weight:900;line-height:1">▼</div>
<div class="res"><div class="lab">Vendelo a</div><div class="big">{money(precio, 2 if precio % 1 else 0)}</div>
<div class="sm">Ganancia: <b>{money(precio*m, 2 if (precio*m) % 1 else 0)}</b> · Comisión: {money(precio*k, 2 if (precio*k) % 1 else 0)}</div>
<div class="sm">Recargo sobre el costo (markup): <b>{pct((precio/c-1)*100)}</b></div></div>
<div class="note">Fórmula: precio = costo ÷ (1 − margen − comisión − impuestos).</div>"""


def v_equilibrio(p):
    cf, pv, cv, dm, g = p["costos_fijos"], p["precio"], p["costo_variable"], p["dias"], p["ganancia"]
    mc = pv - cv
    u = math.ceil(cf / mc)
    ug = math.ceil((cf + g) / mc)
    return f"""
<div style="display:flex;justify-content:space-between;align-items:center"><span class="hd t" style="font-size:26px;font-weight:800;color:var(--vd)">Tus números</span><span class="ej">Ejemplo</span></div>
<div style="display:flex;gap:14px">
<div class="card" style="flex:1;padding:18px 20px"><div style="font-size:22px;color:var(--g);font-weight:700">Costos fijos / mes</div><div style="font-size:35px;font-weight:900">{money(cf)}</div></div>
<div class="card" style="flex:1;padding:18px 20px"><div style="font-size:22px;color:var(--g);font-weight:700">Precio por unidad</div><div style="font-size:35px;font-weight:900">{money(pv)}</div></div>
<div class="card" style="flex:1;padding:18px 20px"><div style="font-size:22px;color:var(--g);font-weight:700">Costo variable</div><div style="font-size:35px;font-weight:900">{money(cv)}</div></div></div>
<div class="res"><div class="lab">Para no perder, vendé al mes</div><div class="big">{num(u)} unidades</div>
<div class="sm">Facturación de equilibrio: <b>{money(u*pv)}</b> por mes</div>
<div class="resrow" style="margin-top:16px"><span>Por día ({dm} días)</span><b>{num(u/dm, 1)} unidades</b></div>
<div class="resrow"><span>Margen de contribución</span><b>{money(mc)} ({pct(mc/pv*100, 0)})</b></div>
<div class="resrow"><span>Para ganar {money(g)} al mes</span><b>{num(ug)} unidades</b></div></div>
<div class="note">Equilibrio = costos fijos ÷ (precio − costo variable) = {num(cf)} ÷ {num(mc)}.</div>"""


def v_sueldo(p):
    W_ = 4.33
    hd, ds, mes = p["horas_dia"], p["dias_semana"], p["mensual"]
    hs = hd * ds * W_
    hora = mes / hs
    dia = hora * hd
    sem = hora * hd * ds
    quin = mes / 2
    extra = p["extra_horas"] * hora * (1 + p["recargo"] / 100)
    return f"""
<div style="display:flex;justify-content:space-between;align-items:center"><span class="hd t" style="font-size:26px;font-weight:800;color:var(--vd)">Tus datos</span><span class="ej">Ejemplo</span></div>
{inputs([("Sueldo mensual", money(mes)), ("Horas por día · días por semana", f"{hd} h · {ds} días"), ("Horas extra en la quincena", f'{p["extra_horas"]} h (recargo {p["recargo"]}%)')])}
<div class="res" style="padding-bottom:22px"><div class="lab">Tu hora vale</div><div class="big">{money(hora)}</div>
<div class="resrow" style="margin-top:14px"><span>Valor día</span><b>{money(dia)}</b></div>
<div class="resrow"><span>Sueldo semanal</span><b>{money(sem)}</b></div>
<div class="resrow"><span>Sueldo quincenal</span><b>{money(quin)}</b></div>
<div class="resrow"><span>Horas extra ({p["extra_horas"]} h)</span><b>{money(extra)}</b></div>
<div class="resrow" style="font-size:30px"><span style="font-weight:800">Total quincena</span><b style="font-size:44px;color:var(--y)">{money(quin+extra)}</b></div></div>
<div class="note">Valor hora = sueldo ÷ (horas por día × días por semana × 4,33 semanas).</div>"""


def tem_implicita(precio, cuota, n):
    lo, hi = 1e-9, 1.0
    for _ in range(200):
        mid = (lo + hi) / 2
        pv = cuota * (1 - (1 + mid) ** -n) / mid
        if pv > precio:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def v_tarjeta(p):
    pr, n, cu = p["precio"], p["cuotas"], p["cuota"]
    tot = cu * n
    rec = tot - pr
    tem = tem_implicita(pr, cu, n)
    tea = (1 + tem) ** 12 - 1
    return f"""
<div style="display:flex;justify-content:space-between;align-items:center"><div style="display:flex;gap:10px;font-size:23px;font-weight:800">
<span style="background:var(--v);color:#fff;padding:10px 20px;border-radius:12px">Compra en cuotas</span><span style="background:#fff;color:var(--g);padding:10px 20px;border-radius:12px">Saldo / pago mínimo</span></div><span class="ej">Ejemplo</span></div>
{inputs([("Precio de contado", money(pr)), ("Cantidad de cuotas", str(n)), ("Valor de cada cuota", money(cu))])}
<div class="res"><div class="lab">Tasa efectiva mensual implícita (TEM)</div><div class="big">{pct(tem*100, 2)}</div>
<div class="sm">TEA: <b>{pct(tea*100, 1)}</b></div>
<div class="resrow" style="margin-top:16px"><span>Total financiado</span><b>{money(tot)}</b></div>
<div class="resrow"><span>Recargo total</span><b>{money(rec)} ({pct(rec/pr*100, 0)})</b></div></div>
<div class="note">El recargo total es {pct(rec/pr*100, 0)}, pero la tasa anual (TEA) es mayor porque vas devolviendo capital cada mes.</div>"""


VISUALS = {"stock": v_stock, "finanzas": v_finanzas, "quincena": v_quincena,
           "precio": v_precio, "equilibrio": v_equilibrio, "sueldo": v_sueldo, "tarjeta": v_tarjeta}


# ---------- composición ----------
def page(post, brand, url_corta):
    vis = VISUALS[post["visual"]["type"]](post["visual"]["params"])
    foot = f'<div class="foot"><span class="brand">{E(brand)}</span><span class="url">{E(url_corta)}</span></div>'
    title = E(post["title"])
    if post["layout"] == "producto":
        pts = "".join(f'<li><span class="ck">✓</span><span>{E(t)}</span></li>' for t in post["points"])
        body = f"""<div class="top"><span class="badge">{E(post["badge"])}</span>
<div class="kicker">{E(post["kicker"])}</div><h1>{title}</h1></div>
<div class="mid"><div class="vis">{vis}</div><ul class="pts">{pts}</ul></div>{foot}"""
    else:
        cards = "".join(f'<div class="c3"><b>{i+1}</b>{E(t)}</div>' for i, t in enumerate(post["points"]))
        body = f"""<div class="top"><div class="kick"><span class="badge">{E(post["badge"])}</span>
<span class="kicker">{E(post["kicker"])}</span></div><h1>{title}</h1></div>
<div class="vis">{vis}</div><div class="cards3">{cards}</div>{foot}"""
    return f'<!doctype html><html lang="es"><head><meta charset="utf-8"><style>{CSS}</style></head><body><div class="post {post["layout"]}">{body}</div></body></html>'


def main():
    from playwright.sync_api import sync_playwright
    out = Path(sys.argv[1] if len(sys.argv) > 1 else "marketing/semana-01").resolve()
    spec = json.loads((out / "posts.json").read_text(encoding="utf-8"))
    url_corta = spec["base_url"].replace("https://", "").rstrip("/")
    tmp = Path(tempfile.mkdtemp(prefix="posts_html_"))
    problems = []
    with sync_playwright() as pw:
        br = pw.chromium.launch()
        pg = br.new_page(viewport={"width": W, "height": H}, device_scale_factor=1)
        for post in spec["posts"]:
            f = tmp / (Path(post["file"]).stem + ".html")
            f.write_text(page(post, spec["brand"], url_corta), encoding="utf-8")
            pg.goto(f.as_uri())
            pg.wait_for_timeout(150)
            # controles: nada se desborda ni se corta
            chk = pg.evaluate("""() => {
              const bad = [];
              const post = document.querySelector('.post');
              if (post.scrollHeight > post.clientHeight + 1) bad.push('post desborda: ' + post.scrollHeight);
              document.querySelectorAll('.post *').forEach(e => {
                if (e.scrollWidth > e.clientWidth + 1 && getComputedStyle(e).display !== 'inline' && e.clientWidth > 0)
                  bad.push('ancho: ' + e.className + ' ' + e.textContent.slice(0, 30));
              });
              const mid = document.querySelector('.mid, .vis');
              const foot = document.querySelector('.foot').getBoundingClientRect().top;
              let maxb = 0;
              document.querySelectorAll('.post > * > *, .post > *').forEach(e => { if (!e.classList.contains('foot')) maxb = Math.max(maxb, e.getBoundingClientRect().bottom); });
              return {bad, foot, maxb};
            }""")
            if chk["bad"]:
                problems.append((post["file"], chk["bad"]))
            pg.screenshot(path=str(out / post["file"]), clip={"x": 0, "y": 0, "width": W, "height": H})
            print("ok", post["file"], "footer_top", round(chk["foot"]))
        br.close()
    for f, b in problems:
        print("PROBLEMA", f, b)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
