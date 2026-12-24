"""Panel HTML en un solo archivo: se abre con doble clic y no necesita internet."""
import base64
import math
from datetime import timedelta
from decimal import Decimal
from html import escape as h
from pathlib import Path

from calcular import tasa_media
from comun import ARTICULO, CERO, PLANTILLAS, TIENDA, MESES_CORTOS, euros, fecha_es, pct

COLORES = ["#00B0F0", "#FFB300", "#C00000", "#00AA48", "#7B68EE"]
FUENTES = (("Texto", "inter", "normal", "400 700"),)

CSS = """
:root{--tinta:#1A1A2E;--suave:#5E6270;--linea:#E1E4E8;--azul:#00B0F0;--verde:#00AA48;--rojo:#C00000;--ambar:#FFB300;--morado:#7B68EE;color-scheme:light}
*{box-sizing:border-box;margin:0;min-width:0}
body{font:15px/1.5 Texto,Arial,sans-serif;color:var(--tinta);background:#fff}
.w{max-width:1240px;margin:auto;padding:30px 28px 0}
h1{font-size:clamp(25px,3.6vw,38px);line-height:1.1;font-weight:700;color:var(--azul);letter-spacing:-.01em}
.sub{color:var(--suave);margin:8px 0 22px}
.tarjetas{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px}
.tarjeta{border:2px solid var(--c);text-align:center;background:#fff}
.tarjeta h2{background:var(--c);color:#fff;font-size:13px;font-weight:700;padding:7px 6px}
.tarjeta b{display:block;font-size:clamp(24px,3vw,36px);line-height:1.2;color:var(--c);padding:14px 6px;white-space:nowrap}
.tarjeta p{background:var(--t);color:var(--suave);font-size:13px;padding:5px 6px}
.azul{--c:var(--azul);--o:#0090D0;--t:#F0F9FF}.verde{--c:var(--verde);--o:#00803A;--t:#F0FFF4}.rojo{--c:var(--rojo);--o:#9B0000;--t:#FFF5F5}.ambar{--c:var(--ambar);--o:#D99400;--t:#FFFBF0}.morado{--c:var(--morado);--o:#5B4AC4;--t:#F6F4FF}
.par{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:24px 16px;margin-top:24px}.uno{margin-top:24px}
.bloque{display:flex;flex-direction:column}
.bloque>h2{background:var(--c);color:#fff;font-size:16px;font-weight:700;padding:8px 14px}
.bloque h3{font-size:15px;font-weight:700;text-align:center;margin:22px 0 10px}
.ancha{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:14px;font-variant-numeric:tabular-nums}
th{background:var(--o);color:#fff;font-size:12px;font-weight:700;text-align:left}th,td{padding:7px 12px;white-space:nowrap}
td small{display:block;color:var(--suave);font-size:12px}tr:nth-child(odd) td{background:#F8F8F8}
.n{text-align:right}.m{text-align:center}.libre{color:#008A3A}.alto{color:var(--rojo);font-weight:700}.medio{color:#9A5B00;font-weight:700}
tr.t td{font-weight:700;background:var(--t);border-top:1px solid var(--c);border-bottom:2px solid var(--c)}
tr.vencida td{background:#FFE1E1;color:var(--rojo)}tr.proxima td{background:#FFF3D6;color:#8A5300}
.nota{font-size:12.5px;color:var(--suave);margin-top:8px}
.avisos{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin-top:12px}
.aviso{border-left:4px solid var(--ambar);background:#FFFBF0;padding:12px 14px}.aviso.critico{border-color:var(--rojo);background:#FFE1E1}.aviso.info{border-color:var(--azul);background:#F0F9FF}
.aviso h3{font-size:16px;text-align:left;margin:0 0 1px}.aviso p{font-size:13.5px}.aviso .d{color:var(--suave);margin-bottom:4px}
.barras{display:grid;grid-template-columns:auto 1fr;gap:12px;align-items:center;font-size:13.5px}.apilada{display:flex;gap:2px;height:26px}.apilada i{min-width:2px}
.leyenda{display:flex;gap:18px;justify-content:center;font-size:13px;margin:12px 0 0;flex-wrap:wrap}.punto{display:inline-block;width:11px;height:11px;margin-right:6px}
.rosco{display:flex;align-items:center;justify-content:center;gap:28px;flex-wrap:wrap}.rosco svg{width:190px;flex:none}.rosco ul{list-style:none;padding:0;font-size:13.5px}.rosco li{padding:3px 0}.rosco b{margin-left:4px}
.cifras{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));text-align:center}.cifras span{background:var(--o);color:#fff;font-size:12px;font-weight:700;padding:7px 4px}.cifras b{grid-row:2;font-size:clamp(17px,2.1vw,24px);padding:12px 4px;white-space:nowrap}
.tienda{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin-top:10px}.tienda a{border:1px solid var(--linea);padding:12px 14px;text-decoration:none;color:var(--tinta)}.tienda a:hover{border-color:var(--azul)}
.tienda b{display:block;color:#0077AD}.tienda span{font-size:13.5px;color:var(--suave)}.tienda.articulo{grid-template-columns:minmax(0,1fr)}.articulo a{background:#FEF9E7}.tienda .toda{background:#F0F9FF;border-color:var(--azul)}
svg{display:block;width:100%;height:auto}.ancha svg{min-width:560px}
svg .e{font:400 12px Texto,Arial,sans-serif;fill:var(--suave)}svg .v{font:700 13px Texto,Arial,sans-serif;fill:var(--tinta)}
[data-t]:focus-visible{outline:2px solid var(--tinta);outline-offset:2px}
#tip{position:fixed;pointer-events:none;background:var(--tinta);color:#fff;padding:8px 11px;font-size:13px;white-space:pre-line;opacity:0;max-width:280px;z-index:9}
footer{margin-top:36px;border-top:1px solid var(--linea);padding:16px 0 32px;color:var(--suave);font-size:12.5px}footer a{color:inherit}
@media(max-width:940px){.par{grid-template-columns:minmax(0,1fr)}.tarjetas,.avisos,.tienda{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:560px){.rojo td:nth-child(2),.rojo th:nth-child(2){display:none}.w{padding:20px 14px 0}.tarjetas{gap:10px}.avisos,.tienda{grid-template-columns:minmax(0,1fr)}th,td{padding:7px 8px}.tarjeta h2{font-size:11.5px}}
@media print{body{font-size:11px}.bloque,.aviso{break-inside:avoid}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}}
"""

JS = """
const tip=document.getElementById('tip');
function ver(t,x,y){tip.textContent=t;tip.style.opacity=1;const r=tip.getBoundingClientRect();
tip.style.left=Math.max(8,Math.min(x+12,innerWidth-r.width-8))+'px';tip.style.top=(y-r.height-10<8?y+16:y-r.height-10)+'px'}
const quita=()=>tip.style.opacity=0;
document.querySelectorAll('[data-t]').forEach(e=>{e.addEventListener('pointermove',v=>ver(e.dataset.t,v.clientX,v.clientY));
e.addEventListener('pointerleave',quita);e.addEventListener('blur',quita);
e.addEventListener('focus',()=>{const r=e.getBoundingClientRect();ver(e.dataset.t,r.left+r.width/2,r.top)})});
const g=document.getElementById('linea');
if(g){const p=JSON.parse(g.dataset.p),cx=g.querySelector('.cx'),pt=g.querySelector('.pt');
g.addEventListener('pointermove',v=>{const r=g.getBoundingClientRect(),x=(v.clientX-r.left)/r.width*g.viewBox.baseVal.width;
let m=p[0];for(const q of p)if(Math.abs(q[0]-x)<Math.abs(m[0]-x))m=q;
cx.setAttribute('x1',m[0]);cx.setAttribute('x2',m[0]);pt.setAttribute('cx',m[0]);pt.setAttribute('cy',m[1]);cx.style.opacity=pt.style.opacity=1;ver(m[2],v.clientX,v.clientY)});
g.addEventListener('pointerleave',()=>{quita();cx.style.opacity=pt.style.opacity=0})}
"""


def e0(x):
    return euros(x, 0) + " €"


def _fuentes():
    carpeta = Path(__file__).resolve().parent / "fuentes"
    t = ""
    for familia, archivo, estilo, peso in FUENTES:
        ruta = carpeta / f"{archivo}.woff2"
        if ruta.is_file():  # sin ellas, el panel usa las del sistema
            t += (f"@font-face{{font-family:{familia};font-style:{estilo};font-weight:{peso};"
                  f"src:url(data:font/woff2;base64,{base64.b64encode(ruta.read_bytes()).decode()}) format('woff2')}}")
    return t


def _escala(maximo):
    """Marcas redondas para el eje, de cero a algo más que el máximo."""
    if maximo <= 0:
        return [0, 1]
    bruto = float(maximo) / 4
    pot = 10 ** math.floor(math.log10(bruto))
    paso = next(p * pot for p in (1, 2, 2.5, 5, 10) if p * pot >= bruto)
    return [paso * i for i in range(math.ceil(float(maximo) / paso) + 1)]


def _compacto(x):
    return f"{euros(Decimal(str(x)) / 1000, 0 if x % 1000 == 0 else 1)} mil" if x >= 1000 else euros(Decimal(str(x)), 0)


def _pct(x, d=1):
    return "n. d." if x is None else pct(x, d)


def _tarjetas(pool):
    uso = "⚠ Superior al 80 %" if pool.uso > 80 else "⚡ Uso moderado" if pool.uso > 60 else "✓ Ratio saludable"
    t = "".join(f'<div class="tarjeta {c}"><h2>{n}</h2><b>{v}</b><p>{pie}</p></div>' for c, n, v, pie in (
        ("azul", "EXPOSICIÓN TOTAL", e0(pool.deuda), "Lo que debes, sin avales"), ("verde", "CAPACIDAD LIBRE", e0(pool.libre), "Sin usar en pólizas y líneas"),
        ("rojo" if pool.uso > 80 else "morado", "RATIO DE USO", pct(pool.uso, 1), uso), ("ambar", "COSTE MEDIO", _pct(pool.tasa_media, 2), "Interés, ponderado por saldo")))
    return (f'<header><h1>CONTROL INTEGRAL POOL BANCARIO</h1><p class="sub">{h(pool.empresa or "Mi empresa")} · Datos a {fecha_es(pool.fecha)}</p></header><div class="tarjetas">{t}</div>')


def _bloque(color, titulo, *partes):
    return f'<section class="bloque {color}"><h2>{titulo}</h2>{"".join(partes)}</section>'


def _tabla(cabecera, filas, total=None):
    """cabecera: [(texto, clase)]. filas: [(clase de la fila, [(html, clase extra)])]"""
    def tr(clase, celdas):
        return f'<tr class="{clase}">' + "".join(f'<td class="{c} {extra}">{v}</td>' for (v, extra), (_, c) in zip(celdas, cabecera)) + "</tr>"
    cuerpo = "".join(tr(c, f) for c, f in filas) + (tr("t", [(v, "") for v in total]) if total else "")
    return f'<div class="ancha"><table><thead><tr>{"".join(f"""<th class="{c}">{t}</th>""" for t, c in cabecera)}</tr></thead><tbody>{cuerpo}</tbody></table></div>'


def _avisos(avisos):
    if not avisos:
        return ""
    t = "".join(f'<div class="aviso {a.nivel}"><h3>{h(a.titulo)}</h3><p class="d">{h(a.doc)}</p><p>{h(a.texto)}</p></div>' for a in avisos)
    return f'<div class="uno">{_bloque("rojo", f"⚠️ QUÉ MIRAR ({len(avisos)})")}<div class="avisos">{t}</div></div>'


def _uso(x):
    return "alto" if x > 80 else "medio" if x > 60 else ""


def _entidades(pool):
    filas, barras = [], []
    for banco in pool.por_banco:
        mias = [l for l in pool.lineas if l.banco == banco and l.clase != "aval"]
        corto = [l for l in mias if l.clase != "prestamo"]
        debe, limite = sum(l.dispuesto for l in mias), sum(l.limite for l in corto)
        libre = sum((l.disponible for l in corto if not (l.vencimiento and l.vencimiento < pool.fecha)), CERO)
        uso = sum(l.dispuesto for l in corto) / limite * 100 if limite else None
        filas.append(("", [(f"<b>{h(banco)}</b>", ""), (e0(debe), ""), (e0(libre) if corto else "–", "libre"), ("–" if uso is None else pct(uso, 1), _uso(uso or 0)), (_pct(tasa_media(mias), 2), "")]))
        barras.append((banco, debe, libre))
    mayor = max((d + l for _, d, l in barras), default=0) or 1
    t = "".join(f'<span>{h(b)}</span><div class="apilada">' + "".join(f'<i tabindex="0" style="width:{float(v / mayor * 100):.1f}%;background:var(--{c})" data-t="{h(b)}&#10;{n}: {e0(v)}"></i>'
                                                                     for v, c, n in ((d, "azul", "Utilizado"), (l, "verde", "Disponible")) if v) + "</div>" for b, d, l in barras)
    return _bloque("azul", "📊 EXPOSICIÓN POR ENTIDAD BANCARIA",
                   _tabla([("ENTIDAD", ""), ("UTILIZADO", "n"), ("DISPONIBLE", "n"), ("% USO", "n"), ("COSTE %", "n")], filas,
                          ["TOTAL", e0(pool.deuda), e0(pool.libre), pct(pool.uso, 1), _pct(pool.tasa_media, 2)]),
                   f'<h3>Utilizado y disponible por entidad</h3><div class="barras">{t}</div><div class="leyenda"><span><i class="punto" style="background:var(--azul)"></i>Utilizado</span>'
                   '<span><i class="punto" style="background:var(--verde)"></i>Disponible</span></div><p class="nota">El % de uso es de pólizas y líneas. Los préstamos no cuentan.</p>')


def _calendario(pool):
    filas = []
    for l in sorted((l for l in pool.lineas if l.vencimiento), key=lambda l: l.vencimiento):
        dias = (l.vencimiento - pool.fecha).days
        clase, estado = ("vencida", "⚠️ VENCIDA") if dias < 0 else ("proxima", "⚡ PRÓXIMA") if dias < 90 else ("", "✅ VIGENTE")
        filas.append((clase, [(f"<b>{h(l.banco)}</b><small>{h(l.nombre)}</small>", ""), (e0(l.dispuesto), ""), (f"{l.vencimiento:%d/%m/%Y}", ""), (f"<b>{euros(Decimal(dias), 0)}</b>", ""), (f"<b>{estado}</b>", "")]))
    return _bloque("rojo", "📅 CALENDARIO DE VENCIMIENTOS", _tabla([("ENTIDAD", ""), ("SALDO", "n"), ("VENCIMIENTO", "m"), ("DÍAS REST.", "n"), ("ESTADO", "m")], filas))


def _rosco(titulo, partes):
    total = sum(v for _, v in partes)
    if not total:
        return ""
    largo, giro, arcos, ley = 2 * math.pi * 72, 0.0, "", ""
    for i, (n, v) in enumerate(partes):
        x, color = float(v / total), COLORES[i % 5]
        # Dos píxeles blancos entre porciones
        arcos += (f'<circle cx="100" cy="100" r="72" fill="none" stroke="{color}" stroke-width="42" stroke-dasharray="{max(1, x * largo - (2 if len(partes) > 1 else 0)):.1f} {largo:.1f}" '
                  f'stroke-dashoffset="{-giro * largo:.1f}" transform="rotate(-90 100 100)" tabindex="0" data-t="{h(n)}&#10;{e0(v)}"/>')
        ley += f'<li><i class="punto" style="background:{color}"></i>{h(n)} <b>{pct(v / total * 100, 0)}</b></li>'
        giro += x
    return f'<h3>{titulo}</h3><div class="rosco"><svg viewBox="0 0 200 200" role="img" aria-label="{titulo}">{arcos}</svg><ul>{ley}</ul></div>'


def _deuda(pool):
    return [l for l in pool.lineas if l.clase != "aval"]


def _costes_estimados(pool):
    ls = sorted(_deuda(pool), key=lambda l: -(l.dispuesto * (l.interes or 0)))
    filas = [("", [(f"<b>{h(l.banco)}</b><small>{h(l.nombre)}</small>", ""), (_pct(l.interes, 2), ""), (e0(l.dispuesto), ""),
                   ("n. d." if l.interes is None else e0(l.dispuesto * l.interes / 100), "alto")]) for l in ls]
    total = sum((l.dispuesto * (l.interes or 0) / 100 for l in ls), CERO)
    return _bloque("ambar", "💰 ESTRUCTURA DE COSTES FINANCIEROS", _tabla([("ENTIDAD", ""), ("TASA %", "n"), ("SALDO", "n"), ("COSTE ANUAL", "n")], filas, ["TOTAL", _pct(pool.tasa_media, 2), e0(pool.deuda), e0(total)]),
                   '<p class="nota">Interés de un año con el saldo de hoy. Es una estimación, sin comisiones.</p>')


def _tipos(pool):
    ls, filas, partes = _deuda(pool), [], []
    for nombre, clave in (("Variable", "Variable"), ("Fijo", "Fijo"), ("Sin indicar", "")):
        mias = [l for l in ls if l.fijo == clave]
        if mias:
            v = sum(l.dispuesto for l in mias)
            partes.append((nombre, v))
            filas.append(("", [(f"<b>{nombre}</b>", ""), (str(len(mias)), ""), (e0(v), ""), (pct(v / pool.deuda * 100, 1) if pool.deuda else "–", ""), (_pct(tasa_media(mias), 2), "")]))
    productos = {}
    for l in ls:
        t = l.nombre if l.clase == "otra" else l.tipo
        productos[t] = productos.get(t, CERO) + l.dispuesto
    return _bloque("verde", "🔄 TIPO DE INTERÉS: FIJO O VARIABLE",
                   _tabla([("TIPO", ""), ("OPERACIONES", "m"), ("SALDO", "n"), ("% DEL TOTAL", "n"), ("TASA MEDIA", "n")], filas, ["TOTAL", str(len(ls)), e0(pool.deuda), "100 %", _pct(pool.tasa_media, 2)]),
                   _rosco("Distribución por tipo de producto", sorted(productos.items(), key=lambda x: -x[1])))


def _cifras(*pares):
    return f'<div class="cifras">{"".join(f"<span>{n}</span><b>{v}</b>" for n, v in pares)}</div>'


def _svg_liquidez(puntos):
    W, H, izq, dcha, arr, aba = 600, 270, 58, 14, 24, 28
    marcas = _escala(max(v for _, v in puntos))
    minimo = min(0, float(min(v for _, v in puntos)))
    alto = marcas[-1] - minimo
    d0, n = puntos[0][0], max(1, (puntos[-1][0] - puntos[0][0]).days)

    def x(d):
        return izq + (d - d0).days / n * (W - izq - dcha)

    def y(v):
        return arr + (marcas[-1] - float(v)) / alto * (H - arr - aba)

    t = [f'<line x1="{izq}" x2="{W - dcha}" y1="{y(m):.1f}" y2="{y(m):.1f}" stroke="#E1E4E8"/><text class="e" x="{izq - 8}" y="{y(m) + 4:.1f}" text-anchor="end">{_compacto(m)}</text>'
         for m in marcas]
    t += [f'<text class="e" x="{x(d):.1f}" y="{H - 8}">{MESES_CORTOS[d.month - 1]}</text>' for d, _ in puntos if d.day == 1 and x(d) < W - dcha - 20]
    camino = " ".join(f"{'L' if i else 'M'}{x(d):.1f} {y(v):.1f}" for i, (d, v) in enumerate(puntos))
    uf, uv = puntos[-1]
    datos = "[" + ",".join(f'[{x(d):.1f},{y(v):.1f},"{fecha_es(d)}\\n{e0(v)}"]' for d, v in puntos) + "]"
    t.append(f'<path d="{camino} L{x(uf):.1f} {y(0):.1f} L{izq} {y(0):.1f}Z" fill="#00B0F0" opacity=".15"/><path d="{camino}" fill="none" stroke="#00B0F0" stroke-width="2" stroke-linejoin="round"/>')
    t.append(f'<circle cx="{x(uf):.1f}" cy="{y(uv):.1f}" r="5" fill="#00B0F0" stroke="#fff" stroke-width="2"/><text class="v" x="{x(uf):.1f}" y="{y(uv) + 22:.1f}" text-anchor="end">{e0(uv)}</text>')
    t.append(f'<line class="cx" y1="{arr}" y2="{H - aba}" stroke="#5E6270" style="opacity:0"/><circle class="pt" r="5" fill="#00B0F0" stroke="#fff" stroke-width="2" style="opacity:0"/>')
    return f'<svg id="linea" viewBox="0 0 {W} {H}" role="img" aria-label="Dinero disponible día a día" data-p="{h(datos)}">{"".join(t)}</svg>'


def _svg_cuotas(cal):
    W, H, izq, arr, aba = 580, 270, 52, 20, 28
    marcas = _escala(max(v for _, v, _ in cal))
    paso = (W - izq) / len(cal)

    def y(v):
        return arr + (1 - float(v) / marcas[-1]) * (H - arr - aba)

    t = [f'<line x1="{izq}" x2="{W}" y1="{y(m):.1f}" y2="{y(m):.1f}" stroke="#E1E4E8"/><text class="e" x="{izq - 8}" y="{y(m) + 4:.1f}" text-anchor="end">{_compacto(m)}</text>' for m in marcas]
    maximo = max(range(len(cal)), key=lambda i: cal[i][1])
    for i, (mes, v, partes) in enumerate(cal):
        cx, a = izq + paso * (i + .5), 24
        if v:
            y0, x0 = y(v), cx - a / 2
            r = min(4, y(0) - y0)
            det = f"{MESES_CORTOS[mes.month - 1]} {mes.year}: {e0(v)}\n" + "\n".join(f"{n}: {e0(p)}" for n, p in partes)
            t.append(f'<path tabindex="0" data-t="{h(det)}" d="M{x0:.1f} {y(0):.1f}V{y0 + r:.1f}q0 -{r:.1f} {r:.1f} -{r:.1f}h{a - 2 * r:.1f}q{r:.1f} 0 {r:.1f} {r:.1f}V{y(0):.1f}Z" fill="#7B68EE"/>')
            if i == maximo:
                t.append(f'<text class="v" x="{cx:.1f}" y="{y0 - 6:.1f}" text-anchor="middle">{e0(v)}</text>')
        t.append(f'<text class="e" x="{cx:.1f}" y="{H - 8}" text-anchor="middle">{MESES_CORTOS[mes.month - 1]}</text>')
    return f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="Cuotas de los próximos 12 meses">{"".join(t)}</svg>'


def _costes(pool):
    dias = Decimal((pool.fecha - pool.coste_desde).days)
    filas, nota = [], False
    for banco, c in pool.costes.items():
        anual = pct(c.total / c.deuda_media * 365 / dias * 100, 1) if c.completo and c.deuda_media > 0 else "n. d."
        nota = nota or anual == "n. d."
        filas.append(("", [(f"<b>{h(banco)}</b>", ""), (e0(c.intereses), ""), (e0(c.comisiones), ""), (e0(c.total), ""), (anual, "")]))
    cs = pool.costes.values()
    pie = '<p class="nota">n. d.: no hay deuda o faltan datos del coste.</p>' if nota else ""
    return _bloque("ambar", "🏦 INTERESES Y COMISIONES", _tabla([("ENTIDAD", ""), ("INTERESES", "n"), ("COMISIONES", "n"), ("TOTAL", "n"), ("ANUAL APROX.", "n")], filas,
                                                           ["TOTAL"] + [e0(sum((getattr(c, a) for c in cs), CERO)) for a in ("intereses", "comisiones", "total")] + [""]),
                   f'<p class="nota">Del {fecha_es(pool.coste_desde + timedelta(1))} al {fecha_es(pool.fecha)}.</p>{pie}')


def _cuentas(pool):
    filas = [("", [(f"<b>{h(c.banco)}</b><small>{h(c.nombre)}</small>", ""), (e0(s) if s is not None else "sin extracto", ""), (fecha_es(min(c.historia.fin, pool.fecha)) if s is not None else "", "")])
             for c, s in pool.saldos]
    return _bloque("azul", "💳 TUS CUENTAS", _tabla([("ENTIDAD", ""), ("SALDO", "n"), ("DATO DEL", "n")], filas, ["TOTAL", e0(pool.efectivo), ""]))


def _plantillas():
    t = "".join(f'<a href="{url}" target="_blank" rel="noopener"><b>{h(nombre)}</b><span>{h(que)}</span></a>' for nombre, que, url in PLANTILLAS)
    nombre, que, url = ARTICULO
    articulo = f'<div class="tienda articulo"><a href="{url}" target="_blank" rel="noopener"><b>{h(nombre)}</b><span>{h(que)}</span></a></div>'
    return _bloque("azul", "MÁS PLANTILLAS PARA TU EMPRESA", '<p class="nota">De planillasexcel.es, la tienda de Isaac Romà. Son de pago y no hacen falta para usar este panel.</p>'
                   f'<div class="tienda">{t}<a class="toda" href="{TIENDA}" target="_blank" rel="noopener"><b>Ver toda la tienda</b><span>planillasexcel.es</span></a></div>{articulo}')


def generar(pool, avisos):
    dinero = [_cifras(("EN CUENTAS", e0(pool.efectivo)), ("EN PÓLIZAS", e0(pool.disponible)), ("PUEDES DISPONER HOY DE", e0(pool.efectivo + pool.disponible)))]
    if len(pool.liquidez) > 1:
        dinero.append(f'<h3>Cuentas más lo que queda en pólizas, día a día</h3><div class="ancha">{_svg_liquidez(pool.liquidez)}</div>')
    cuotas = ""
    if any(v for _, v, _ in pool.calendario):
        primera = pool.pagos[0]
        cuotas = _bloque("morado", "🧾 CUOTAS DE LOS PRÓXIMOS 12 MESES", _cifras(("PRÓXIMA CUOTA", f"{primera[0]:%d/%m/%Y}"), ("IMPORTE", f"{euros(primera[3])} €"), ("TOTAL", e0(sum(v for _, v, _ in pool.calendario)))),
                         f'<h3>Lo que saldrá del banco cada mes</h3>{_svg_cuotas(pool.calendario)}')
    return f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Pool bancario · {h(pool.empresa or 'Mi empresa')}</title><style>{_fuentes()}{CSS}</style></head>
<body><main class="w">
{_tarjetas(pool)}
{_avisos(avisos)}
<div class="par">{_entidades(pool)}{_calendario(pool)}{_costes_estimados(pool)}{_tipos(pool)}{_bloque("azul", "💶 TU DINERO DISPONIBLE", *dinero)}{cuotas}{_costes(pool)}{_cuentas(pool)}</div>
<div class="uno">{_plantillas()}</div>
<footer>Los préstamos, su interés y el coste anual son un cálculo con los datos de financiacion.xlsx: compruébalos con tus recibos y tus contratos. Hecho con Pool Bancario con Claude, de Isaac Romà (<a href="https://isaacroma.com">isaacroma.com</a>).</footer>
</main><div id="tip" role="status"></div><script>{JS}</script></body></html>
"""
