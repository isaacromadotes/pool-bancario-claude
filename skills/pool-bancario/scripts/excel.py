"""Excel del pool. Dos libros con el mismo diseño:

- pool_bancario: para dirección. Dashboard, Operaciones, Calendario, Cuotas, Pagos, Costes, Avisos, Cálculos, Instrucciones y Más plantillas.
- pool_para_el_banco: solo la hoja Operaciones, sin avisos, estados ni costes.

Los totales y los indicadores son fórmulas sobre la hoja Operaciones. Se guarda también su valor, para que se vean en el móvil o en la vista previa.
"""
from datetime import date, datetime, timedelta

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as letra

from calcular import tasa_media
from comun import ARTICULO, PLANTILLAS, TIENDA, fecha_es, suma_meses

AZUL, VERDE, ROJO, AMBAR, MORADO, OCRE = "#00B0F0", "#00AA48", "#C00000", "#FFB300", "#7B68EE", "#B26B00"
SERIE = [AZUL, AMBAR, ROJO, VERDE, MORADO]
TINTA, SUAVE, LINEA, CEBRA = "#1A1A2E", "#666666", "#D9D9D9", "#F8F8F8"
BANDA, TITULO, CABECERA, NOTA, TOTAL = "#A9DFBF", "#0B5345", "#16A085", "#FEF9E7", "#E8F8F5"
EUR, EURC, PCT, PCT2, FECHA = '#,##0 "€"', '#,##0.00 "€"', "0.0%", "0.00%", "dd/mm/yyyy"
RAYA = EUR + ';-#,##0 "€";"–"'
PERIODO = {1: "Mensual", 2: "Bimestral", 3: "Trimestral", 6: "Semestral", 12: "Anual"}
CLASE = {"poliza": "Corto plazo", "otra": "Corto plazo", "prestamo": "Largo plazo", "aval": "Aval"}
NIVEL = {"critico": "Urgente", "atencion": "Para mirar", "info": "Para saber"}
PRONTO = 90  # días
ESTADO = {"Vencida": "⚠️ VENCIDA", "Próxima": "⚡ PRÓXIMA", "Vigente": "✅ VIGENTE", "": ""}
ALERTA = {"Vencida": "⚠️", "Próxima": "⚡", "Vigente": "✓", "": ""}


class Libro:
    def __init__(self, ruta, titulo):
        self.wb = xlsxwriter.Workbook(str(ruta))
        self.wb.set_properties({"title": titulo, "author": "Pool Bancario con Claude"})
        self.wb.set_calc_mode("auto")
        self._f = {}

    def f(self, **k):
        base = {"font_name": "Arial", "font_size": 10, "font_color": TINTA, "valign": "vcenter"} | k
        clave = tuple(sorted(base.items()))
        if clave not in self._f:
            self._f[clave] = self.wb.add_format(base)
        return self._f[clave]

    def hoja(self, nombre, titulo, nota, ncol, color=BANDA):
        """Hoja de datos: título sobre banda verde y nota debajo. La cabecera de la tabla va en la fila 5."""
        ws = self.wb.add_worksheet(nombre)
        ws.hide_gridlines(2)
        ws.set_tab_color(color)
        ws.set_column(0, 0, 2)
        for i, alto in enumerate((8, 28, 20, 18)):
            ws.set_row(i, alto)
        for c in range(1, ncol + 1):
            ws.write_blank(1, c, None, self.f(bg_color=BANDA))
            ws.write_blank(2, c, None, self.f(bg_color=NOTA))
        ws.write_string(1, 1, titulo, self.f(bg_color=BANDA, font_color=TITULO, font_size=14, bold=True))
        ws.write_string(2, 1, nota, self.f(bg_color=NOTA, font_color="#2C3E50"))
        ws.freeze_panes(5, 0)
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)
        ws.repeat_rows(4)
        return ws

    def cabecera(self, ws, fila, cols):
        """cols: [(texto, ancho, es_numero)]"""
        ws.set_row(fila, 30)
        for i, (t, ancho, _) in enumerate(cols, 1):
            ws.set_column(i, i, ancho)
            ws.write(fila, i, t.upper(), self.f(bold=True, font_color="#FFFFFF", bg_color=CABECERA, align="center", text_wrap=True, border=1, border_color="#FFFFFF"))


def _num(x):
    return None if x is None else float(x)


def _estado(l, dia):
    if not l.vencimiento:
        return ""
    d = (l.vencimiento - dia).days
    return "Vencida" if d < 0 else "Próxima" if d < PRONTO else "Vigente"


def _ordenadas(pool):
    orden = {"poliza": 0, "otra": 1, "prestamo": 2, "aval": 3}
    return sorted(pool.lineas, key=lambda l: (orden[l.clase], l.vencimiento or date.max, l.banco))


def _operaciones(L, pool, con_tipos=True, interno=True):
    """La tabla base: una fila por operación. Devuelve (hoja, primera fila, última, columnas)."""
    ls = _ordenadas(pool)
    cols = [("id", "ID", 9, 0), ("banco", "ENTIDAD", 18, 0), ("tipo", "TIPO PRODUCTO", 21, 0), ("producto", "NOMBRE", 21, 0), ("plazo", "CLASE", 13, 0),
            ("limite", "IMPORTE LÍMITE", 15, 1), ("dispuesto", "SALDO UTILIZADO", 15, 1), ("disponible", "DISPONIBLE", 14, 1), ("uso", "% USO", 9, 1)]
    if con_tipos:
        cols += [("fijo", "TIPO INTERÉS", 11, 0), ("interes", "TASA %", 9, 1)]
    cols += [("cuota", "CUOTA", 13, 1), ("cada", "PERIODICIDAD", 14, 0), ("vence", "VENCIMIENTO", 13, 1)]
    if interno:
        cols += [("dias", "DÍAS REST.", 9, 1), ("estado", "ESTADO", 12, 0), ("alerta", "ALERTA", 9, 0)]
    cols += [("garantia", "GARANTÍA", 20, 0), ("dato", "FECHA DATO", 13, 1)]
    ws = L.hoja("Operaciones", "POOL BANCARIO", pool.empresa, len(cols))
    L.cabecera(ws, 4, [c[1:] for c in cols])
    ws.freeze_panes(5, 3)
    C = {c[0]: letra(i) for i, c in enumerate(cols, 1)}
    ws.write(3, 1, "Datos a", L.f(font_color=SUAVE))
    ws.write_datetime(3, 2, _dt(pool.fecha), L.f(bold=True, num_format=FECHA, align="left"))
    ini, fila = 6, 5
    for l in ls:
        n = fila + 1
        base = dict(border=1, border_color=LINEA)
        ws.set_row(fila, 20)
        dias = (l.vencimiento - pool.fecha).days if l.vencimiento else ""
        est, d = _estado(l, pool.fecha), f'{C.get("dias")}{n}'
        texto = {"id": f"OP-{n - 5:03d}", "banco": l.banco, "producto": l.nombre, "tipo": _tipo(l), "plazo": CLASE[l.clase], "limite": _num(l.limite), "dispuesto": _num(l.dispuesto),
                 "fijo": l.fijo, "interes": _num(l.interes / 100) if l.interes is not None else None, "cuota": _num(l.cuota), "cada": PERIODO.get(l.periodo), "vence": l.vencimiento,
                 "garantia": l.garantia, "dato": l.fecha_dato, "disponible": None, "uso": None}
        formula = {"dias": (f'=IF({C["vence"]}{n}="","",{C["vence"]}{n}-$C$4)', dias),
                   "estado": (f'=IF({d}="","",IF({d}<0,"Vencida",IF({d}<{PRONTO},"Próxima","Vigente")))', est),
                   "alerta": (f'=IF({d}="","",IF({d}<0,"⚠️",IF({d}<{PRONTO},"⚡","✓")))', ALERTA[est])}
        if l.clase != "prestamo":
            formula["disponible"] = f'=IF(AND({C["vence"]}{n}<>"",{C["vence"]}{n}<$C$4),0,MAX(0,{C["limite"]}{n}-{C["dispuesto"]}{n}))', _num(_libre(l, pool))
        if l.clase in ("poliza", "otra"):
            formula["uso"] = f'=IF({C["limite"]}{n}=0,0,{C["dispuesto"]}{n}/{C["limite"]}{n})', float(l.uso / 100)
        formato = {"limite": EUR, "dispuesto": EUR, "disponible": EUR, "uso": PCT, "interes": PCT2, "cuota": EURC, "vence": FECHA, "dato": FECHA, "dias": "#,##0"}
        for i, (clave, _, _, num) in enumerate(cols, 1):
            k = dict(base, align="right" if num else "center" if clave in ("id", "plazo", "fijo", "cada", "estado", "alerta") else "left", num_format=formato.get(clave, "General"),
                     bold=clave in ("id", "estado"), indent=int(clave == "garantia"))
            if clave in formula:
                color = _color(clave, formula[clave][1]) if clave in ("uso", "dias") else "#0000FF"
                ws.write_formula(fila, i, formula[clave][0], L.f(**k, font_color=color), formula[clave][1])
            else:
                _pon(ws, fila, i, texto[clave], L.f(**k))
        fila += 1
    fin = max(fila, ini)
    if ls:
        ws.autofilter(4, 1, fila - 1, len(cols))
        _alarma(L, ws, f'{C["uso"]}{ini}:{C["uso"]}{fin}', "uso")
        if interno:
            _alarma(L, ws, f'{C["dias"]}{ini}:{C["dias"]}{fin}', "dias")
    # Totales por clase, con fórmulas
    fila += 1
    for texto, criterio in (("Corto plazo", "Corto plazo"), ("Largo plazo", "Largo plazo"), ("DEUDA TOTAL", None), ("Avales (no son deuda)", "Aval")):
        total = criterio is None
        k = dict(bold=total, bg_color=TOTAL if total else "#FFFFFF") | (dict(top=1, bottom=2, top_color=CABECERA, bottom_color=CABECERA) if total else {})
        for i in range(1, 9):
            ws.write_blank(fila, i, None, L.f(**k))
        ws.set_row(fila, 20)
        ws.write(fila, 2, texto, L.f(**k))
        for clave in ("limite", "dispuesto", "disponible"):
            i = [c[0] for c in cols].index(clave) + 1
            rango, plazo = f"{C[clave]}{ini}:{C[clave]}{fin}", f'{C["plazo"]}{ini}:{C["plazo"]}{fin}'
            x = f'=SUMIFS({rango},{plazo},"{criterio}")' if criterio else f"={C[clave]}{fila - 1}+{C[clave]}{fila}"
            mias = [l for l in ls if (CLASE[l.clase] == criterio if criterio else l.clase != "aval")]
            v = sum(_num({"limite": l.limite, "dispuesto": l.dispuesto, "disponible": 0 if l.clase == "prestamo" else _libre(l, pool)}[clave]) for l in mias)
            ws.write_formula(fila, i, x, L.f(**k, align="right", num_format=RAYA), v)
        fila += 1
    return ws, ini, fin, C


def _tipo(l):
    return {"otra": l.nombre, "aval": "Aval"}.get(l.clase, l.tipo)


def _libre(l, pool):
    return 0 if l.vencimiento and l.vencimiento < pool.fecha else max(0, l.limite - l.dispuesto)


def _dt(d):
    return datetime(d.year, d.month, d.day)


def _pon(ws, f, c, v, fmt):
    if v is None or v == "":
        ws.write_blank(f, c, None, fmt)
    elif isinstance(v, date):
        ws.write_datetime(f, c, _dt(v), fmt)
    elif isinstance(v, str):
        ws.write_string(f, c, v, fmt)  # nunca como fórmula
    else:
        ws.write_number(f, c, v, fmt)


def _color(que, v):
    """Rojo y ámbar: uso por encima del 80 % o el 60 %, y días por debajo de 0 o de 90."""
    if v in (None, ""):
        return TINTA
    return (ROJO if v > .8 else OCRE if v > .6 else TINTA) if que == "uso" else (ROJO if v < 0 else OCRE if v < PRONTO else TINTA)


def _alarma(L, ws, rango, que):
    """El color de `_color`, por si alguien cambia un dato. Las celdas ya llevan el suyo: no todos los visores aplican estas reglas."""
    c = rango.split(":")[0]
    signo, alto, medio = (">", 0.8, 0.6) if que == "uso" else ("<", 0, PRONTO)
    for regla, color in ((f"{c}{signo}{alto}", ROJO), (f"{c}{signo}{medio}", OCRE), ("TRUE", TINTA)):
        ws.conditional_format(rango, {"type": "formula", "criteria": f"=AND(ISNUMBER({c}),{regla})", "stop_if_true": True, "format": L.wb.add_format({"font_color": color})})


def _hoja_calendario(L, pool, P):
    """Las operaciones con vencimiento, de la más cercana a la más lejana. Todo son enlaces a Operaciones."""
    ws = L.hoja("Calendario", "📅  CALENDARIO DE VENCIMIENTOS", "Próximas renovaciones y vencimientos, por fecha", 8)
    L.cabecera(ws, 4, [("ID OPERACIÓN", 14, 0), ("ENTIDAD", 18, 0), ("PRODUCTO", 22, 0), ("NOMBRE", 22, 0), ("SALDO UTILIZADO", 16, 1), ("VENCIMIENTO", 14, 1), ("DÍAS RESTANTES", 14, 1), ("ESTADO", 13, 0)])
    filas = _por_fecha(pool, P)
    for f, (n, l) in enumerate(filas, 5):
        ws.set_row(f, 20)
        for i, (col, v, nf, lado) in enumerate((("id", f"OP-{n - 5:03d}", "General", "center"), ("banco", l.banco, "General", "left"), ("tipo", _tipo(l), "General", "left"),
                                                ("producto", l.nombre, "General", "left"), ("dispuesto", float(l.dispuesto), EUR, "right"), ("vence", _serie(l.vencimiento), FECHA, "right"),
                                                ("dias", (l.vencimiento - pool.fecha).days, "#,##0", "right"), ("estado", _estado(l, pool.fecha), "General", "center")), 1):
            ws.write_formula(f, i, f"=Operaciones!{P[3][col]}{n}", L.f(border=1, border_color=LINEA, num_format=nf, align=lado, bold=i in (1, 8), font_color=_color("dias", v) if col == "dias" else TINTA), v)
    if filas:
        _alarma(L, ws, f"H6:H{5 + len(filas)}", "dias")


def _por_fecha(pool, P):
    return sorted(((n, l) for n, l in enumerate(_ordenadas(pool), P[1]) if l.vencimiento), key=lambda x: x[1].vencimiento)


def _serie(d):
    return (_dt(d) - datetime(1899, 12, 30)).days


def _hoja_pagos(L, pool):
    """Tabla larga: una fila por pago futuro. Es la que alimenta el calendario."""
    ws = L.hoja("Pagos", "PAGOS PENDIENTES", "Todos los pagos que quedan, uno por fila", 8)
    L.cabecera(ws, 4, [("Fecha", 13, 0), ("Banco", 18, 0), ("Producto", 24, 0), ("Concepto", 16, 0), ("Sale del banco", 15, 1), ("Interés", 13, 1), ("Capital", 14, 1), ("Queda por pagar", 15, 1)])
    filas = [(f, b, n, "Cuota", c, i, k, p) for f, b, n, c, i, k, p in pool.pagos]
    filas += [(l.vencimiento, l.banco, l.nombre, "Renovación", None, None, None, l.dispuesto) for l in pool.lineas if l.clase in ("poliza", "otra") and l.vencimiento and l.vencimiento >= pool.fecha]
    filas.sort(key=lambda x: (x[0], x[1], x[2]))
    for n, fila in enumerate(filas, 5):
        renueva = fila[3] == "Renovación"
        for i, v in enumerate(fila, 1):
            k = dict(border=1, border_color=LINEA, align="left" if i in (1, 2, 3, 4) else "right", num_format=FECHA if i == 1 else EURC)
            if renueva:
                k |= {"bg_color": "#FFE1E1", "bold": True}
            _pon(ws, n, i, v if i < 5 else _num(v), L.f(**k))
    if filas:
        ws.autofilter(4, 1, 4 + len(filas), 8)
    return 6, max(6, 5 + len(filas))


def _hoja_cuotas(L, pool, v_ini, v_fin):
    """Productos en filas y 12 meses en columnas, con SUMIFS sobre Pagos."""
    ws = L.hoja("Cuotas", "CUOTAS DE LOS PRÓXIMOS 12 MESES", "Lo que saldrá del banco cada mes, con el IVA del leasing", 16)
    meses = [m for m, *_ in pool.calendario]
    L.cabecera(ws, 4, [("Banco", 18, 0), ("Producto", 22, 0)] + [("", 10.5, 1)] * 12 + [("12 meses", 12, 1), ("Después", 12, 1)])
    for i, m in enumerate(meses, 3):
        ws.write_datetime(4, i, _dt(m), L.f(bold=True, font_color="#FFFFFF", bg_color=CABECERA, align="center", border=1, border_color="#FFFFFF", num_format="[$-C0A]mmm yy"))
    ls = [l for l in _ordenadas(pool) if l.clase == "prestamo"]

    def r(c):
        return f"Pagos!${c}${v_ini}:${c}${v_fin}"
    raya = RAYA
    for n, l in enumerate(ls, 5):
        ws.set_row(n, 21)
        k = dict(border=1, border_color=LINEA)
        ws.write_string(n, 1, l.banco, L.f(**k, bold=True))
        ws.write_string(n, 2, l.nombre, L.f(**k))
        mios = [p for p in pool.pagos if (p[1], p[2]) == (l.banco, l.nombre)]
        base = f'{r("F")},{r("C")},$B{n + 1},{r("D")},$C{n + 1},{r("B")}'
        for i, m in enumerate(meses, 3):
            sig = suma_meses(m, 1)
            ws.write_formula(n, i, f'=SUMIFS({base},">="&{letra(i)}$5,{r("B")},"<"&EDATE({letra(i)}$5,1))', L.f(**k, align="right", num_format=raya),
                             float(sum(p[3] for p in mios if m <= p[0] < sig)))
        fin = suma_meses(meses[-1], 1)
        ws.write_formula(n, 15, f"=SUM(D{n + 1}:O{n + 1})", L.f(**k, align="right", num_format=raya, bold=True), float(sum(p[3] for p in mios if meses[0] <= p[0] < fin)))
        ws.write_formula(n, 16, f'=SUMIFS({base},">="&EDATE($O$5,1))', L.f(**k, align="right", num_format=raya, font_color=SUAVE), float(sum(p[3] for p in mios if p[0] >= fin)))
    t = 5 + len(ls)
    ws.set_row(t, 23)
    for i in range(1, 17):
        ws.write_blank(t, i, None, L.f(bg_color=TOTAL))
    ws.write(t, 1, "Total", L.f(bold=True, bg_color=TOTAL))
    for i in range(3, 17):
        if i < 15:
            v = float(pool.calendario[i - 3][1])
        else:
            v = float(sum(p[3] for p in pool.pagos if (p[0] < suma_meses(meses[-1], 1)) == (i == 15)))
        ws.write_formula(t, i, f"=SUM({letra(i)}6:{letra(i)}{t})" if ls else "=0", L.f(bold=True, bg_color=TOTAL, align="right", num_format=raya), v)
    if ls:
        ws.conditional_format(5, 3, t - 1, 14, {"type": "2_color_scale", "min_type": "num", "min_value": 0, "min_color": "#FFFFFF", "max_color": "#7FD7F7"})
    ws.freeze_panes(5, 3)
    return t + 1


def _hoja_costes(L, pool, P):
    ws = L.hoja("Costes", "COSTE POR ENTIDAD", f"Intereses y comisiones del {fecha_es(suma_dia(pool.coste_desde))} al {fecha_es(pool.fecha)}", 11)
    L.cabecera(ws, 4, [("Banco", 20, 0), ("En cuentas", 14, 1), ("Corto plazo", 14, 1), ("Largo plazo", 14, 1), ("Deuda total", 14, 1), ("% de la deuda", 12, 1), ("Avales", 12, 1),
                       ("Intereses", 12, 1), ("Comisiones", 12, 1), ("Coste total", 12, 1), ("Coste anual aprox.", 16, 1)])
    _, ini, fin, C = P
    deuda = pool.por_banco
    bancos = list(deuda) + sorted({c.banco for c, _ in pool.saldos} | set(pool.costes) | {l.banco for l in pool.lineas} - set(deuda))
    bancos = list(dict.fromkeys(bancos))
    t = 6 + len(bancos)
    dias = (pool.fecha - pool.coste_desde).days
    for n, b in enumerate(bancos, 6):
        k = dict(border=1, border_color=LINEA)
        ws.set_row(n - 1, 21)
        corto, largo = deuda.get(b, (0, 0))
        aval = sum(l.dispuesto for l in pool.lineas if l.clase == "aval" and l.banco == b)
        coste = pool.costes.get(b)
        e = L.f(**k, align="right", num_format=RAYA)
        ws.write_string(n - 1, 1, b, L.f(**k, bold=True))
        ws.write_number(n - 1, 2, float(sum(s for c, s in pool.saldos if c.banco == b and s is not None)), e)
        for i, (plazo, v) in enumerate((("Corto plazo", corto), ("Largo plazo", largo)), 3):
            ws.write_formula(n - 1, i, _suma(C, ini, fin, b, n, plazo), e, float(v))
        ws.write_formula(n - 1, 5, f"=D{n}+E{n}", L.f(**k, align="right", num_format=EUR, bold=True), float(corto + largo))
        ws.write_formula(n - 1, 6, f"=IF($F${t}=0,0,F{n}/$F${t})", L.f(**k, align="right", num_format=PCT), float((corto + largo) / pool.deuda) if pool.deuda else 0)
        ws.write_formula(n - 1, 7, _suma(C, ini, fin, b, n, "Aval"), e, float(aval))
        ws.write_number(n - 1, 8, _num(coste.intereses) if coste else 0, e)
        ws.write_number(n - 1, 9, _num(coste.comisiones) if coste else 0, e)
        ws.write_formula(n - 1, 10, f"=I{n}+J{n}", e, _num(coste.total) if coste else 0)
        if coste and coste.completo and coste.deuda_media > 0:
            ws.write_number(n - 1, 11, float(coste.total / coste.deuda_media * 365 / dias), L.f(**k, align="right", num_format="0.0%"))
        else:
            ws.write_string(n - 1, 11, "n. d.", L.f(**k, align="right", font_color=SUAVE))
    ws.set_row(t - 1, 23)
    ws.write(t - 1, 1, "Total", L.f(bold=True, bg_color=TOTAL))
    sumas = [sum(s for _, s in pool.saldos if s is not None), sum(x[0] for x in deuda.values()), sum(x[1] for x in deuda.values()), pool.deuda, 1 if pool.deuda else 0,
             sum(l.dispuesto for l in pool.lineas if l.clase == "aval")] + [sum(getattr(c, a) for c in pool.costes.values()) for a in ("intereses", "comisiones", "total")]
    for i, v in enumerate(sumas, 2):
        ws.write_formula(t - 1, i, f"=SUM({letra(i)}6:{letra(i)}{t - 1})", L.f(bold=True, bg_color=TOTAL, align="right", num_format=PCT if i == 6 else EUR), float(v))
    ws.write_blank(t - 1, 11, None, L.f(bg_color=TOTAL))
    ws.write(t + 1, 1, "Coste anual aprox.: intereses y comisiones de los tres meses sobre la deuda media, llevado a un año. No es la TAE. n. d.: faltan datos.", L.f(font_color=SUAVE))
    return bancos, t


def suma_dia(d):
    return d + timedelta(1)


def _suma(C, ini, fin, banco, n, plazo):
    def r(c):
        return f"Operaciones!${C[c]}${ini}:${C[c]}${fin}"
    return f'=SUMIFS({r("dispuesto")},{r("banco")},$B{n},{r("plazo")},"{plazo}")'


def _hoja_avisos(L, avisos):
    ws = L.hoja("Avisos", "⚠️  AVISOS", f"{len(avisos)} avisos", 4, ROJO)
    L.cabecera(ws, 4, [("Nivel", 13, 0), ("Aviso", 34, 0), ("Dónde", 34, 0), ("Detalle", 95, 0)])
    for n, a in enumerate(avisos, 5):
        ws.set_row(n, 34)
        k = dict(border=1, border_color=LINEA, text_wrap=True)
        ws.write_string(n, 1, NIVEL[a.nivel], L.f(**k, bold=True, font_color={"critico": ROJO, "atencion": OCRE, "info": SUAVE}[a.nivel]))
        ws.write_string(n, 2, a.titulo, L.f(**k, bold=True))
        ws.write_string(n, 3, a.doc, L.f(**k))
        ws.write_string(n, 4, a.texto, L.f(**k))


def _hoja_calculos(L, pool, P, bancos):
    """Datos de los gráficos. Devuelve los rangos de cada bloque."""
    ws = L.hoja("Cálculos", "CÁLCULOS", "Alimenta los gráficos del Dashboard. No hace falta tocar nada", 15, "#BFBFBF")
    ls = [l for l in pool.lineas if l.clase != "aval"]
    cab = L.f(bold=True, font_color="#FFFFFF", bg_color=CABECERA, align="center")
    ws.set_column(1, 14, 17)
    ws.set_column(4, 4, 3)
    ws.set_column(7, 7, 3)
    ws.set_column(10, 10, 3)
    ws.set_column(13, 13, 3)

    def r(c):
        return _rango(P, c)

    def bloque(col, titulos, filas):
        for i, t in enumerate(titulos):
            ws.write(4, col + i, t, cab)
        for n, (nombre, *celdas) in enumerate(filas, 5):
            ws.write_string(n, col, nombre, L.f())
            for i, (x, v) in enumerate(celdas, 1):
                ws.write_formula(n, col + i, x, L.f(num_format=EUR), v)
        return 6, 5 + len(filas)

    filas = []
    for n, b in enumerate(bancos, 6):
        mias = [l for l in ls if l.banco == b]
        filas.append((b, (f'=SUMIFS({r("dispuesto")},{r("banco")},$B{n},{r("plazo")},"<>Aval")', float(sum(l.dispuesto for l in mias))),
                      (f'=SUMIFS({r("disponible")},{r("banco")},$B{n},{r("plazo")},"<>Aval")', float(sum(_libre(l, pool) for l in mias if l.clase != "prestamo")))))
    entidad = bloque(1, ("ENTIDAD", "UTILIZADO", "DISPONIBLE"), filas)
    tipos = {}
    for l in ls:
        tipos[_tipo(l)] = tipos.get(_tipo(l), 0) + l.dispuesto
    producto = bloque(5, ("PRODUCTO", "SALDO"), [(t, (f'=SUMIFS({r("dispuesto")},{r("tipo")},$F{n},{r("plazo")},"<>Aval")', float(v)))
                                                 for n, (t, v) in enumerate(sorted(tipos.items(), key=lambda x: -x[1]), 6)])
    coste = bloque(8, ("ENTIDAD", "COSTE ANUAL"), [(b, (f'=SUMPRODUCT(({r("banco")}=$I{n})*({r("plazo")}<>"Aval")*{r("dispuesto")}*{r("interes")})',
                                                        float(sum(l.dispuesto * (l.interes or 0) / 100 for l in ls if l.banco == b)))) for n, b in enumerate(bancos, 6)])
    ws.write(4, 11, "DÍA", cab)
    ws.write(4, 12, "DISPONIBLE", cab)
    for n, (d, v) in enumerate(pool.liquidez, 5):
        ws.write_datetime(n, 11, _dt(d), L.f(num_format=FECHA, align="right"))
        ws.write_number(n, 12, float(v), L.f(num_format=EUR, align="right"))
    return {"entidad": entidad, "producto": producto, "coste": coste, "liquidez": (6, 5 + len(pool.liquidez))}


def _rango(P, c):
    _, ini, fin, C = P
    return f"Operaciones!${C[c]}${ini}:${C[c]}${fin}"


def _hoja_instrucciones(L):
    ws = L.wb.add_worksheet("Instrucciones")
    ws.hide_gridlines(2)
    ws.set_tab_color("#2874A6")
    ws.set_column(0, 0, 3)
    ws.set_column(1, 1, 95)
    ws.set_row(1, 30)
    ws.write(1, 1, "📖  GUÍA DE USO", L.f(font_size=16, bold=True, font_color=TITULO))
    f = 3
    for titulo, lineas in (
            ("QUÉ HAY EN CADA HOJA", ("Dashboard: lo importante, de un vistazo", "Operaciones: cada póliza, préstamo y línea, una por fila", "Calendario: qué vence y cuándo", "Cuotas: lo que pagarás cada mes",
                                      "Pagos: todos los recibos que quedan, uno a uno", "Costes: intereses y comisiones de cada banco", "Avisos: qué mirar", "Cálculos: datos de los gráficos")),
            ("CÓMO SE ACTUALIZA", ("1. Guarda los extractos nuevos en la carpeta extractos", "2. Si cambia un contrato, corrígelo en financiacion.xlsx", "3. Pide a Claude el pool otra vez: crea un Excel nuevo con la fecha de los datos")),
            ("ALERTAS", ("✓  Vigente", f"⚡  Próxima: vence en menos de {PRONTO} días", "⚠️  Vencida")),
            ("CÓMO LEER EL DASHBOARD", ("Exposición total: lo que debes. Los avales no cuentan", "Capacidad libre: lo que queda sin usar en pólizas y líneas", "Ratio de uso: parte usada de pólizas y líneas. Los préstamos no cuentan",
                                        "Coste medio: el interés de cada operación, según su saldo. No incluye comisiones")),
            ("HECHO POR", ("Pool Bancario con Claude, de Isaac Romà · isaacroma.com",))):
        ws.set_row(f, 22)
        ws.write(f, 1, "  " + titulo, L.f(font_size=11, bold=True, font_color="#FFFFFF", bg_color="#2874A6"))
        for i, t in enumerate(lineas, 1):
            ws.set_row(f + i, 18)
            ws.write_string(f + i, 1, t, L.f(font_color="#2C3E50", indent=1, left=1, right=1, bottom=int(i == len(lineas)), left_color=LINEA, right_color=LINEA, bottom_color=LINEA))
        f += len(lineas) + 2
    ws.set_paper(9)
    ws.fit_to_pages(1, 1)


def _hoja_plantillas(L):
    ws = L.hoja("Más plantillas", "MÁS PLANTILLAS PARA TU EMPRESA", "De planillasexcel.es, la tienda de Isaac Romà. Son de pago y no hacen falta para usar este pool", 3, AZUL)
    L.cabecera(ws, 4, [("Plantilla", 36, 0), ("Para qué sirve", 74, 0), ("Enlace", 18, 0)])
    enlace = dict(font_color="#0077AD", underline=1, bold=True, align="center")
    for f, (nombre, que, url) in enumerate(PLANTILLAS, 5):
        k = dict(border=1, border_color=LINEA, bg_color=CEBRA if f % 2 == 0 else "#FFFFFF")
        ws.set_row(f, 30)
        ws.write_string(f, 1, nombre, L.f(**k, bold=True, indent=1))
        ws.write_string(f, 2, que, L.f(**k, text_wrap=True, indent=1))
        ws.write_url(f, 3, url, L.f(**k, **enlace), "Ver plantilla")
    f = 6 + len(PLANTILLAS)
    ws.set_row(f, 26)
    ws.merge_range(f, 1, f, 3, "", L.f())
    ws.write_url(f, 1, TIENDA, L.f(bg_color=AZUL, font_color="#FFFFFF", bold=True, align="center", font_size=11), "Ver toda la tienda en planillasexcel.es")
    nombre, que, url = ARTICULO
    f += 2
    ws.set_row(f, 34)
    k = dict(border=1, border_color=LINEA, bg_color=NOTA)
    ws.write_string(f, 1, nombre, L.f(**k, bold=True, indent=1))
    ws.write_string(f, 2, que, L.f(**k, text_wrap=True, indent=1))
    ws.write_url(f, 3, url, L.f(**k, **enlace), "Leer artículo")


# --- Dashboard ---
# Dos bloques de siete columnas. La cuarta de cada bloque separa las tarjetas; en las tablas, la columna central une tres.
# Todas las filas de tablas miden lo mismo: así cada bloque apila las suyas sin dejar huecos.
# Los gráficos van al final, porque algunos visores los enseñan aparte y dejarían el sitio en blanco.
IZQ, DER, ANCHOS = 1, 9, (100, 88, 28, 10, 44, 80, 86)
ANCHO, ALTO, MAXIMO = sum(ANCHOS), 22, 8


def _une(ws, f, a, b, fmt, v="", formula=None):
    if b > a:
        ws.merge_range(f, a, f, b, "", fmt)
    if formula:
        ws.write_formula(f, a, formula, fmt, v)
    else:
        _pon(ws, f, a, v, fmt)


def _marco(L, ws, f, a, b, color, v, formula=None, **k):
    """Celdas unidas con borde solo por fuera: si lo lleva cada celda, algunos visores pintan rayas por dentro."""
    ws.merge_range(f, a, f, b, "", L.f(**k))
    for c in range(a + 1, b + 1):
        ws.write_blank(f, c, None, L.f(**k, **(dict(right=2, right_color=color) if c == b else {})))
    fmt = L.f(**k, left=2, left_color=color)
    if formula:
        ws.write_formula(f, a, formula, fmt, v)
    else:
        _pon(ws, f, a, v, fmt)


def _seccion(L, ws, f, a, b, titulo, color):
    _une(ws, f, a, b, L.f(bg_color=color, font_color="#FFFFFF", bold=True, font_size=11), "  " + titulo)


def _fila(L, ws, f, tramos, valores, **base):
    """valores: [(valor, fórmula o None, formato extra)]"""
    for (a, b), (v, x, k) in zip(tramos, valores):
        k = {"font_name": "Calibri"} | base | k
        if k.get("align") == "right":
            k["shrink"] = True  # un importe largo se encoge en vez de salir como ####
        _une(ws, f, a, b, L.f(**k, **({} if "indent" in k else {"indent": int(k.get("align") is None)})), v, x)


def _tramos(c, ancha=False):
    """Columnas de una tabla de cinco. Con `ancha`, la segunda ocupa más: es para nombres de producto."""
    return [(c, c), (c + 1, c + 2), (c + 3, c + 4), (c + 5, c + 5), (c + 6, c + 6)] if ancha else [(c, c), (c + 1, c + 1), (c + 2, c + 4), (c + 5, c + 5), (c + 6, c + 6)]


def _titulos(L, ws, f, tramos, textos, color):
    _fila(L, ws, f, tramos, [(t, None, {}) for t in textos], font_name="Arial", font_size=8, bold=True, font_color="#FFFFFF", bg_color=color, align="center")


def _grafico(L, tipo, titulo, **k):
    g = L.wb.add_chart({"type": tipo, **k})
    g.set_title({"name": titulo, "overlay": False, "name_font": {"name": "Calibri", "size": 12, "bold": True, "color": "#333333"}})
    g.set_size({"width": ANCHO, "height": 250})
    g.set_chartarea({"border": {"color": LINEA}, "fill": {"color": "#FFFFFF"}})
    g.set_plotarea({"fill": {"none": True}})
    g.set_legend({"none": True})
    return g


LETRA_EJE = {"name": "Calibri", "size": 9, "color": "#595959"}
EJE = {"num_font": LETRA_EJE, "line": {"color": LINEA}, "major_tick_mark": "none"}
VALORES = {"num_font": LETRA_EJE, "line": {"none": True}, "major_tick_mark": "none", "num_format": '#,##0 "€"', "major_gridlines": {"visible": True, "line": {"color": "#E5E5E5", "width": .75}}}
LEYENDA = {"position": "bottom", "font": {"name": "Calibri", "size": 10, "color": "#333333"}}


def _rosco(L, titulo, categorias, valores, n):
    g = _grafico(L, "doughnut", titulo)
    g.add_series({"categories": categorias, "values": valores, "points": [{"fill": {"color": SERIE[i % 5]}, "border": {"color": "#FFFFFF", "width": 2}} for i in range(n)],
                  "data_labels": {"percentage": True, "font": {"name": "Calibri", "size": 10, "bold": True, "color": TINTA}}})
    g.set_hole_size(60)
    g.set_legend(LEYENDA | {"position": "right" if n > 3 else "bottom"})
    return g


def _tarjetas(L, ws, pool, P):
    d, p = _rango(P, "dispuesto"), _rango(P, "plazo")
    uso, tasa = float(pool.uso / 100), pool.tasa_media
    corto = f'{p},"Corto plazo"'
    pie_uso = '=IF({0}>0.8,"⚠ Superior al 80%",IF({0}>0.6,"⚡ Uso moderado","✓ Ratio saludable"))'
    limite = f'SUMIFS({_rango(P, "limite")},{corto})'
    t = [("EXPOSICIÓN TOTAL", f'=SUMIFS({d},{p},"<>Aval")', float(pool.deuda), EUR, AZUL, "#F0F9FF", "Lo que debes, sin avales", None),
         ("CAPACIDAD LIBRE", f'=SUMIFS({_rango(P, "disponible")},{corto})', float(pool.libre), EUR, VERDE, "#F0FFF4", "Sin usar en pólizas y líneas", None),
         ("RATIO DE USO", f"=IF({limite}=0,0,SUMIFS({d},{corto})/{limite})", uso, PCT, *((ROJO, "#FFF5F5") if uso > .8 else (MORADO, "#F6F4FF")),
          ("⚠ Superior al 80%" if uso > .8 else "⚡ Uso moderado" if uso > .6 else "✓ Ratio saludable"), pie_uso),
         ("COSTE MEDIO POND.", _f_tasa(P), "n. d." if tasa is None else float(tasa / 100), PCT2, AMBAR, "#FFFBF0", "Interés, ponderado por saldo", None)]
    for f, alto in ((4, 24), (5, 44), (6, 22)):
        ws.set_row_pixels(f, alto)
    for (nombre, x, v, nf, color, tinte, pie, x_pie), c in zip(t, (IZQ, IZQ + 4, DER, DER + 4)):
        _marco(L, ws, 4, c, c + 2, color, nombre, align="center", bg_color=color, font_color="#FFFFFF", bold=True, font_size=9)
        _marco(L, ws, 5, c, c + 2, color, v, x, align="center", font_color=color, bold=True, font_size=20, num_format=nf, shrink=True)
        _marco(L, ws, 6, c, c + 2, color, pie, x_pie and x_pie.format(f"${letra(c)}$6"), align="center", bottom=2, bottom_color=color, bg_color=tinte, font_color=SUAVE, font_name="Calibri", font_size=9)


def _f_tasa(P, *criterio):
    """Interés medio ponderado. Las operaciones sin interés no cuentan."""
    d, i, p = _rango(P, "dispuesto"), _rango(P, "interes"), _rango(P, "plazo")
    extra = "".join(f"*({_rango(P, c)}={v})" for c, v in criterio)
    return f'=IFERROR(SUMPRODUCT(({p}<>"Aval"){extra}*{d}*{i})/SUMPRODUCT(({p}<>"Aval"){extra}*ISNUMBER({i})*{d}),"n. d.")'


def _dashboard(L, ws, pool, avisos, P, bancos, K, t_cuotas):
    ws.hide_gridlines(2)
    ws.set_tab_color(AZUL)
    for c, ancho in ((0, 14), (8, 10), (16, 14)):
        ws.set_column_pixels(c, c, ancho)
    for c in (IZQ, DER):
        for i, ancho in enumerate(ANCHOS):
            ws.set_column_pixels(c + i, c + i, ancho)
    for f, alto in enumerate((8, 38, 22, 8)):
        ws.set_row_pixels(f, alto)
    ws.write_string(1, 1, "CONTROL INTEGRAL POOL BANCARIO", L.f(font_size=22, bold=True, font_color=AZUL))
    ws.write_string(2, 1, f"{pool.empresa or 'Panel de financiación bancaria'}  ·  Datos a {fecha_es(pool.fecha)}", L.f(font_color=SUAVE))
    _tarjetas(L, ws, pool, P)
    for f, alto in ((7, 8), (8, 26), (9, 8)):
        ws.set_row_pixels(f, alto)
    if avisos:
        ws.merge_range(8, 1, 8, 15, "", L.f())
    izq = _entidades(L, ws, pool, P, bancos, K, 10)
    izq, tipos = _fijo_variable(L, ws, pool, P, izq + 1)
    izq = _dinero(L, ws, pool, P, izq + 1)
    izq = _cuotas(L, ws, pool, t_cuotas, izq + 1)
    der = _vencimientos(L, ws, pool, P, 10)
    der = _costes(L, ws, pool, P, K, der + 1)
    f = max(izq, der) + 1
    for i in range(10, f):
        ws.set_row_pixels(i, ALTO)
    if avisos:
        k = L.f(bold=True, font_color="#8A5300", bg_color="#FFF3D6", align="center", underline=0)
        for c in range(1, 16):
            ws.write_blank(8, c, None, k)
        ws.write_url(8, 1, f"internal:'Dashboard'!B{f + 1}", k, "⚠️  1 aviso. Está más abajo" if len(avisos) == 1 else f"⚠️  {len(avisos)} avisos. Están más abajo")
        f = _avisos_abajo(L, ws, avisos, f)
    else:
        _une(ws, 8, 1, 15, L.f(bold=True, font_color="#00803A", bg_color="#F0FFF4", align="center"), "✓  No hay avisos")
    fin = _graficos(L, ws, pool, K, tipos, t_cuotas, f + 1)
    ws.set_portrait()
    ws.set_paper(9)
    ws.print_area(0, 0, fin, 16)
    ws.fit_to_pages(1, 1)
    ws.set_margins(.3, .3, .3, .3)
    ws.center_horizontally()
    ws.activate()


def _resto(L, ws, f, c, n, hoja):
    """Si no caben todas las filas, lo dice."""
    if n <= MAXIMO:
        return f
    _une(ws, f, c, c + 6, L.f(font_name="Calibri", font_color=SUAVE, italic=True, align="center"), f"{n - MAXIMO} más en la hoja {hoja}")
    return f + 1


def _total(color, tinte, fuente):
    return dict(bold=True, font_color=fuente, bg_color=tinte, top=1, bottom=2, top_color=color, bottom_color=color)


DR = {"align": "right"}


def _entidades(L, ws, pool, P, bancos, K, f):
    t = _tramos(IZQ)
    _seccion(L, ws, f, IZQ, IZQ + 6, "📊  EXPOSICIÓN POR ENTIDAD", AZUL)
    _titulos(L, ws, f + 1, t, ("ENTIDAD", "UTILIZADO", "DISPONIBLE", "% USO", "COSTE %"), "#0090D0")
    ini = f = f + 2
    banco, lim, disp = _rango(P, "banco"), _rango(P, "limite"), _rango(P, "dispuesto")
    corto = f'{_rango(P, "plazo")},"Corto plazo"'
    for j, b in enumerate(bancos[:MAXIMO]):
        n, k = f + 1, K["entidad"][0] + j
        mias = [l for l in pool.lineas if l.banco == b and l.clase != "aval"]
        lineas = [l for l in mias if l.clase != "prestamo"]
        limite, tasa = sum(l.limite for l in lineas), tasa_media(mias)
        uso = float(sum(l.dispuesto for l in lineas) / limite) if limite else None
        _fila(L, ws, f, t, [(b, f"='Cálculos'!B{k}", {"bold": True}), (float(sum(l.dispuesto for l in mias)), f"='Cálculos'!C{k}", DR | {"num_format": EUR}),
                            (float(sum(_libre(l, pool) for l in lineas)), f"='Cálculos'!D{k}", DR | {"num_format": RAYA, "font_color": VERDE}),
                            ("–" if uso is None else uso, f'=IFERROR(SUMIFS({disp},{banco},B{n},{corto})/SUMIFS({lim},{banco},B{n},{corto}),"–")', DR | {"num_format": PCT, "bold": True, "font_color": _color("uso", uso)}),
                            ("n. d." if tasa is None else float(tasa / 100), _f_tasa(P, ("banco", f"B{n}")), DR | {"num_format": PCT2})], bg_color=CEBRA if j % 2 else "#FFFFFF")
        f += 1
    if bancos:
        _alarma(L, ws, f"{letra(t[3][0])}{ini + 1}:{letra(t[3][0])}{f}", "uso")
    f, tasa = _resto(L, ws, f, IZQ, len(bancos), "Costes"), pool.tasa_media
    _fila(L, ws, f, t, [("TOTAL", None, {}), (float(pool.deuda), "=B6", DR | {"num_format": EUR}), (float(pool.libre), "=F6", DR | {"num_format": RAYA, "font_color": VERDE}),
                        (float(pool.uso / 100), "=J6", DR | {"num_format": PCT}), ("n. d." if tasa is None else float(tasa / 100), "=N6", DR | {"num_format": PCT2})], **_total(AZUL, "#F0F9FF", "#0077AD"))
    return f + 1


def _vencimientos(L, ws, pool, P, f):
    t, C = _tramos(DER), P[3]
    _seccion(L, ws, f, DER, DER + 6, "📅  CALENDARIO DE VENCIMIENTOS", ROJO)
    _titulos(L, ws, f + 1, t, ("ID", "ENTIDAD", "VENCIMIENTO", "DÍAS REST.", "ESTADO"), "#9B0000")
    ini = f = f + 2
    todas = _por_fecha(pool, P)
    for n, l in todas[:MAXIMO]:
        dias, est, d = (l.vencimiento - pool.fecha).days, _estado(l, pool.fecha), f"{letra(t[3][0])}{f + 1}"
        fondo, color = {"Vencida": ("#FFE1E1", ROJO), "Próxima": ("#FFF3D6", "#8A5300")}.get(est, (CEBRA if (f - ini) % 2 else "#FFFFFF", TINTA))
        _fila(L, ws, f, t, [(f"OP-{n - 5:03d}", f"=Operaciones!{C['id']}{n}", {"bold": True}), (l.banco, f"=Operaciones!{C['banco']}{n}", {"indent": 0}),
                            (_serie(l.vencimiento), f"=Operaciones!{C['vence']}{n}", {"num_format": FECHA, "align": "center"}), (dias, f"=Operaciones!{C['dias']}{n}", {"num_format": "#,##0", "align": "center", "bold": True}),
                            (ESTADO[est], f'=IF({d}<0,"⚠️ VENCIDA",IF({d}<{PRONTO},"⚡ PRÓXIMA","✅ VIGENTE"))', {"bold": True, "align": "center", "font_size": 9})], bg_color=fondo, font_color=color)
        f += 1
    if todas:
        d = f"${letra(t[3][0])}{ini + 1}"
        for regla, fondo, color in ((f"{d}<0", "#FFE1E1", ROJO), (f"{d}<{PRONTO}", "#FFF3D6", "#8A5300"), ("TRUE", None, TINTA)):
            ws.conditional_format(ini, DER, f - 1, DER + 6, {"type": "formula", "criteria": f"={regla}", "stop_if_true": True, "format": L.wb.add_format({"font_color": color} | ({"bg_color": fondo} if fondo else {}))})
    return _resto(L, ws, f, DER, len(todas), "Calendario")


def _costes(L, ws, pool, P, K, f):
    C, t = P[3], _tramos(DER, True)
    _seccion(L, ws, f, DER, DER + 6, "💰  ESTRUCTURA DE COSTES", AMBAR)
    _titulos(L, ws, f + 1, t, ("ENTIDAD", "PRODUCTO", "TASA %", "SALDO", "COSTE ANUAL"), "#D99400")
    ini = f = f + 2
    ls = [(n, l) for n, l in enumerate(_ordenadas(pool), P[1]) if l.clase != "aval"]
    tasa_c, saldo_c = letra(t[2][0]), letra(t[3][0])
    for n, l in sorted(ls, key=lambda x: -(x[1].dispuesto * (x[1].interes or 0)))[:MAXIMO]:
        tiene = l.interes is not None
        _fila(L, ws, f, t, [(l.banco, f"=Operaciones!{C['banco']}{n}", {"bold": True}), (l.nombre, f"=Operaciones!{C['producto']}{n}", {"shrink": True}),
                            (float(l.interes / 100) if tiene else "n. d.", f'=IF(Operaciones!{C["interes"]}{n}="","n. d.",Operaciones!{C["interes"]}{n})', DR | {"num_format": PCT2}),
                            (float(l.dispuesto), f"=Operaciones!{C['dispuesto']}{n}", DR | {"num_format": EUR}),
                            (float(l.dispuesto * l.interes / 100) if tiene else "n. d.", f'=IF(ISNUMBER({tasa_c}{f + 1}),{tasa_c}{f + 1}*{saldo_c}{f + 1},"n. d.")', DR | {"num_format": EUR, "bold": True})],
              bg_color=CEBRA if (f - ini) % 2 else "#FFFFFF")
        f += 1
    f, tasa, (a, z) = _resto(L, ws, f, DER, len(ls), "Operaciones"), pool.tasa_media, K["coste"]
    anual = float(sum(l.dispuesto * (l.interes or 0) / 100 for _, l in ls))
    _fila(L, ws, f, t, [("TOTAL", None, {}), ("", None, {}), ("n. d." if tasa is None else float(tasa / 100), "=N6", DR | {"num_format": PCT2}), (float(pool.deuda), "=B6", DR | {"num_format": EUR}),
                        (anual, f"=SUM('Cálculos'!J{a}:J{z})", DR | {"num_format": EUR})], **_total(AMBAR, "#FFFBF0", "#8A5300"))
    return f + 1


def _fijo_variable(L, ws, pool, P, f):
    """Devuelve la fila siguiente y las filas de los datos, para el gráfico."""
    t, ls = _tramos(IZQ), [l for l in pool.lineas if l.clase != "aval"]
    _seccion(L, ws, f, IZQ, IZQ + 6, "🔄  INTERÉS FIJO O VARIABLE", VERDE)
    _titulos(L, ws, f + 1, t, ("TIPO", "SALDO", "OPERACIONES", "% TOTAL", "TASA MEDIA"), "#00803A")
    ini = f = f + 2
    d, fijo, p = _rango(P, "dispuesto"), _rango(P, "fijo"), _rango(P, "plazo")
    for j, grupo in enumerate(["Variable", "Fijo"] + (["Sin indicar"] if any(not l.fijo for l in ls) else [])):
        mias = [l for l in ls if l.fijo == ("" if grupo == "Sin indicar" else grupo)]
        crit = '""' if grupo == "Sin indicar" else f"{letra(IZQ)}{f + 1}"
        saldo, media = sum(l.dispuesto for l in mias), tasa_media(mias)
        _fila(L, ws, f, t, [(grupo, None, {"bold": True}), (float(saldo), f'=SUMPRODUCT(({fijo}={crit})*({p}<>"Aval")*{d})', DR | {"num_format": RAYA}),
                            (len(mias), f'=SUMPRODUCT(({fijo}={crit})*({p}<>"Aval")*({p}<>""))', {"align": "center"}),
                            (float(saldo / pool.deuda) if pool.deuda else 0, f"=IF($B$6=0,0,{letra(t[1][0])}{f + 1}/$B$6)", DR | {"num_format": PCT}),
                            ("n. d." if media is None else float(media / 100), _f_tasa(P, ("fijo", crit)), DR | {"num_format": PCT2})], bg_color=CEBRA if j % 2 else "#FFFFFF")
        f += 1
    s, tasa = [f"=SUM({letra(t[i][0])}{ini + 1}:{letra(t[i][0])}{f})" for i in (1, 2, 3)], pool.tasa_media
    _fila(L, ws, f, t, [("TOTAL", None, {}), (float(pool.deuda), s[0], DR | {"num_format": EUR}), (len(ls), s[1], {"align": "center"}), (1 if pool.deuda else 0, s[2], DR | {"num_format": PCT}),
                        ("n. d." if tasa is None else float(tasa / 100), "=N6", DR | {"num_format": PCT2})], **_total(VERDE, "#F0FFF4", "#00803A"))
    return f + 1, (ini + 1, f)


def _tres(c):
    return [(c, c), (c + 1, c + 4), (c + 5, c + 6)]


GRANDE = {"font_size": 12, "bold": True, "align": "center", "num_format": EUR, "shrink": True}


def _dinero(L, ws, pool, P, f):
    _seccion(L, ws, f, IZQ, IZQ + 6, "💶  TU DINERO DISPONIBLE", AZUL)
    _titulos(L, ws, f + 1, _tres(IZQ), ("EN CUENTAS", "EN PÓLIZAS", "PUEDES DISPONER DE"), "#0090D0")
    polizas = f'SUMIFS({_rango(P, "disponible")},{_rango(P, "tipo")},"Póliza de crédito")'
    _fila(L, ws, f + 2, _tres(IZQ), [(float(pool.efectivo), f"={float(pool.efectivo):.2f}", GRANDE), (float(pool.disponible), f"={polizas}", GRANDE),
                                     (float(pool.efectivo + pool.disponible), f"=B{f + 3}+C{f + 3}", GRANDE | {"font_color": "#0077AD"})], bg_color="#F0F9FF")
    return f + 3


def _cuotas(L, ws, pool, t_cuotas, f):
    _seccion(L, ws, f, IZQ, IZQ + 6, "🧾  CUOTAS DE LOS PRÓXIMOS 12 MESES", MORADO)
    _titulos(L, ws, f + 1, _tres(IZQ), ("PRÓXIMA", "IMPORTE", "TOTAL"), "#5B4AC4")
    primera = pool.pagos[0] if pool.pagos else None
    _fila(L, ws, f + 2, _tres(IZQ), [(primera[0] if primera else "–", None, GRANDE | {"num_format": FECHA}), (float(primera[3]) if primera else "–", None, GRANDE | {"num_format": EURC}),
                                     (float(sum(v for _, v, _ in pool.calendario)), f"=Cuotas!P{t_cuotas}", GRANDE | {"font_color": "#5B4AC4"})], bg_color="#F6F4FF")
    return f + 3


def _graficos(L, ws, pool, K, tipos, t_cuotas, fila):
    """Seis gráficos, de dos en dos, al final de la hoja. Devuelve la última fila."""
    def rango(col, a, z):
        return f"='Cálculos'!${col}${a}:${col}${z}"
    gs = []
    if pool.deuda:
        a, z = K["entidad"]
        g = _grafico(L, "bar", "Utilizado y disponible por entidad", subtype="stacked")
        for col, nombre, color in (("C", "Utilizado", AZUL), ("D", "Disponible", VERDE)):
            g.add_series({"name": nombre, "categories": rango("B", a, z), "values": rango(col, a, z), "fill": {"color": color}, "border": {"color": "#FFFFFF"}, "gap": 60})
        g.set_x_axis(VALORES)
        g.set_y_axis(EJE | {"reverse": True, "crossing": "max"})
        g.set_legend(LEYENDA)
        gs.append(g)
        a, z = K["producto"]
        gs.append(_rosco(L, "Deuda por tipo de producto", rango("F", a, z), rango("G", a, z), z - a + 1))
        a, z = K["coste"]
        g = _grafico(L, "column", "Interés anual estimado por entidad")
        g.add_series({"categories": rango("I", a, z), "values": rango("J", a, z), "gap": 100, "points": [{"fill": {"color": SERIE[i % 5]}} for i in range(z - a + 1)],
                      "data_labels": {"value": True, "num_format": EUR, "font": {"name": "Calibri", "size": 10, "bold": True, "color": TINTA}}})
        g.set_x_axis(EJE)
        g.set_y_axis(VALORES)
        gs.append(g)
        a, z = tipos
        gs.append(_rosco(L, "Interés fijo o variable", f"=Dashboard!$B${a}:$B${z}", f"=Dashboard!$C${a}:$C${z}", z - a + 1))
    if pool.liquidez:
        a, z = K["liquidez"]
        g = _grafico(L, "area", "Tu dinero disponible, día a día")
        g.add_series({"categories": rango("L", a, z), "values": rango("M", a, z), "fill": {"color": AZUL, "transparency": 82}, "border": {"none": True}})
        encima = L.wb.add_chart({"type": "line"})
        encima.add_series({"categories": rango("L", a, z), "values": rango("M", a, z), "line": {"color": AZUL, "width": 2.25}})
        g.combine(encima)
        g.set_x_axis(EJE | {"date_axis": True, "num_format": "[$-C0A]mmm", "major_unit": 1, "major_unit_type": "months"})
        g.set_y_axis(VALORES)
        gs.append(g)
    if any(v for _, v, _ in pool.calendario):
        g = _grafico(L, "column", "Cuotas de cada mes")
        g.add_series({"categories": "=Cuotas!$D$5:$O$5", "values": f"=Cuotas!$D${t_cuotas}:$O${t_cuotas}", "fill": {"color": MORADO}, "gap": 60})
        g.set_x_axis(EJE | {"num_format": "[$-C0A]mmm", "text_axis": True})
        g.set_y_axis(VALORES)
        gs.append(g)
    filas = 12  # de 22 píxeles: el gráfico mide 250 y sobra un margen
    for i, g in enumerate(gs):
        ws.insert_chart(fila + i // 2 * filas, (IZQ, DER)[i % 2], g, {"object_position": 2})
    fin = fila + (len(gs) + 1) // 2 * filas
    for f in range(fila, fin):
        ws.set_row_pixels(f, ALTO)
    return fin


def _avisos_abajo(L, ws, avisos, fila):
    ws.set_row_pixels(fila, 26)
    _seccion(L, ws, fila, 1, 15, "⚠️  QUÉ MIRAR", ROJO)
    for a in avisos[:MAXIMO]:
        fila += 1
        ws.set_row_pixels(fila, 40)
        k = dict(bottom=1, bottom_color=LINEA, text_wrap=True, font_name="Calibri", bg_color="#FFE1E1" if a.nivel == "critico" else "#FFFFFF")
        color = {"critico": ROJO, "atencion": OCRE, "info": SUAVE}[a.nivel]
        _une(ws, fila, 1, 1, L.f(**k, bold=True, font_color=color, indent=1), NIVEL[a.nivel])
        _une(ws, fila, 2, 5, L.f(**k, bold=True, font_size=11), a.titulo)
        _une(ws, fila, 6, 8, L.f(**k, font_color=SUAVE), a.doc)
        _une(ws, fila, 9, 15, L.f(**k), a.texto)
    if len(avisos) > MAXIMO:
        fila += 1
        ws.write(fila, 1, f"{len(avisos) - MAXIMO} más en la hoja Avisos", L.f(font_color=SUAVE))
    return fila + 1


def generar(pool, avisos, ruta):
    """Libro de dirección."""
    L = Libro(ruta, f"Pool bancario · {pool.empresa}")
    ws = L.wb.add_worksheet("Dashboard")
    P = _operaciones(L, pool)
    _hoja_calendario(L, pool, P)
    v = _hoja_pagos(L, pool)
    t_cuotas = _hoja_cuotas(L, pool, *v)
    # Las cuotas se leen antes que los pagos, pero dependen de ellos: se crean después y se recolocan
    hojas = L.wb.worksheets_objs
    hojas[3], hojas[4] = hojas[4], hojas[3]
    for i, h in enumerate(hojas):
        h.index = i
    _hoja_costes(L, pool, P)
    _hoja_avisos(L, avisos)
    bancos = list(pool.por_banco)
    K = _hoja_calculos(L, pool, P, bancos)
    _hoja_instrucciones(L)
    _hoja_plantillas(L)
    _dashboard(L, ws, pool, avisos, P, bancos, K, t_cuotas)
    L.wb.close()


def para_el_banco(pool, ruta, con_tipos=True):
    """Solo las operaciones, sin avisos, estados, costes ni saldos."""
    L = Libro(ruta, f"Pool bancario · {pool.empresa}")
    _operaciones(L, pool, con_tipos, interno=False)
    L.wb.close()
