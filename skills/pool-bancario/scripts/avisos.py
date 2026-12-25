"""Avisos del pool: qué mirar esta semana."""
from collections import defaultdict
from datetime import timedelta
from decimal import Decimal

from calcular import cargo_banco, clasifica, dispuesto_medio, inicio_periodo
from comun import Aviso, euros, fecha_es, norm, pct, redondea, solo_alnum

ORDEN = {"critico": 0, "atencion": 1, "info": 2}
DIAS_SIN_EXTRACTO = 10


def _dias(n):
    return "1 día" if n == 1 else f"{n} días"


def revisar(pool, fin, cuadros, avisos, uso_max=80, dias_venc=90):
    dia = pool.fecha

    def pon(nivel, tipo, quien, texto, titulo=""):
        avisos.append(Aviso(nivel, tipo, quien, texto, titulo))

    for c in fin.cuentas + fin.polizas:
        quien = f"{c.banco} · {c.nombre}"
        h = c.historia
        if h.saldo(dia) is None:
            pon("critico", "SIN_EXTRACTO", quien, "No hay extracto de esta cuenta para esa fecha. No está en el pool.")
        elif (dia - h.fin).days > DIAS_SIN_EXTRACTO:
            pon("atencion", "EXTRACTO_ANTIGUO", quien, f"El último dato es del {fecha_es(h.fin)}. Descarga un extracto más reciente. Si desde entonces no se ha movido, está bien.")
    for c, s in pool.saldos:
        if s is not None and s < 0:
            pon("critico", "DESCUBIERTO", f"{c.banco} · {c.nombre}", f"La cuenta está en {euros(s)} €. Si es una póliza, ponla en la hoja Pólizas.", "Cuenta en descubierto")

    for l in pool.lineas:
        quien = f"{l.banco} · {l.nombre}"
        if l.clase != "prestamo" and l.limite:
            if l.dispuesto > l.limite:
                pon("critico", "LIMITE_SUPERADO", quien, f"Dispuesto {euros(l.dispuesto)} € con un límite de {euros(l.limite)} €.")
            elif l.uso >= uso_max and l.clase != "aval":
                pon("atencion", "USO_ALTO", quien, f"Usada al {pct(l.uso, 0)}. Quedan {euros(l.limite - l.dispuesto)} €.", f"Póliza al {pct(l.uso, 0)}" if l.clase == "poliza" else f"Línea al {pct(l.uso, 0)}")
        if l.clase != "prestamo" and l.vencimiento:
            faltan = (l.vencimiento - dia).days
            if faltan < 0:
                pon("critico", "VENCIDA", quien, f"Venció el {fecha_es(l.vencimiento)}. Si está renovada, cambia la fecha en financiacion.xlsx.", "Línea vencida")
            elif faltan <= dias_venc:
                pon("critico" if faltan <= 30 else "atencion", "VENCE_PRONTO", quien, f"Vence el {fecha_es(l.vencimiento)}, en {_dias(faltan)}. "
                    "Empieza ya a hablar de la renovación.", f"Vence en {_dias(faltan)}")
        if l.clase in ("otra", "aval") and (dia - l.fecha_dato).days > 35:
            pon("atencion", "DATO_ANTIGUO", quien, f"El dispuesto es del {fecha_es(l.fecha_dato)}. Actualízalo en financiacion.xlsx.")

    for p in fin.polizas:
        _intereses(p, dia, pon)
        if p.historia.movs and p.historia.saldo_inicial > 0 and all(m.saldo > 0 for m in p.historia.movs):
            pon("critico", "SIGNO_DUDOSO", f"{p.banco} · {p.nombre}", "La póliza sale siempre con saldo a favor. Si tu banco pone lo dispuesto en positivo, "
                "escribe «sí» en la columna «Dispuesto en positivo».")
    for p in fin.prestamos:
        _prestamo(p, cuadros[id(p)], fin, dia, pon)
    _comisiones(fin, dia, pon)

    deuda = pool.por_banco
    if len(deuda) > 1 and pool.deuda:
        banco, partes = next(iter(deuda.items()))
        peso = sum(partes) / pool.deuda * 100
        if peso > 50:
            pon("info", "CONCENTRACION", banco, f"Tiene el {pct(peso, 0)} de tu deuda.", "Mucho peso en un banco")
    avisos.sort(key=lambda a: ORDEN[a.nivel])
    return avisos


def _intereses(p, dia, pon):
    """Recalcula la última liquidación de la póliza con el tipo pactado."""
    quien = f"{p.banco} · {p.nombre}"
    liq = [m for m in p.historia.movs if m.importe < 0 and m.fecha <= dia and clasifica(m.concepto) == "interes"]
    if not liq:
        return
    m = liq[-1]
    corte = m.fecha_valor or m.fecha
    desde = inicio_periodo(corte, p.periodo)
    media = dispuesto_medio(p.historia, desde, corte)
    if media is None:
        pon("info", "INTERES_SIN_COMPROBAR", quien, f"Para comprobar la liquidación del {fecha_es(m.fecha)} hace falta el extracto desde el {fecha_es(desde)}.")
        return
    # El propio cargo de intereses entra el mismo día: no cuenta en la media porque el último día se excluye
    debido = redondea(media * p.interes / 100 * (corte - desde).days / p.base)
    dif = -m.importe - debido
    if abs(dif) > max(Decimal(5), debido * Decimal("0.03")):
        pon("atencion", "INTERES_DISTINTO", quien, f"El {fecha_es(m.fecha)} te cobraron {euros(-m.importe)} € de intereses. Al {pct(p.interes)} pactado salen unos "
            f"{euros(debido)} €: {euros(abs(dif))} € de {'más' if dif > 0 else 'menos'}. Pide al banco el detalle.",
            f"{euros(abs(dif), 0)} € de {'más' if dif > 0 else 'menos'} en intereses")


def _prestamo(p, pagos, fin, dia, pon):
    quien = f"{p.banco} · {p.nombre}"
    if pagos:
        ult = pagos[-1]
        desvio = ult.cuota - p.cuota - p.pago_final
        if ult.fecha < p.vencimiento or abs(desvio) > p.cuota:
            pon("atencion", "PRESTAMO_NO_CUADRA", quien, f"Con esa cuota y ese interés, el préstamo no termina el {fecha_es(p.vencimiento)}: "
                + (f"en la última cuota habría que pagar {euros(ult.cuota)} €. " if ult.fecha == p.vencimiento else f"se acabaría el {fecha_es(ult.fecha)}. ")
                + "Revisa los datos con el último recibo.")
    elif p.vencimiento <= dia and p.pendiente:
        pon("atencion", "PRESTAMO_VENCIDO", quien, f"Venció el {fecha_es(p.vencimiento)} y consta capital pendiente. Revisa los datos.")
    if p.pago_final and 0 <= (p.vencimiento - dia).days <= 180:
        pon("atencion", "PAGO_FINAL", quien, f"El {fecha_es(p.vencimiento)} hay un pago final de {euros(p.pago_final)} €.", f"Pago final de {euros(p.pago_final, 0)} €")
    if not p.texto:
        pon("info", "CUOTA_SIN_COMPROBAR", quien, "Pon en «Texto en el extracto» cómo aparece el recibo y se comprobará la cuota.")
        return
    texto = solo_alnum(p.texto)
    cuentas = [c for c in fin.cuentas + fin.polizas if c.historia.inicio]
    movs = [m for c in cuentas for m in c.historia.movs if texto in solo_alnum(m.concepto)]
    hechos = [x for x in pagos if x.fecha <= dia - timedelta(7)]
    if not hechos or not cuentas or max(c.historia.fin for c in cuentas) < hechos[-1].fecha:
        return
    x = hechos[-1]
    esperado = cargo_banco(p, x.cuota)
    cerca = [m for m in movs if abs((m.fecha - x.fecha).days) <= 7 and m.importe < 0]
    if not cerca:
        pon("atencion", "CUOTA_NO_ENCONTRADA", quien, f"No veo en los extractos la cuota del {fecha_es(x.fecha)} ({euros(esperado)} €).")
        return
    pagado = -sum(m.importe for m in cerca)
    if abs(pagado - esperado) > Decimal("0.05"):
        pon("atencion", "CUOTA_DISTINTA", quien, f"El {fecha_es(cerca[-1].fecha)} te cobraron {euros(pagado)} € y la cuota apuntada es {euros(esperado)} €. "
            "¿Ha cambiado el tipo? Actualiza financiacion.xlsx.")


def _comisiones(fin, dia, pon):
    """Comisiones nuevas o que suben en los tres últimos meses."""
    desde = inicio_periodo(dia, 3)
    for c in fin.cuentas + fin.polizas:
        por_concepto = defaultdict(list)
        for m in c.historia.movs:
            if m.importe < 0 and m.fecha <= dia and clasifica(m.concepto) == "comision":
                clave = " ".join(t for t in norm(m.concepto).split() if not any(x.isdigit() for x in t))
                por_concepto[clave].append(m)
        for lista in por_concepto.values():
            m = lista[-1]
            if m.fecha <= desde:
                continue
            quien = f"{c.banco} · {c.nombre}"
            distintas = [x for x in lista if x.importe != m.importe]
            primera_con_este = next(x for x in reversed(lista) if x is lista[0] or lista[lista.index(x) - 1].importe != m.importe)
            if distintas and lista.index(primera_con_este) > 0:
                antes = lista[lista.index(primera_con_este) - 1]
                if primera_con_este.fecha > desde and -m.importe > -antes.importe * Decimal("1.1"):
                    pon("atencion", "COMISION_SUBE", quien, f"«{m.concepto}» ha pasado de {euros(-antes.importe)} € a {euros(-m.importe)} €.",
                        f"Comisión: de {euros(-antes.importe, 0)} a {euros(-m.importe, 0)} €")
            elif lista[0].fecha > desde and (lista[0].fecha - c.historia.inicio).days >= 100:
                pon("atencion", "COMISION_NUEVA", quien, f"«{m.concepto}», {euros(-lista[0].importe)} € el {fecha_es(lista[0].fecha)}. Antes no te la cobraban.")
