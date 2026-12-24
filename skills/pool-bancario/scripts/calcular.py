"""Cálculo del pool a una fecha: saldos, dispuesto, disponible, préstamos, coste y liquidez."""
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal
import re

from comun import CERO, Aviso, norm, redondea, solo_alnum, suma_meses, ultimo_dia
from leer_extractos import mismo_numero, unir

COMISION = re.compile(r"\bcomis|\bmantenimiento\b|no dispuest|no disponib|\bgastos bancarios\b|\bservicio\b.*\bgestion\b|\bgastos (de )?(correo|estudio)")
INTERES = re.compile(r"\binteres|\binters\b|\bliquidacion\b.*\b(credito|poliza|cuenta)\b")


@dataclass
class Pago:
    fecha: date
    cuota: Decimal
    interes: Decimal
    pendiente: Decimal  # después del pago


@dataclass
class Linea:
    """Una fila del pool."""
    banco: str
    nombre: str
    clase: str  # poliza | prestamo | otra | aval
    limite: Decimal
    dispuesto: Decimal
    disponible: Decimal
    interes: Decimal = None
    cuota: Decimal = None
    periodo: int = None
    vencimiento: date = None
    garantia: str = ""
    fecha_dato: date = None
    tipo: str = ""
    fijo: str = ""  # Fijo | Variable

    @property
    def uso(self):
        return self.dispuesto / self.limite * 100 if self.limite else CERO


@dataclass
class Coste:
    intereses: Decimal = CERO
    comisiones: Decimal = CERO
    deuda_media: Decimal = CERO
    completo: bool = True  # falso si hay líneas cuyo coste no se conoce

    @property
    def total(self):
        return self.intereses + self.comisiones


def tasa_media(lineas):
    ls = [l for l in lineas if l.interes is not None]
    saldo = sum((l.dispuesto for l in ls), CERO)
    return sum((l.dispuesto * l.interes for l in ls), CERO) / saldo if saldo else None


@dataclass
class Pool:
    empresa: str
    fecha: date
    saldos: list = field(default_factory=list)       # (Cuenta, saldo o None)
    lineas: list = field(default_factory=list)
    costes: dict = field(default_factory=dict)       # banco -> Coste
    coste_desde: date = None
    calendario: list = field(default_factory=list)   # [(mes, total, [(nombre, importe)])]
    liquidez: list = field(default_factory=list)     # [(día, importe)]
    efectivo: Decimal = CERO
    pagos: list = field(default_factory=list)        # [(fecha, banco, producto, cargo, interés, capital, pendiente)]

    def _de(self, *clases):
        return [l for l in self.lineas if l.clase in clases]

    @property
    def libre(self):
        """Lo que queda sin usar en pólizas y líneas (anticipos, descuento…). No todo es dinero en la cuenta."""
        return sum((l.disponible for l in self._de("poliza", "otra") if not (l.vencimiento and l.vencimiento < self.fecha)), CERO)

    @property
    def uso(self):
        """% usado de pólizas y líneas. Los préstamos no cuentan: su «límite» no se puede volver a usar."""
        ls = self._de("poliza", "otra")
        limite = sum((l.limite for l in ls), CERO)
        return sum((l.dispuesto for l in ls), CERO) / limite * 100 if limite else CERO

    @property
    def tasa_media(self):
        """Interés medio ponderado por saldo, de las operaciones con interés conocido."""
        return tasa_media(self._de("poliza", "prestamo", "otra"))

    @property
    def disponible(self):
        return sum((l.disponible for l in self._de("poliza")), CERO)

    @property
    def deuda(self):
        return sum((l.dispuesto for l in self._de("poliza", "prestamo", "otra")), CERO)

    @property
    def por_banco(self):
        """banco -> (corto plazo, préstamos), de mayor a menor deuda."""
        d = defaultdict(lambda: [CERO, CERO])
        for l in self._de("poliza", "prestamo", "otra"):
            d[l.banco][l.clase == "prestamo"] += l.dispuesto
        return dict(sorted(d.items(), key=lambda x: -sum(x[1])))


def asignar(extractos, cuentas, avisos):
    """Reparte los extractos entre las cuentas: por número de cuenta o por el nombre del archivo."""
    grupos = defaultdict(list)
    for e in extractos:
        cand = [i for i, c in enumerate(cuentas) if c.iban and e.iban and mismo_numero(c.iban, e.iban)]
        if not cand:
            cand = [i for i, c in enumerate(cuentas) if c.archivo and solo_alnum(c.archivo) in solo_alnum(e.archivo)
                    and not (c.iban and e.iban)]
        if len(cand) == 1:
            grupos[cand[0]].append(e)
        else:
            num = f" (cuenta …{e.iban[-4:]})" if e.iban else ""
            motivo = "puede ser de varias cuentas" if cand else "no corresponde a ninguna cuenta"
            avisos.append(Aviso("critico", "EXTRACTO_SIN_CUENTA", e.archivo, f"Este extracto{num} {motivo} de financiacion.xlsx. Pon el IBAN o el nombre del archivo en su fila. "
                                "No se ha usado."))
    for i, c in enumerate(cuentas):
        c.historia = unir(grupos[i], f"{c.banco} · {c.nombre}", avisos)
        if getattr(c, "en_positivo", False):
            for m in c.historia.movs:
                m.importe, m.saldo = -m.importe, -m.saldo
            if c.historia.saldo_inicial is not None:
                c.historia.saldo_inicial *= -1


def fechas_pago(p, desde, hasta):
    """Fechas de cargo en (desde, hasta]. Se cuentan hacia atrás desde el vencimiento."""
    k, fechas = 0, []
    while True:
        d = suma_meses(p.vencimiento, -k * p.periodo, p.dia) if k else p.vencimiento
        if d <= desde:
            return fechas[::-1]
        if d <= hasta:
            fechas.append(d)
        k += 1


def cuadro(p):
    """Pagos desde la fecha del capital pendiente hasta el vencimiento, con interés simple por periodo."""
    r = p.interes / 100 * p.periodo / 12
    saldo, pagos = p.pendiente, []
    for d in fechas_pago(p, p.fecha_pendiente, p.vencimiento):
        interes = redondea(saldo * r)
        cuota = saldo + interes if d == p.vencimiento else min(p.cuota, saldo + interes)
        saldo -= cuota - interes
        if cuota:
            pagos.append(Pago(d, cuota, interes, saldo))
    return pagos


def pagos_anteriores(p, desde):
    """Pagos ya hechos entre `desde` y la fecha del capital, deshaciendo las cuotas una a una."""
    r = p.interes / 100 * p.periodo / 12
    saldo, pagos = p.pendiente, []
    for d in reversed(fechas_pago(p, desde, min(p.fecha_pendiente, p.vencimiento))):
        antes = redondea((saldo + p.cuota) / (1 + r))
        if p.inicial and antes > p.inicial + 1:
            break  # el préstamo aún no existía
        pagos.append(Pago(d, p.cuota, redondea(antes * r), saldo))
        saldo = antes
    return pagos[::-1]


def pendiente_a(p, pagos, dia):
    """Capital pendiente ese día (None si es anterior al dato que dio la empresa)."""
    if dia < p.fecha_pendiente:
        return None
    return next((x.pendiente for x in reversed(pagos) if x.fecha <= dia), p.pendiente)


def cargo_banco(p, cuota):
    """Lo que sale de la cuenta: en el leasing la cuota lleva IVA."""
    return redondea(cuota * (1 + p.iva / 100))


def clasifica(concepto):
    c = norm(concepto)
    com, inte = bool(COMISION.search(c)), bool(INTERES.search(c))
    return "comision" if com and not inte else "mixto" if com and inte else "interes" if inte else None


def inicio_periodo(d, meses):
    """Fin de la liquidación anterior. Si d es fin de mes, el anterior también."""
    return suma_meses(d, -meses, 31 if d.day == ultimo_dia(d.year, d.month) else None)


def dispuesto_medio(historia, desde, hasta):
    """Media diaria del saldo deudor en [desde, hasta). None si faltan días."""
    if historia.inicio is None or desde < historia.inicio or hasta <= desde:
        return None
    saldos, i, saldo, total = historia.movs, 0, historia.saldo_inicial, CERO
    d = desde
    while d < hasta:
        while i < len(saldos) and saldos[i].fecha <= d:
            saldo = saldos[i].saldo
            i += 1
        total += max(CERO, -saldo)
        d += timedelta(1)
    return total / (hasta - desde).days


def calcular(fin, dia, avisos):
    pool = Pool(fin.empresa, dia)
    for c in fin.cuentas:
        s = c.historia.saldo(dia)
        pool.saldos.append((c, s))
        pool.efectivo += s or CERO
    for p in fin.polizas:
        s = p.historia.saldo(dia)
        if s is None:
            continue
        pool.efectivo += max(s, CERO)
        disp = max(CERO, -s)
        libre = CERO if p.vencimiento < dia else max(CERO, p.limite - disp)
        pool.lineas.append(Linea(p.banco, p.nombre, "poliza", p.limite, disp, libre, p.interes, vencimiento=p.vencimiento, garantia=p.garantia,
                                 fecha_dato=min(dia, p.historia.fin), tipo="Póliza de crédito", fijo=p.fijo))
    cuadros = {}
    for p in fin.prestamos:
        pagos = cuadros[id(p)] = cuadro(p)
        saldo = pendiente_a(p, pagos, dia)
        if saldo is None:
            avisos.append(Aviso("critico", "PRESTAMO_FECHA", f"{p.banco} · {p.nombre}", "El capital pendiente es de una fecha posterior a la del pool. No se ha incluido."))
        elif saldo:
            pool.lineas.append(Linea(p.banco, p.nombre, "prestamo", p.inicial or saldo, saldo, CERO, p.interes, p.cuota, p.periodo, p.vencimiento, p.garantia,
                                     min(dia, max([x.fecha for x in pagos if x.fecha <= dia], default=p.fecha_pendiente)), p.tipo, p.fijo))
    for o in fin.otras:
        pool.lineas.append(Linea(o.banco, o.nombre, "aval" if o.es_aval else "otra", o.limite, o.dispuesto, max(CERO, o.limite - o.dispuesto), o.interes,
                                 vencimiento=o.vencimiento, garantia=o.garantia, fecha_dato=o.fecha_dato, tipo=o.nombre, fijo=o.fijo))
    _costes(pool, fin, cuadros)
    _calendario(pool, fin, cuadros)
    _liquidez(pool, fin)
    return pool, cuadros


def _costes(pool, fin, cuadros):
    """Intereses y comisiones de los tres últimos meses."""
    desde = pool.coste_desde = inicio_periodo(pool.fecha, 3)
    textos = [solo_alnum(p.texto) for p in fin.prestamos if p.texto]
    costes = defaultdict(Coste)
    for c in fin.cuentas + fin.polizas:
        if c.historia.inicio is None or c.historia.inicio > desde + timedelta(5):
            costes[c.banco].completo = False
        for m in c.historia.movs:
            if desde < m.fecha <= pool.fecha and m.importe < 0 and not any(t in solo_alnum(m.concepto) for t in textos):
                que = clasifica(m.concepto)
                if que == "comision":
                    costes[c.banco].comisiones -= m.importe
                elif que:
                    costes[c.banco].intereses -= m.importe
    for p in fin.polizas:
        media = dispuesto_medio(p.historia, desde, pool.fecha)
        costes[p.banco].deuda_media += media or CERO
    for p in fin.prestamos:
        pagos = pagos_anteriores(p, desde) + cuadros[id(p)]
        mios = [x for x in pagos if desde < x.fecha <= pool.fecha]
        costes[p.banco].intereses += sum((x.interes for x in mios), CERO)
        if mios:
            costes[p.banco].deuda_media += sum(x.pendiente + x.cuota - x.interes for x in mios) / len(mios)
    for o in fin.otras:
        if not o.es_aval:
            costes[o.banco].completo = False
    pool.costes = dict(sorted(((b, c) for b, c in costes.items()), key=lambda x: -x[1].total))


def _calendario(pool, fin, cuadros):
    for p in fin.prestamos:
        if pendiente_a(p, cuadros[id(p)], pool.fecha):
            pool.pagos += [(x.fecha, p.banco, p.nombre, cargo_banco(p, x.cuota), x.interes, x.cuota - x.interes, x.pendiente) for x in cuadros[id(p)] if x.fecha > pool.fecha]
    pool.pagos.sort()
    for k in range(12):
        mes = suma_meses(date(pool.fecha.year, pool.fecha.month, 1), k + (pool.fecha.day == ultimo_dia(pool.fecha.year, pool.fecha.month)))
        partes = []
        for p in fin.prestamos:
            t = sum((cargo_banco(p, x.cuota) for x in cuadros[id(p)] if x.fecha > pool.fecha and (x.fecha.year, x.fecha.month) == (mes.year, mes.month)), CERO)
            if t:
                partes.append((f"{p.banco} · {p.nombre}", t))
        pool.calendario.append((mes, sum((t for _, t in partes), CERO), partes))


def _liquidez(pool, fin):
    """Dinero en cuentas + disponible en pólizas, día a día, con los límites de hoy."""
    todas = [c for c in fin.cuentas + fin.polizas if c.historia.inicio is not None]
    if not todas:
        return
    d = max(max(c.historia.inicio for c in todas), pool.fecha - timedelta(182))
    while d <= pool.fecha:
        total = sum((c.historia.saldo(d) for c in fin.cuentas if c.historia.inicio), CERO)
        for p in fin.polizas:
            if p.historia.inicio:
                s = p.historia.saldo(d)
                total += max(s, CERO) + (max(CERO, p.limite - max(CERO, -s)) if p.vencimiento >= d else CERO)
        pool.liquidez.append((d, total))
        d += timedelta(1)
