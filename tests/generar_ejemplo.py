"""Crea la plantilla y la empresa ficticia. Todo es inventado: bancos, cuentas, importes y nombres.

Uso: python tests/generar_ejemplo.py
"""
import csv
import random
import sys
from datetime import date, timedelta
from decimal import Decimal as D
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "skills/pool-bancario/scripts"))

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from calcular import cargo_banco, cuadro
from comun import euros, redondea
from leer_financiacion import Prestamo

HOJAS = {
    "Cuentas": ("Cuentas corrientes. Una fila por cuenta.", [
        ("Banco", ""), ("Nombre", "Para reconocerla: «Cuenta principal»"), ("IBAN", "Sirve para saber de qué cuenta es cada extracto"),
        ("Archivo", "Solo si el extracto no trae el IBAN: un trozo del nombre del archivo")]),
    "Pólizas": ("Pólizas de crédito. Los datos están en el contrato.", [
        ("Banco", ""), ("Nombre", ""), ("IBAN", "El de la cuenta de la póliza"), ("Archivo", "Solo si el extracto no trae el IBAN: un trozo del nombre del archivo"),
        ("Límite", "En euros"), ("Interés %", "Tipo anual: 5,25"), ("Vencimiento", "dd/mm/aaaa"), ("Garantía", "Personal, hipotecaria, aval de los socios…"),
        ("Liquidación", "Cada cuánto cobran intereses: mensual o trimestral. Vacío = trimestral"), ("Base", "Días del año para el interés: 360 o 365. Vacío = 360"),
        ("Dispuesto en positivo", "«sí» solo si tu banco enseña lo que debes sin signo menos"),
        ("Fijo o variable", "«fijo» o «variable». Puede quedar vacío")]),
    "Préstamos": ("Préstamos y leasing. Los datos están en el último recibo.", [
        ("Banco", ""), ("Nombre", ""), ("Tipo", "Préstamo, ICO, leasing, hipoteca…"), ("Importe inicial", "Lo que te prestaron"),
        ("Capital pendiente", "Lo que queda después del último recibo. En el leasing, sin IVA"), ("Fecha del capital pendiente", "La del último recibo"),
        ("Interés %", "Tipo anual: 4,10"), ("Cuota", "Intereses más capital. En el leasing, sin IVA"), ("Día de cargo", "Vacío = el día del vencimiento"),
        ("Vencimiento", "Fecha de la última cuota"), ("Periodicidad", "Mensual, trimestral, semestral o anual. Vacío = mensual"),
        ("Pago final", "Solo si al final hay un pago grande"), ("IVA %", "Solo en leasing: 21"), ("Texto en el extracto", "Cómo aparece el recibo. Sirve para comprobar la cuota"),
        ("Garantía", ""), ("Fijo o variable", "«fijo» o «variable». Puede quedar vacío")]),
    "Otras líneas": ("Anticipo de facturas, descuento, confirming, avales. El dispuesto lo pones tú.", [
        ("Banco", ""), ("Tipo", "Si es un aval, pon «Aval»"), ("Límite", ""), ("Dispuesto", ""), ("Fecha del dato", "De qué día es el dispuesto"), ("Vencimiento", ""), ("Garantía", ""),
        ("Interés %", "Tipo anual. Puede quedar vacío"), ("Fijo o variable", "«fijo» o «variable». Puede quedar vacío")]),
}


def libro(ruta, empresa="", datos=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Empresa"
    ws.append(["Nombre de la empresa", empresa or None])
    ws["A1"].font = Font(bold=True)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 26, 40
    for hoja, (explica, cols) in HOJAS.items():
        ws = wb.create_sheet(hoja)
        ws["A1"] = explica
        ws["A1"].font = Font(name="Arial", size=11, bold=True, color="0B5345")
        for i, (c, nota) in enumerate(cols, 1):
            celda = ws.cell(3, i, c)
            celda.font, celda.fill = Font(name="Arial", bold=True, color="FFFFFF"), PatternFill("solid", fgColor="16A085")
            if nota:
                celda.comment = Comment(nota, "Pool bancario", width=260, height=80)
            ws.column_dimensions[get_column_letter(i)].width = max(14, len(c) + 4, 28 if c in ("IBAN", "Nombre", "Garantía") else 0)
            for f in range(4, 40):
                if c.startswith(("Fecha", "Vencimiento")):
                    ws.cell(f, i).number_format = "dd/mm/yyyy"
                elif c.startswith(("Límite", "Importe", "Capital", "Cuota", "Dispuesto") ) and c != "Dispuesto en positivo" or c == "Pago final":
                    ws.cell(f, i).number_format = "#,##0.00"
        for n, fila in enumerate((datos or {}).get(hoja, []), 4):
            for i, v in enumerate(fila, 1):
                if v is not None:
                    ws.cell(n, i).value = v
        ws.freeze_panes = "A4"
    wb.save(ruta)


INI, FIN = date(2026, 6, 1), date(2026, 11, 30)


def iban(entidad, oficina, cuenta):
    def dc(t):
        r = 11 - sum(int(a) * b for a, b in zip(t, (1, 2, 4, 8, 5, 10, 9, 7, 3, 6))) % 11
        return {10: "1", 11: "0"}.get(r, str(r))
    bban = entidad + oficina + dc("00" + entidad + oficina) + dc(cuenta) + cuenta
    return f"ES{98 - int(bban + '142800') % 97:02d}{bban}"


# Las entidades 9997 a 9999 no existen
NORTE, NORTE_POL = iban("9999", "0001", "0000012345"), iban("9999", "0001", "0000067890")
LEVANTE, LEVANTE_POL = iban("9998", "0002", "0000011111"), iban("9998", "0002", "0000022222")
CENTRO = iban("9997", "0003", "0000033333")


def ultimo_habil(a, m):
    d = date(a + m // 12, m % 12 + 1, 1) - timedelta(1)
    while d.weekday() > 4:
        d -= timedelta(1)
    return d


def prestamos():
    comun = dict(fecha_pendiente=date(2026, 11, 1))
    return [
        Prestamo("Banco Norte", "Maquinaria", "Préstamo", D("115171.00"), interes=D("4.35"), cuota=D("3331.74"), dia=5, vencimiento=date(2029, 11, 5), inicial=D(180000),
                 texto="PRESTAMO 7781", garantia="Personal", fijo="Fijo", **comun),
        Prestamo("Caja Centro", "ICO circulante", "ICO", D("41200.00"), interes=D("3.10"), cuota=D("5331.40"), periodo=3, dia=10, vencimiento=date(2028, 8, 10), inicial=D(80000),
                 texto="PRESTAMO ICO", garantia="Aval ICO 80 %", fijo="Fijo", **comun),
        Prestamo("Banco Levante", "Carretilla", "Leasing", D("19850.00"), interes=D("5.05"), cuota=D("687.00"), dia=15, vencimiento=date(2029, 5, 15), inicial=D(32000),
                 iva=D(21), texto="LEASING 0042", garantia="El propio bien", fijo="Fijo", **comun),
    ]


def movimientos():
    """{iban: [(fecha, concepto, importe)]} ordenados por fecha."""
    r = random.Random(43)
    m = {k: [] for k in (NORTE, NORTE_POL, LEVANTE, LEVANTE_POL, CENTRO)}

    def az(a, b):
        return D(r.randrange(a * 100, b * 100)) / 100

    d = INI
    while d <= FIN:
        if d.weekday() == 1:
            m[NORTE].append((d, f"TRANSFERENCIA DE CLIENTE FICTICIO {r.randint(1, 9)}", az(17000, 23500)))
        if d.weekday() == 3:
            m[NORTE].append((d, f"PAGO PROVEEDOR EJEMPLO {r.randint(1, 9)}", -az(15000, 19400)))
            m[LEVANTE].append((d, f"COBRO REMESA {r.randint(100, 999)}", az(6000, 8800)))
        if d.weekday() == 4:
            m[LEVANTE].append((d, f"RECIBO SUMINISTROS EJEMPLO {r.randint(1, 9)}", -az(6000, 8300)))
            m[CENTRO].append((d, "INGRESO TPV", az(1900, 2700)))
        if d.weekday() == 0:
            m[CENTRO].append((d, f"COMPRA MATERIAL EJEMPLO {r.randint(1, 9)}", -az(900, 1500)))
        d += timedelta(1)
    for mes in range(6, 12):
        fin = ultimo_habil(2026, mes)
        m[NORTE].append((fin, "NOMINAS", -az(22000, 23500)))
        m[NORTE].append((fin, "COMISION ADMINISTRACION CUENTA", D("-15.00") if mes < 10 else D("-35.00")))
        m[LEVANTE].append((fin, "COMISION MANTENIMIENTO", D("-12.00")))
        for p in prestamos():
            if (p.vencimiento.month - mes) % p.periodo:
                continue
            m[{"Banco Norte": NORTE, "Caja Centro": CENTRO, "Banco Levante": LEVANTE}[p.banco]].append(
                (date(2026, mes, p.dia), f"RECIBO {p.texto}", -cargo_banco(p, p.cuota)))
    m[CENTRO].append((date(2026, 11, 16), "COMISION SERVICIO BANCA DIGITAL", D("-45.00")))
    for f, importe in ((date(2026, 7, 20), "-14870.35"), (date(2026, 10, 20), "-17212.80")):
        m[NORTE].append((f, "IMPUESTOS AEAT", D(importe)))
    # Traspasos de las pólizas a las cuentas
    for pol, cta, lista in ((NORTE_POL, NORTE, ((3, 6, 60000), (17, 7, 20000), (16, 10, 25000), (24, 11, 27000))),
                            (LEVANTE_POL, LEVANTE, ((8, 6, 45000), (14, 9, -10000), (12, 11, 8000)))):
        for dia, mes, x in lista:
            f = date(2026, mes, dia)
            m[pol].append((f, "TRASPASO A CUENTA" if x > 0 else "TRASPASO DESDE CUENTA", D(-x)))
            m[cta].append((f, "TRASPASO DESDE POLIZA" if x > 0 else "TRASPASO A POLIZA", D(x)))
    for v in m.values():
        v.sort(key=lambda x: x[0])
    # Intereses del 30 de septiembre: la póliza de Levante se cobra a un tipo más alto que el pactado (4,90 %)
    for pol, tipo in ((NORTE_POL, "5.25"), (LEVANTE_POL, "5.60")):
        fin, total = date(2026, 9, 30), D(0)
        d = date(2026, 6, 30)
        while d < fin:
            total += max(D(0), -(APERTURA[pol] + sum(x[2] for x in m[pol] if x[0] <= d)))
            d += timedelta(1)
        m[pol].append((fin, "LIQUIDACION INTERESES POLIZA", -redondea(total * D(tipo) / 100 / 360)))
        m[pol].sort(key=lambda x: x[0])
    return m


APERTURA = {NORTE: D("41250.10"), NORTE_POL: D(0), LEVANTE: D("18930.45"), LEVANTE_POL: D(0), CENTRO: D("22780.00")}


def norma43(cuentas):
    """Fichero Norma 43 con varias cuentas: [(iban, apertura, movimientos)]."""
    def cts(x, n):
        return str(int(abs(x) * 100)).zfill(n)

    def signo(x):
        return "1" if x < 0 else "2"
    t = []
    for ib, apertura, movs in cuentas:
        n18 = ib[4:12] + ib[14:]
        saldo = apertura
        t.append(("11" + n18 + f"{INI:%y%m%d}{FIN:%y%m%d}" + signo(apertura) + cts(apertura, 14) + "9783" + "EMPRESA FICTICIA".ljust(26)).ljust(80))
        for f, c, x in movs:
            saldo += x
            comun = "17" if "COMISION" in c or "INTERESES" in c else "04"
            t.append(("22" + "    " + ib[8:12] + f"{f:%y%m%d}{f:%y%m%d}" + comun + "000" + signo(x) + cts(x, 14) + "0" * 10 + "0" * 12).ljust(80))
            t.append(("2301" + c[:38].ljust(38)).ljust(80))
        neg, pos = [x for *_, x in movs if x < 0], [x for *_, x in movs if x > 0]
        t.append(("33" + n18 + f"{len(neg):05d}" + cts(sum(neg), 14) + f"{len(pos):05d}" + cts(sum(pos), 14) + signo(saldo) + cts(saldo, 14) + "978").ljust(80))
    t.append(("88" + "9" * 18 + f"{len(t):06d}").ljust(80))
    return "\r\n".join(t) + "\r\n"


def generar(destino):
    destino = Path(destino)
    ext = destino / "extractos"
    ext.mkdir(parents=True, exist_ok=True)
    m = movimientos()
    # CSV, con lo más nuevo arriba, como lo dan muchos bancos
    for ib, nombre in ((NORTE, "norte_cuenta.csv"), (NORTE_POL, "norte_poliza.csv")):
        saldo, filas = APERTURA[ib], []
        for f, c, x in m[ib]:
            saldo += x
            filas.append([f"{f:%d/%m/%Y}", f"{f:%d/%m/%Y}", c, euros(x), euros(saldo)])
        with open(ext / nombre, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["Cuenta", ib])
            w.writerow([])
            w.writerow(["Fecha operación", "Fecha valor", "Concepto", "Importe", "Saldo"])
            w.writerows(filas[::-1])
    (ext / "levante.n43").write_bytes(norma43([(ib, APERTURA[ib], m[ib]) for ib in (LEVANTE, LEVANTE_POL)]).encode("cp1252"))
    wb, saldo = Workbook(), APERTURA[CENTRO]
    ws = wb.active
    ws.append(["Fecha", "Descripción", "Importe", "Saldo"])
    for f, c, x in m[CENTRO]:
        saldo += x
        ws.append([f, c, float(x), float(saldo)])
    wb.save(ext / "caja_centro.xlsx")

    libro(destino / "financiacion.xlsx", "Distribuciones Ejemplo (empresa ficticia)", {
        "Cuentas": [("Banco Norte", "Cuenta principal", NORTE), ("Banco Levante", "Cuenta de cobros", LEVANTE), ("Caja Centro", "Cuenta TPV", CENTRO, "caja_centro")],
        "Pólizas": [("Banco Norte", "Póliza circulante", NORTE_POL, None, 150000, 5.25, date(2027, 1, 31), "Aval de los socios", None, None, None, "Variable"),
                    ("Banco Levante", "Póliza", LEVANTE_POL, None, 100000, 4.90, date(2027, 9, 15), "Personal", None, None, None, "Variable")],
        "Préstamos": [(p.banco, p.nombre, p.tipo, float(p.inicial), float(p.pendiente), p.fecha_pendiente, float(p.interes), float(p.cuota), p.dia, p.vencimiento, "Trimestral" if p.periodo == 3 else "Mensual",
                       None, float(p.iva) or None, p.texto, p.garantia, p.fijo) for p in prestamos()],
        "Otras líneas": [("Caja Centro", "Anticipo de facturas", 80000, 31500, date(2026, 11, 30), date(2027, 6, 30), "Personal", 4.75, "Variable"),
                         ("Banco Norte", "Aval alquiler nave", 12000, 12000, date(2026, 11, 30), date(2028, 3, 31), None)]})


if __name__ == "__main__":
    libro(RAIZ / "plantillas/financiacion.xlsx")
    generar(RAIZ / "ejemplos/empresa-ficticia")
    for p in prestamos():
        c = cuadro(p)
        print(p.nombre, "última cuota:", c[-1].fecha, c[-1].cuota, "frente a", p.cuota)
