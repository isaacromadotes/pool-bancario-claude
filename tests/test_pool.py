import copy
import re
import shutil
from datetime import date, timedelta
from decimal import Decimal as D

import openpyxl
import pytest
import xlwt

import calcular
import excel
import generar_ejemplo as ej
import panel
from avisos import revisar
from calcular import asignar, cuadro, dispuesto_medio, fechas_pago, inicio_periodo, pagos_anteriores
from comun import euros, fecha, importe, numero
from leer_extractos import Extracto, Movimiento, leer_carpeta, leer_norma43, leer_tabla, mismo_numero, unir
from leer_financiacion import Cuenta, Financiacion, Poliza, Prestamo, leer
from main import ejecutar


@pytest.fixture(scope="module")
def carpeta(tmp_path_factory):
    d = tmp_path_factory.mktemp("empresa")
    ej.generar(d)
    return d


@pytest.fixture(scope="module")
def resultado(carpeta):
    return ejecutar(carpeta)


def tipos(avisos):
    return {a.tipo for a in avisos}


# --- Empresa ficticia, contra cifras calculadas aparte ---

def test_saldos_y_dispuesto(resultado):
    pool, *_ = resultado
    m = ej.movimientos()
    final = {k: ej.APERTURA[k] + sum(x[2] for x in v) for k, v in m.items()}
    assert {c.iban: s for c, s in pool.saldos} == {k: final[k] for k in (ej.NORTE, ej.LEVANTE, ej.CENTRO)}
    pol = {l.banco: l for l in pool.lineas if l.clase == "poliza"}
    assert pol["Banco Norte"].dispuesto == -final[ej.NORTE_POL]
    assert pol["Banco Levante"].disponible == 100000 + final[ej.LEVANTE_POL]
    assert pool.efectivo == sum(final[k] for k in (ej.NORTE, ej.LEVANTE, ej.CENTRO))
    assert pool.deuda == sum(l.dispuesto for l in pool.lineas if l.clase != "aval")


def test_avisos_del_ejemplo(resultado):
    assert tipos(resultado[1]) == {"USO_ALTO", "VENCE_PRONTO", "INTERES_DISTINTO", "COMISION_SUBE", "COMISION_NUEVA", "CONCENTRACION"}
    distinto = [a for a in resultado[1] if a.tipo == "INTERES_DISTINTO"]
    assert len(distinto) == 1 and distinto[0].doc.startswith("Banco Levante")


def test_panel(resultado):
    _, _, salida = resultado
    html = (salida / "panel_2026-11-30.html").read_text("utf-8")
    sin_fuentes = re.sub(r"base64,[^)]*", "", html)
    assert "Distribuciones Ejemplo" in html and "<script src" not in html and "@import" not in html
    assert not re.search(r"\b(nan|None|inf)\b", sin_fuentes)
    assert "@font-face" in html


def test_excel_de_direccion(resultado):
    pool, avisos, salida = resultado
    ruta = salida / "pool_bancario_2026-11-30.xlsx"
    valores, formulas = openpyxl.load_workbook(ruta, data_only=True), openpyxl.load_workbook(ruta)
    assert formulas.sheetnames == ["Dashboard", "Operaciones", "Calendario", "Cuotas", "Pagos", "Costes", "Avisos", "Cálculos", "Instrucciones", "Más plantillas"]
    d = valores["Dashboard"]
    assert [d[c].value for c in ("B6", "F6", "J6", "N6")] == pytest.approx([float(x) for x in (pool.deuda, pool.libre, pool.uso / 100, pool.tasa_media / 100)])
    assert all(str(formulas["Dashboard"][c].value).startswith("=") for c in ("B6", "F6", "J6", "N6"))
    # Las tarjetas llevan borde solo por fuera: por dentro salen rayas en algunos visores
    # (en modo lectura, porque openpyxl cambia los bordes de las celdas unidas al abrir)
    fila = next(openpyxl.load_workbook(ruta, read_only=True)["Dashboard"].iter_rows(min_row=6, max_row=6, max_col=16))
    for i in (1, 5, 9, 13):
        izq, medio, der = (c.border for c in fila[i:i + 3])
        assert izq.left.style and not izq.right.style and not medio.left.style and not medio.right.style and not der.left.style and der.right.style
    assert all(ws.max_column <= 26 for ws in formulas)
    # Ninguna fórmula sin su valor guardado: si no, sale vacía en el móvil y en la vista previa
    for ws in formulas:
        for fila in ws.iter_rows():
            for c in fila:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert valores[ws.title][c.coordinate].value is not None, (ws.title, c.coordinate)


def test_indicadores(resultado):
    """Exposición, capacidad libre, uso y coste medio, calculados a mano sobre las operaciones."""
    pool = resultado[0]
    ls = [l for l in pool.lineas if l.clase != "aval"]
    lineas = [l for l in ls if l.clase != "prestamo"]
    assert pool.libre == pool.disponible + D(80000 - 31500)
    assert pool.uso == sum(l.dispuesto for l in lineas) / D(330000) * 100
    assert pool.tasa_media == sum(l.dispuesto * l.interes for l in ls) / pool.deuda
    assert {l.fijo for l in ls} == {"Fijo", "Variable"}


def test_sin_tipo_ni_fijo_o_variable(resultado, tmp_path):
    """Los datos opcionales pueden faltar: salen «n. d.» y no cuentan en la media. Una línea vencida no da dinero."""
    pool = copy.deepcopy(resultado[0])
    for l in pool.lineas:
        l.fijo = ""
        if l.clase == "otra":
            l.interes, l.vencimiento = None, date(2026, 11, 1)
    assert pool.libre == pool.disponible
    assert pool.tasa_media == calcular.tasa_media([l for l in pool.lineas if l.clase in ("poliza", "prestamo")])
    excel.generar(pool, [], tmp_path / "x.xlsx")
    textos = [c.value for f in openpyxl.load_workbook(tmp_path / "x.xlsx", data_only=True)["Dashboard"].iter_rows() for c in f]
    assert "Sin indicar" in textos and "n. d." in textos and "⚠️ VENCIDA" in textos
    html = panel.generar(pool, [])
    assert "Sin indicar" in html and "VENCIDA" in html


def test_pool_sin_nada(tmp_path):
    pool, _ = calcular.calcular(Financiacion(), date(2026, 11, 30), [])
    excel.generar(pool, [], tmp_path / "x.xlsx")
    assert "CONTROL INTEGRAL" in panel.generar(pool, [])


def test_excel_para_el_banco_no_ensena_lo_interno(carpeta, tmp_path):
    ejecutar(carpeta, salida=tmp_path, con_tipos=False)
    wb = openpyxl.load_workbook(tmp_path / "pool_para_el_banco_2026-11-30.xlsx")
    textos = " ".join(str(c.value) for f in wb["Operaciones"].iter_rows() for c in f if c.value)
    assert wb.sheetnames == ["Operaciones"] and "Banco Norte" in textos
    assert "planillasexcel" not in textos and "VAN" not in textos
    assert not re.search("INTERÉS|TASA|Variable|ESTADO|ALERTA|Próxima|COMISION|de más|Comisiones", textos)


def test_plantilla_del_repo_vacia_y_legible():
    avisos = []
    f = leer(ej.RAIZ / "plantillas/financiacion.xlsx", avisos)
    assert not avisos and not f.cuentas and not f.prestamos


def test_el_ejemplo_del_repo_funciona(tmp_path):
    pool, avisos, _ = ejecutar(ej.RAIZ / "ejemplos/empresa-ficticia", salida=tmp_path)
    assert pool.fecha == date(2026, 11, 30) and not [a for a in avisos if a.nivel == "critico"]


# --- Lectura ---

@pytest.mark.parametrize("t,v", [("1.234,56 €", "1234.56"), ("-1,234.56", "-1234.56"), ("1.200", "1200"), ("12,5", "12.5"), ("+3.2", "3.2"), ("100,00-", "-100")])
def test_numero(t, v):
    assert numero(t) == D(v)


@pytest.mark.parametrize("t", ["1,234", "abc", "12-3"])
def test_numero_ambiguo(t):
    with pytest.raises(ValueError):
        numero(t)


def test_euros_redondea_como_excel():
    assert euros(D("245280.50"), 0) == "245.281" and euros(D("-0.004")) == "0,00" and euros(D("-1234.5")) == "-1.234,50"


def test_fechas():
    assert fecha("05/10/26") == fecha("2026-10-05") == fecha("5.10.2026") == date(2026, 10, 5)
    assert fecha("31/02/2026") is None


def n43():
    d = date(2026, 6, 2)
    return ej.norma43([(ej.LEVANTE, D("100.00"), [(d, "COBRO", D("50.25")), (d, "PAGO", D("-200.50"))])])


def test_norma43():
    av = []
    [e] = leer_norma43(n43(), "x.n43", av)
    assert not av and mismo_numero(e.iban, ej.LEVANTE) and not mismo_numero(e.iban, ej.NORTE)
    assert [(m.concepto, m.importe, m.saldo) for m in e.movs] == [("COBRO", D("50.25"), D("150.25")), ("PAGO", D("-200.50"), D("-50.25"))]


def test_norma43_alterada_o_cortada_no_se_usa():
    lineas = n43().splitlines()
    av = []
    assert leer_norma43("\n".join(l for i, l in enumerate(lineas) if i not in (1, 2)), "x", av) == [] and tipos(av) == {"EXTRACTO_INCOMPLETO"}
    av = []
    assert leer_norma43("\n".join(lineas[:-2]), "x", av) == [] and tipos(av) == {"EXTRACTO_INCOMPLETO"}


CAB = ["Fecha", "Concepto", "Importe", "Saldo"]


def test_mismo_dia_al_reves():
    [e] = leer_tabla([CAB, ["01/06/2026", "B", "5,00", "15,00"], ["01/06/2026", "A", "10,00", "10,00"]], "x", [])
    assert [m.concepto for m in e.movs] == ["A", "B"] and e.saldo_inicial == 0


def test_cargo_y_abono():
    [e] = leer_tabla([["Fecha", "Concepto", "Cargo", "Abono", "Saldo"], ["01/06/2026", "A", "", "10,00", "10,00"], ["02/06/2026", "B", "4,00", "", "6,00"]], "x", [])
    assert [m.importe for m in e.movs] == [10, -4]


def test_sin_saldo_o_ilegible_avisa():
    av = []
    assert leer_tabla([CAB[:3], ["01/06/2026", "A", "1,00"]], "x", av) == [] and tipos(av) == {"SIN_SALDO"}
    av = []
    assert leer_tabla([CAB, ["01/06/2026", "A", "1,234", "5,00"]], "x", av) == [] and tipos(av) == {"NO_LEIDO"}


def mov(d, imp, saldo, c="X"):
    return Movimiento(d, c, D(imp), D(saldo))


def extracto(*movs):
    return Extracto("x", list(movs), "", movs[-1].fecha, movs[0].fecha, movs[0].saldo - movs[0].importe)


def test_extractos_solapados_no_duplican():
    a, b, c = mov(date(2026, 6, 1), 10, 10), mov(date(2026, 6, 2), 5, 15), mov(date(2026, 6, 3), 1, 16)
    av = []
    h = unir([extracto(b, c), extracto(a, b)], "x", av)
    assert [m.saldo for m in h.movs] == [10, 15, 16] and not av


# --- Formatos de descarga de bancos. Los archivos son inventados ---

def xls(ruta, filas):
    wb = xlwt.Workbook()
    hoja, dia = wb.add_sheet("Movimientos"), xlwt.easyxf(num_format_str="dd/mm/yyyy")
    for i, fila in enumerate(filas):
        for j, v in enumerate(fila):
            hoja.write(i, j, v, *([dia] if isinstance(v, date) else []))
    wb.save(str(ruta))


def test_xls_antiguo_con_texto_en_dos_columnas(tmp_path):
    xls(tmp_path / "a.xls", [["Movimientos de la cuenta " + ej.NORTE], ["Importes en euros"], ["Fecha", "Fecha valor", "Movimiento", "Más datos", "Importe", "Saldo"],
                             [date(2026, 6, 2), date(2026, 6, 3), "CUOTA PRESTAMO", "PRES.901", -4.5, 5.5], [date(2026, 6, 1), date(2026, 6, 1), "INGRESO", "", 10.0, 10.0]])
    av = []
    [e] = leer_carpeta(tmp_path, av)
    assert not av and mismo_numero(e.iban, ej.NORTE)
    assert [(m.fecha, m.fecha_valor, m.concepto, m.importe, m.saldo) for m in e.movs] == [
        (date(2026, 6, 1), date(2026, 6, 1), "INGRESO", 10, 10), (date(2026, 6, 2), date(2026, 6, 3), "CUOTA PRESTAMO PRES.901", D("-4.5"), D("5.5"))]


def test_xls_que_es_xlsx_y_xls_roto(tmp_path):
    wb = openpyxl.Workbook()
    for f in (CAB, ["01/06/2026", "A", 1, 1]):
        wb.active.append(f)
    wb.save(tmp_path / "a.xlsx")
    (tmp_path / "a.xlsx").rename(tmp_path / "a.xls")
    (tmp_path / "b.xls").write_bytes(b"\xd0\xcf\x11\xe0roto")
    (tmp_path / "c.xls").write_text("<table></table>")
    av = []
    assert len(leer_carpeta(tmp_path, av)) == 1 and [a.doc for a in av] == ["b.xls", "c.xls"]


@pytest.mark.parametrize("cab,fila", [
    (["F. CONTABLE", "F. VALOR", "CÓDIGO", "CONCEPTO", "BENEFICIARIO/ORDENANTE", "OBSERVACIONES", "IMPORTE", "SALDO"], ["02/06/2026", "03/06/2026", "00123", "A", "B", "", 1, 1]),
    (["F. Operativa", "Concepto", "F. Valor", "Importe", "Saldo"], ["02/06/2026", "A B", "03/06/2026", 1, 1]),
    (["Fecha valor", "Fecha", "Concepto", "Importe", "Saldo"], ["03/06/2026", "02/06/2026", "A B", 1, 1]),
    (CAB, [46175, "A B", 1, 1])])
def test_cabeceras_y_fechas_de_varios_bancos(cab, fila):
    av = []
    [e] = leer_tabla([["Titular", "X"], [], [None] * 2, cab, fila], "x", av)
    assert not av and (e.movs[0].fecha, e.movs[0].concepto) == (date(2026, 6, 2), "A B")


def test_iban_en_el_nombre_del_archivo():
    [e] = leer_tabla([CAB, ["01/06/2026", "A", 1, 1]], f"Movimientos_{ej.NORTE}_30112026.xlsx", [])
    assert mismo_numero(e.iban, ej.NORTE)


def test_mismo_movimiento_en_dos_formatos_no_se_duplica():
    av = []
    h = unir([extracto(mov(date(2026, 6, 1), 10, 10, "TRANSF")), extracto(mov(date(2026, 6, 1), 10, 10, "TRANSFERENCIA DE X"))], "x", av)
    assert len(h.movs) == 1 and not av


def test_fecha_de_operacion_desordenada():
    """Un pago con tarjeta del sábado puede salir el lunes, detrás de otros más nuevos."""
    filas = [["08/06/2026", "C", 1, 13], ["06/06/2026", "TARJETA", 2, 12], ["08/06/2026", "A", 10, 10]]
    for orden in (filas, filas[::-1]):
        av = []
        h = unir(leer_tabla([CAB, *orden], "x", av), "x", av)
        assert not av and [m.saldo for m in h.movs] == [10, 12, 13] and h.saldo(date(2026, 6, 8)) == 13
    av = []
    h = unir(leer_tabla([CAB, *filas[1:]], "x", av), "x", av)
    assert not av and h.fin == date(2026, 6, 8) and h.saldo(h.fin) == 12


def test_falta_un_mes_avisa():
    av = []
    unir([extracto(mov(date(2026, 6, 1), 10, 10)), extracto(mov(date(2026, 8, 1), 5, 40))], "x", av)
    assert tipos(av) == {"SALTO_DE_SALDO"}


def test_archivo_no_soportado_y_sin_cuenta(tmp_path):
    (tmp_path / "a.pdf").write_bytes(b"x")
    (tmp_path / "b.csv").write_text("Fecha;Concepto;Importe;Saldo\n01/06/2026;A;1,00;1,00\n", "utf-8")
    av = []
    exts = leer_carpeta(tmp_path, av)
    asignar(exts, [Cuenta("B", "C", archivo="otra")], av)
    assert tipos(av) == {"NO_LEIDO", "EXTRACTO_SIN_CUENTA"}


# --- Financiación ---

def test_porcentaje_con_formato_de_excel(tmp_path):
    ej.libro(tmp_path / "f.xlsx", "X", {"Pólizas": [("B", "P", None, "b", 1000, 0.0525, date(2027, 1, 1))]})
    wb = openpyxl.load_workbook(tmp_path / "f.xlsx")
    wb["Pólizas"]["F4"].number_format = "0.00%"
    wb.save(tmp_path / "f.xlsx")
    assert leer(tmp_path / "f.xlsx", []).polizas[0].interes == D("5.25")


def test_fila_incompleta_avisa(tmp_path):
    ej.libro(tmp_path / "f.xlsx", "X", {"Pólizas": [("B", "P", None, "b", None, 5, date(2027, 1, 1))]})
    av = []
    assert not leer(tmp_path / "f.xlsx", av).polizas and tipos(av) == {"FILA_INCOMPLETA"} and av[0].nivel == "critico"


# --- Cálculo ---

def prestamo(**k):
    base = dict(banco="B", nombre="P", tipo="Préstamo", pendiente=D(12000), fecha_pendiente=date(2026, 1, 31), interes=D(6), cuota=D("1032.80"), dia=31, vencimiento=date(2027, 1, 31))
    return Prestamo(**(base | k))


def test_cuadro_frances():
    # 12.000 € al 6 % en 12 meses: cuota 1.032,80 €, primer mes 60 € de interés
    c = cuadro(prestamo())
    assert len(c) == 12 and c[0].interes == 60 and c[0].pendiente == D("11027.20") and c[0].fecha == date(2026, 2, 28)
    assert c[-1].pendiente == 0 and abs(c[-1].cuota - D("1032.80")) < D("0.10")


def test_pagos_anteriores_deshacen_el_cuadro():
    todo = cuadro(prestamo())
    p = prestamo(pendiente=todo[5].pendiente, fecha_pendiente=todo[5].fecha, inicial=D(12000))
    antes = pagos_anteriores(p, date(2026, 1, 31))
    assert [x.fecha for x in antes] == [x.fecha for x in todo[:6]]
    assert all(abs(a.interes - b.interes) <= D("0.02") for a, b in zip(antes, todo))


def test_trimestral_y_pago_final():
    p = prestamo(periodo=3, vencimiento=date(2026, 12, 15), dia=15, cuota=D(180), pago_final=D(12000))
    assert fechas_pago(p, p.fecha_pendiente, p.vencimiento) == [date(2026, 3, 15), date(2026, 6, 15), date(2026, 9, 15), date(2026, 12, 15)]
    assert cuadro(p)[-1].cuota == 12180


def test_periodo_a_fin_de_mes():
    assert inicio_periodo(date(2026, 6, 30), 3) == date(2026, 3, 31)
    assert inicio_periodo(date(2026, 11, 15), 3) == date(2026, 8, 15)


def test_dispuesto_medio():
    h = unir([extracto(mov(date(2026, 1, 1), 0, 0), mov(date(2026, 1, 6), -100, -100))], "x", [])
    assert dispuesto_medio(h, date(2026, 1, 1), date(2026, 1, 11)) == 50
    assert dispuesto_medio(h, date(2025, 12, 1), date(2026, 1, 11)) is None


def montar(poliza=None, movs=(), prestamos=(), dia=date(2026, 6, 30), cta=()):
    p = Poliza("B", "Pol", limite=D(1000), interes=D(5), vencimiento=date(2028, 1, 1), **(poliza or {}))
    p.historia = unir([extracto(*movs)] if movs else [], "x", [])
    f = Financiacion("X", [], [p] if movs or poliza else [], list(prestamos))
    if cta:
        c = Cuenta("B", "Cta")
        c.historia = unir([extracto(*cta)], "x", [])
        f.cuentas.append(c)
    av = []
    pool, cuadros = calcular.calcular(f, dia, av)
    revisar(pool, f, cuadros, av)
    return pool, av


def test_limite_superado_y_vencida():
    pool, av = montar(movs=[mov(date(2026, 6, 29), -1200, -1200)])
    assert "LIMITE_SUPERADO" in tipos(av) and pool.disponible == 0
    p = Poliza("B", "Pol", limite=D(1000), interes=D(5), vencimiento=date(2026, 6, 1))
    p.historia = unir([extracto(mov(date(2026, 6, 29), -100, -100))], "x", [])
    av = []
    f = Financiacion("X", [], [p])
    pool, c = calcular.calcular(f, date(2026, 6, 30), av)
    revisar(pool, f, c, av)
    assert "VENCIDA" in tipos(av) and pool.disponible == 0 and pool.deuda == 100


def test_poliza_sin_extracto_y_signo():
    pool, av = montar(poliza={"garantia": "x"})
    assert "SIN_EXTRACTO" in tipos(av) and not pool.lineas
    _, av = montar(movs=[mov(date(2026, 6, 28), 100, 500), mov(date(2026, 6, 29), 100, 600)])
    assert "SIGNO_DUDOSO" in tipos(av)


def test_descubierto():
    _, av = montar(cta=[mov(date(2026, 6, 29), -50, -50)])
    assert "DESCUBIERTO" in tipos(av)


def test_cuota_distinta_y_no_encontrada():
    p = prestamo(texto="PRESTAMO 1")
    cargo = lambda x: [mov(date(2026, 5, 1), 0, 9000), mov(date(2026, 5, 31), -D(x), 9000 - D(x), "RECIBO PRESTAMO 1"), mov(date(2026, 6, 20), 0, 9000 - D(x))]
    dia = date(2026, 6, 20)
    assert not {"CUOTA_DISTINTA", "CUOTA_NO_ENCONTRADA"} & tipos(montar(prestamos=[p], cta=cargo("1032.80"), dia=dia)[1])
    assert "CUOTA_DISTINTA" in tipos(montar(prestamos=[p], cta=cargo("1050.00"), dia=dia)[1])
    otra = [mov(date(2026, 5, 1), 0, 9000), mov(date(2026, 6, 20), 0, 9000)]
    assert "CUOTA_NO_ENCONTRADA" in tipos(montar(prestamos=[p], cta=otra, dia=dia)[1])


def test_prestamo_mal_apuntado():
    assert "PRESTAMO_NO_CUADRA" in tipos(montar(prestamos=[prestamo(cuota=D(500))])[1])
    assert "PRESTAMO_NO_CUADRA" not in tipos(montar(prestamos=[prestamo()])[1])


def test_poliza_en_positivo():
    p = Poliza("B", "Pol", archivo="pol", limite=D(1000), interes=D(5), vencimiento=date(2028, 1, 1), en_positivo=True)
    e = extracto(mov(date(2026, 6, 1), 300, 300))
    e.archivo = "pol.csv"
    asignar([e], [p], [])
    assert p.historia.saldo(date(2026, 6, 2)) == -300


def test_panel_escapa_el_html(carpeta, tmp_path):
    shutil.copytree(carpeta, tmp_path / "c")
    ruta = tmp_path / "c/financiacion.xlsx"
    wb = openpyxl.load_workbook(ruta)
    wb["Empresa"]["B1"] = "<script>alert(1)</script>"
    wb.save(ruta)
    _, _, salida = ejecutar(tmp_path / "c")
    assert "<script>alert" not in next(salida.glob("*.html")).read_text("utf-8")


def test_solo_cuentas_sin_deuda(tmp_path):
    ej.libro(tmp_path / "financiacion.xlsx", "X", {"Cuentas": [("B", "C", None, "banco")]})
    (tmp_path / "extractos").mkdir()
    (tmp_path / "extractos/banco.csv").write_text("Fecha;Concepto;Importe;Saldo\n01/06/2026;A;1,00;1,00\n", "utf-8")
    pool, avisos, _ = ejecutar(tmp_path)
    assert pool.deuda == 0 and not avisos
