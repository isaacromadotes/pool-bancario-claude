"""Genera el pool bancario: panel HTML, Excel para el banco y lista de avisos.

Uso: python main.py CARPETA_DATOS [--fecha AAAA-MM-DD] [--salida CARPETA] [--sin-tipos]
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import excel
import panel
from avisos import revisar
from calcular import asignar, calcular
from comun import euros, fecha, fecha_es
from leer_extractos import leer_carpeta
from leer_financiacion import leer

TITULOS = {"critico": "Críticos", "atencion": "Para mirar", "info": "Informativos"}


def ejecutar(carpeta, dia=None, salida=None, con_tipos=True, uso=80, dias=90):
    carpeta = Path(carpeta)
    ruta = carpeta / "financiacion.xlsx"
    if not ruta.is_file():
        raise SystemExit(f"No encuentro {ruta}. Copia plantillas/financiacion.xlsx en la carpeta y rellénala.")
    avisos = []
    fin = leer(ruta, avisos)
    extractos = leer_carpeta(carpeta / "extractos", avisos)
    asignar(extractos, fin.cuentas + fin.polizas, avisos)
    fines = [c.historia.fin for c in fin.cuentas + fin.polizas if c.historia.fin]
    if dia is None:
        if not fines:
            raise SystemExit("No se ha podido leer ningún extracto:\n" + "\n".join(f"- {a.doc}: {a.texto}" for a in avisos))
        dia = max(fines)
    pool, cuadros = calcular(fin, dia, avisos)
    revisar(pool, fin, cuadros, avisos, uso, dias)
    salida = Path(salida) if salida else carpeta / "output"
    salida.mkdir(parents=True, exist_ok=True)
    base = f"{dia:%Y-%m-%d}"
    (salida / f"panel_{base}.html").write_text(panel.generar(pool, avisos), "utf-8")
    excel.generar(pool, avisos, salida / f"pool_bancario_{base}.xlsx")
    excel.para_el_banco(pool, salida / f"pool_para_el_banco_{base}.xlsx", con_tipos)
    (salida / f"avisos_{base}.md").write_text(texto_avisos(pool, avisos), "utf-8")
    return pool, avisos, salida


def texto_avisos(pool, avisos):
    t = [f"# Avisos del pool a {fecha_es(pool.fecha)}", ""]
    for nivel, titulo in TITULOS.items():
        mios = [a for a in avisos if a.nivel == nivel]
        if mios:
            t += [f"## {titulo}", ""] + [f"- **{a.tipo}** · {a.doc}: {a.texto}" for a in mios] + [""]
    return "\n".join(t if avisos else t + ["Ningún aviso.", ""])


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser(description="Pool bancario: panel, Excel y avisos.")
    p.add_argument("carpeta", help="carpeta con financiacion.xlsx y extractos/")
    p.add_argument("--fecha", help="fecha del pool, AAAA-MM-DD (por defecto, la del último extracto)")
    p.add_argument("--salida", help="carpeta de resultados (por defecto, CARPETA/output)")
    p.add_argument("--sin-tipos", action="store_true", help="el Excel para el banco no enseña tus tipos de interés")
    p.add_argument("--aviso-uso", type=int, default=80, metavar="PCT", help="avisa si una póliza se usa por encima de este %% (80)")
    p.add_argument("--aviso-dias", type=int, default=90, metavar="DIAS", help="avisa si una línea vence antes de estos días (90)")
    a = p.parse_args()
    dia = fecha(a.fecha) if a.fecha else None
    if a.fecha and not dia:
        p.error(f"«{a.fecha}» no es una fecha válida")
    pool, avisos, salida = ejecutar(a.carpeta, dia, a.salida, not a.sin_tipos, a.aviso_uso, a.aviso_dias)
    criticos = sum(x.nivel == "critico" for x in avisos)
    print(f"Pool a {fecha_es(pool.fecha)} | deuda {euros(pool.deuda)} € | efectivo {euros(pool.efectivo)} € | disponible en pólizas {euros(pool.disponible)} €")
    print(f"{len(avisos)} avisos ({criticos} críticos) | {salida}")


if __name__ == "__main__":
    main()
