# Pool Bancario con Claude

Un panel con todo lo que tu empresa tiene y debe en sus bancos: saldos, pólizas, préstamos, vencimientos y avisos. Sale de los extractos y de un Excel con los datos de tus contratos.

[![Licencia MIT](https://img.shields.io/badge/licencia-MIT-blue.svg)](LICENSE)

> **Proyecto en desarrollo (versión 0.1).** Probado con empresas ficticias y con archivos inventados que imitan las descargas de varios bancos. Todavía no se ha probado con extractos reales. Revisa el resultado antes de enviarlo a un banco.

## Qué es un pool bancario

Es la lista de toda la financiación de una empresa: con qué banco, cuánto límite, cuánto se ha usado, cuánto queda y cuándo vence. Los bancos lo piden antes de dar o renovar crédito.

## Qué recibes

1. **Panel** (`panel_AAAA-MM-DD.html`): se abre en el navegador con doble clic, sin internet.
2. **Excel de dirección** (`pool_bancario_AAAA-MM-DD.xlsx`): dashboard, operaciones, calendario de vencimientos, cuotas, costes y avisos.
3. **Excel para el banco** (`pool_para_el_banco_AAAA-MM-DD.xlsx`): una hoja, sin avisos ni costes.
4. **Avisos** (`avisos_AAAA-MM-DD.md`): qué mirar.

## Qué avisa

- Póliza muy usada o por encima del límite.
- Línea que vence en menos de 90 días.
- Intereses de una póliza distintos de los pactados.
- Cuota de préstamo que no coincide o que no aparece.
- Comisión nueva o que sube.
- Extractos que faltan, que están cortados o que no cuadran.

## Qué necesitas

| Qué | De dónde sale | Cada cuánto |
| --- | --- | --- |
| Extractos | Tu banca online: Norma 43, CSV o Excel (`.xls` o `.xlsx`), con saldo | Cada mes o cada semana |
| `financiacion.xlsx` | Tus contratos y recibos: límites, intereses, vencimientos | Una vez, y al cambiar algo |

El extracto no trae el límite, el interés ni el vencimiento. Por eso hace falta el Excel.

## Instalación

Necesitas **Python 3.12** o posterior, `git` y, para usarlo con Claude, [Claude Code](https://code.claude.com).

**Windows (PowerShell)**

```powershell
git clone https://github.com/isaacromadotes/pool-bancario-claude.git
cd pool-bancario-claude
python -m pip install -r skills\pool-bancario\scripts\requirements.txt
New-Item -ItemType Directory -Force "$HOME\.claude\skills" | Out-Null
Copy-Item -Recurse skills\pool-bancario "$HOME\.claude\skills\"
```

**Mac / Linux**

```bash
git clone https://github.com/isaacromadotes/pool-bancario-claude.git
cd pool-bancario-claude
python3 -m pip install -r skills/pool-bancario/scripts/requirements.txt
mkdir -p ~/.claude/skills
cp -r skills/pool-bancario ~/.claude/skills/
```

## Pruébalo con la empresa ficticia

```bash
python skills/pool-bancario/scripts/main.py ejemplos/empresa-ficticia
```

En Mac y Linux, `python3`. Abre después `ejemplos/empresa-ficticia/output/panel_2026-11-30.html`.

## Úsalo con tu empresa

1. Crea una carpeta **fuera de este repositorio**.
2. Copia en ella `plantillas/financiacion.xlsx` y rellénala. Cada cabecera tiene una nota que explica qué poner.
3. Crea dentro la carpeta `extractos/` y deja ahí los extractos de todas las cuentas y pólizas.
4. Abre Claude Code en esa carpeta y pide: *«Hazme el pool bancario»*. También puedes ejecutar `main.py` con tu carpeta.
5. Lee los avisos.

Deja los extractos de los meses anteriores: con más historia se comprueban los intereses y las comisiones. Si dos archivos repiten días, no se cuentan dos veces.

| Opción | Qué hace |
| --- | --- |
| `--fecha 2026-11-30` | Pool a esa fecha. Si no la pones, la del último extracto |
| `--sin-tipos` | El Excel para el banco no enseña tus tipos de interés |
| `--aviso-uso 70` | Avisa desde el 70 % de uso, en lugar del 80 % |
| `--aviso-dias 120` | Avisa 120 días antes de vencer, en lugar de 90 |

## Lo que no hace

- No se conecta a los bancos: los extractos los descargas tú.
- No lee extractos en PDF.
- No lee los contratos: los datos los pones tú en el Excel. Claude puede ayudarte y tú lo revisas.
- No sigue solo los cambios del interés variable: cuando cambie la cuota, actualiza el Excel. Si la cuota no coincide, avisa.
- Solo euros.
- El dispuesto de anticipos, descuento, confirming y avales lo pones tú.
- No hace previsión de tesorería ni se compara con la CIRBE.

## Cómo se calcula

- **Dispuesto de una póliza**: lo que la cuenta tiene en negativo ese día.
- **Capital pendiente de un préstamo**: el del último recibo menos las cuotas posteriores, con el interés anual dividido entre los periodos del año.
- **Intereses de una póliza**: dispuesto de cada día por el interés pactado, con año de 360 días salvo que indiques 365. Avisa si la diferencia pasa de 5 € y del 3 %.
- **Coste anual aproximado**: intereses y comisiones de tres meses sobre la deuda media. Es una orientación, no la TAE.

## Privacidad

Los scripts se ejecutan en tu ordenador. Lo que Claude lea para ayudarte se procesa en los servidores de Anthropic, según tu plan y tu configuración ([política de datos](https://code.claude.com/docs/en/data-usage)). No subas extractos ni datos reales a este repositorio.

## Tests

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

## Más plantillas

¿Prefieres rellenar tú los datos, sin extractos ni Claude? En [planillasexcel.es](https://planillasexcel.es/tienda/), la tienda de Isaac Romà, hay un [pool bancario para rellenar a mano](https://planillasexcel.es/producto/pool-bancario-excel/). También hay otras que lo acompañan. Son de pago y no hacen falta para usar este proyecto.

- [Flujo de caja mensual](https://planillasexcel.es/producto/plantilla-excel-flujo-caja-mensual/): lo que entra y lo que sale cada mes, con avisos y ratios de liquidez.
- [Conciliación bancaria](https://planillasexcel.es/producto/conciliacion-bancaria-google-sheets/): cuadra el extracto con tu contabilidad y enseña la diferencia. En Google Sheets y en Excel.
- [Control de vencimientos](https://planillasexcel.es/producto/control-de-vencimientos-en-excel/): facturas, contratos y licencias, con avisos a 90, 60 y 30 días.
- [Pack finanzas](https://planillasexcel.es/producto/pack-plantillas-excel-finanzas/): ocho plantillas: resultados, caja, balance y cuadro de mando, entre otras.

¿Vas a pedir financiación para invertir? En [VAN y TIR](https://www.isaacroma.com/blog/van-y-tir/) tienes un artículo gratis, con un ejemplo y una calculadora, para ver si te compensa.

## Autoría y licencia

Lo ha creado Isaac Romà, economista ([isaacroma.com](https://isaacroma.com)). Licencia MIT, ver [LICENSE](LICENSE). La tipografía del panel, Inter, tiene licencia OFL (en `skills/pool-bancario/scripts/fuentes/`).

Si necesitas ayuda para instalarlo o adaptarlo a tu empresa, escríbeme desde [isaacroma.com](https://isaacroma.com).
