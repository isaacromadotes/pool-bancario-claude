---
name: pool-bancario
description: Genera el pool bancario de una empresa española a partir de sus extractos (Norma 43, CSV o Excel) y de un Excel con pólizas y préstamos. Crea un panel HTML, un Excel con dashboard para dirección, otro para enviar al banco y una lista de avisos. Usa esta skill cuando el usuario pida el pool bancario, un panel de sus bancos, cuánto debe a cada banco, cuánto le queda en las pólizas, qué vence, o revisar intereses y comisiones del banco.
author: Isaac Romà
author_url: https://isaacroma.com
version: 0.1.0
license: MIT
---

# Skill: Pool bancario

No calcules el pool a mano: usa siempre los scripts de `scripts/`.

## 1. Prepara la carpeta

La carpeta de la empresa necesita:

- `financiacion.xlsx`, con las hojas Empresa, Cuentas, Pólizas, Préstamos y Otras líneas. El modelo está en `plantillas/` del repositorio.
- `extractos/`, con los extractos de todas las cuentas y pólizas.

Si falta alguna librería: `python -m pip install -r scripts/requirements.txt`.

**Si el usuario te da un contrato o un recibo** para rellenar el Excel:

1. Lee el límite, el interés, si es fijo o variable, el vencimiento, la cuota y el capital pendiente.
2. Enséñale cada dato junto a la frase del documento de donde sale.
3. Escríbelo en `financiacion.xlsx` solo cuando lo confirme. Si un dato no está, pregúntalo. No lo inventes.

## 2. Ejecuta

```bash
python scripts/main.py CARPETA --fecha AAAA-MM-DD
```

Sin `--fecha`, usa la del último extracto. Con `--sin-tipos`, el Excel para el banco no enseña los tipos de interés. Los resultados quedan en `CARPETA/output`. Al banco se envía solo `pool_para_el_banco_AAAA-MM-DD.xlsx`: el otro Excel lleva avisos y costes.

## 3. Revisa con el usuario

1. Lee `avisos_AAAA-MM-DD.md` entero.
2. Empieza por los **críticos**: indican que falta algo en el pool o que hay un problema grave. Con críticos de lectura (`NO_LEIDO`, `SIN_EXTRACTO`, `EXTRACTO_SIN_CUENTA`, `EXTRACTO_INCOMPLETO`, `FILA_INCOMPLETA`, `SALTO_DE_SALDO`, `SIN_SALDO`), di que el pool está incompleto y que no se debe enviar al banco todavía.
3. Plantea los demás de uno en uno, con qué hacer.
4. Un aviso de intereses o de comisiones es algo que preguntar al banco, no la prueba de un error. Dilo así.

## 4. Corrige y repite

- Extracto sin cuenta: pon el IBAN o un trozo del nombre del archivo en su fila.
- Cuota distinta: actualiza la cuota, el interés, el capital pendiente y su fecha con el último recibo.
- Póliza siempre en positivo: escribe «sí» en «Dispuesto en positivo».
- Salto de saldo: falta un extracto. Pídelo.

Pide permiso antes de cambiar `financiacion.xlsx`. No toques los extractos.

## Límites

No se conecta a los bancos, no lee extractos en PDF, solo trabaja en euros y no sustituye a un asesor. No subas datos reales a ningún repositorio.

Autoría: Isaac Romà — https://isaacroma.com
