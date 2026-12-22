#!/usr/bin/env python3
"""
Excel de clasificaciones de exposición a la IA (OIT, JRC y Anthropic), una fila por ocupación CNO.

    python clasificaciones.py [datos_radar.xlsx] [clasificaciones.xlsx]

crea el Excel con las clasificaciones originales y los nombres sacados del Excel de datos. Se modifica, se deja
como clasificaciones.xlsx junto a datos_radar.xlsx y el paso 1 lo usa en lugar de las tablas del script.

Reglas de lectura:
  - celda vacía = esa ocupación queda sin clasificar en ese índice;
  - fila borrada = esa ocupación conserva su clasificación original;
  - las columnas de nombre no se leen.
"""
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ARCHIVO = "clasificaciones.xlsx"
HOJA = "Clasificaciones"
CABECERAS = ["CNO ID", "CNO DESC", "OIT", "JRC", "Anthropic"]
OIT_NIVELES = ["Gradient 4", "Gradient 3", "Gradient 2", "Gradient 1", "Minimal Exposure", "Not Exposed"]
JRC_NIVELES = ["Alta", "Media", "Baja"]
NOMBRE_INDICE = {"oit": "OIT", "jrc": "JRC", "anthropic": "Anthropic"}

AYUDA = [
    "Clasificaciones de exposición a la IA del Radar IA-Empleo",
    "Cambia las columnas OIT, JRC o Anthropic de la pestaña «Clasificaciones» y devuelve este mismo fichero.",
    "OIT: " + ", ".join(OIT_NIVELES) + ". El Radar detalla las ocupaciones de Gradient 4 y Gradient 3.",
    "JRC: " + ", ".join(JRC_NIVELES) + ". El Radar detalla las de exposición Alta.",
    "Anthropic: índice entre 0 y 1. Muy alta desde 0,30; alta desde 0,20; media desde 0,10; baja por debajo.",
    "Celda vacía: la ocupación queda sin clasificar en ese índice. Fila borrada: conserva la original.",
]


def _codigo(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).strip()
    return t.zfill(4) if t.isdigit() else t


def exportar(destino, clasif, nombres):
    """Escribe el Excel a partir de {"oit": {cno: nivel}, "jrc": {cno: "alta"...}, "anthropic": {cno: valor}}."""
    codigos = sorted(set(clasif["oit"]) | set(clasif["jrc"]) | set(clasif["anthropic"]) | set(nombres))
    codigos = [c for c in codigos if len(c) == 4 and c.isdigit()]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = HOJA
    ws.append(CABECERAS)
    for c in codigos:
        jrc = clasif["jrc"].get(c)
        ws.append([c, nombres.get(c, ""), clasif["oit"].get(c) or None, jrc.capitalize() if jrc else None,
                   clasif["anthropic"].get(c)])
    for celda in ws[1]:
        celda.font = Font(bold=True)
        celda.fill = PatternFill("solid", fgColor="DDEFE6")
        celda.alignment = Alignment(vertical="center")
    for columna, ancho in zip("ABCDE", (9, 80, 20, 10, 12)):
        ws.column_dimensions[columna].width = ancho
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:E{len(codigos) + 1}"
    for columna, niveles in (("C", OIT_NIVELES), ("D", JRC_NIVELES)):
        v = DataValidation(type="list", formula1=f'"{",".join(niveles)}"', allow_blank=True,
                           showErrorMessage=True, errorTitle="Nivel no válido", error="Elige un valor de la lista.")
        ws.add_data_validation(v)
        v.add(f"{columna}2:{columna}2000")
    v = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                       showErrorMessage=True, errorTitle="Valor no válido", error="Un número entre 0 y 1.")
    ws.add_data_validation(v)
    v.add("E2:E2000")

    ayuda = wb.create_sheet("Instrucciones")
    for linea in AYUDA:
        ayuda.append([linea])
    ayuda["A1"].font = Font(bold=True)
    ayuda.column_dimensions["A"].width = 110
    wb.save(destino)
    return len(codigos)


def leer(ruta, original):
    """Lee el Excel sobre las clasificaciones originales. -> (clasif, líneas que resumen los cambios)."""
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb[HOJA] if HOJA in wb.sheetnames else wb.worksheets[0]
    cab = {str(c.value or "").strip().lower(): i for i, c in enumerate(ws[1])}
    faltan = [h for h in ("CNO ID", "OIT", "JRC", "Anthropic") if h.lower() not in cab]
    if faltan:
        raise SystemExit(f"En {Path(ruta).name} faltan las columnas: {', '.join(faltan)}.")

    nuevo = {k: dict(v) for k, v in original.items()}
    oit_validos = {n.lower(): n for n in OIT_NIVELES}
    jrc_validos = {n.lower() for n in JRC_NIVELES}
    errores, vistos = [], set()
    for fila, valores in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        celda = {k: (valores[i] if i < len(valores) else None) for k, i in cab.items()}
        celda = {k: (None if isinstance(v, str) and not v.strip() else v) for k, v in celda.items()}
        if celda["cno id"] is None:
            if any(celda[k] is not None for k in ("oit", "jrc", "anthropic")):
                errores.append(f"fila {fila}: falta el código CNO")
            continue
        cno = _codigo(celda["cno id"])
        if not (len(cno) == 4 and cno.isdigit()):
            errores.append(f"fila {fila}: «{cno}» no es un código CNO de 4 cifras")
            continue
        if cno in vistos:
            errores.append(f"fila {fila}: el código {cno} está repetido")
            continue
        vistos.add(cno)

        oit, jrc, anth = celda["oit"], celda["jrc"], celda["anthropic"]
        if oit is not None:
            oit = oit_validos.get(str(oit).strip().lower())
            if oit is None:
                errores.append(f"fila {fila}: OIT «{celda['oit']}» no es un nivel válido")
        if jrc is not None:
            jrc = str(jrc).strip().lower()
            if jrc not in jrc_validos:
                errores.append(f"fila {fila}: JRC «{celda['jrc']}» no es Alta, Media ni Baja")
        if anth is not None:
            try:
                anth = float(str(anth).strip().replace(",", "."))
            except ValueError:
                anth = -1.0
            if not 0 <= anth <= 1:
                errores.append(f"fila {fila}: Anthropic «{celda['anthropic']}» no es un número entre 0 y 1")
        for indice, valor in (("oit", oit), ("jrc", jrc), ("anthropic", anth)):
            if valor is None:
                nuevo[indice].pop(cno, None)
            else:
                nuevo[indice][cno] = valor
    if errores:
        mas = f" (y {len(errores) - 15} más)" if len(errores) > 15 else ""
        raise SystemExit(f"Errores en {Path(ruta).name}:\n  " + "\n  ".join(errores[:15]) + mas)
    if not vistos:
        raise SystemExit(f"{Path(ruta).name} no tiene ninguna ocupación.")
    return nuevo, resumir(original, nuevo, vistos)


def resumir(original, nuevo, vistos):
    def texto(indice, v):
        if v is None:
            return "sin clasificar"
        return v.capitalize() if indice == "jrc" else v

    lineas = []
    for indice, nombre in NOMBRE_INDICE.items():
        a, b = original[indice], nuevo[indice]
        cambios = []
        for c in sorted(set(a) | set(b)):
            x, y = a.get(c), b.get(c)
            igual = abs(x - y) < 1e-9 if indice == "anthropic" and None not in (x, y) else x == y
            if not igual:
                cambios.append(f"{c}: {texto(indice, x)} → {texto(indice, y)}")
        if cambios:
            mas = f"; y {len(cambios) - 10} más" if len(cambios) > 10 else ""
            lineas.append(f"{nombre}, {len(cambios)} {'cambio' if len(cambios) == 1 else 'cambios'}: " + "; ".join(cambios[:10]) + mas)
    ausentes = (set(original["oit"]) | set(original["anthropic"])) - vistos
    if len(ausentes) == 1:
        lineas.append(f"La ocupación {min(ausentes)} no está en el fichero y conserva su clasificación original.")
    elif ausentes:
        lineas.append(f"{len(ausentes)} ocupaciones no están en el fichero y conservan su clasificación original.")
    return lineas or ["Sin cambios respecto a las originales."]


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    import Crear_datos_json_y_borrador_analisis as radar

    datos = Path(sys.argv[1] if len(sys.argv) > 1 else "datos_radar.xlsx")
    destino = Path(sys.argv[2]) if len(sys.argv) > 2 else datos.resolve().parent / ARCHIVO
    if not datos.exists():
        raise SystemExit(f"No encuentro {datos} (se usa para poner el nombre de cada ocupación).")
    if destino.exists():
        raise SystemExit(f"{destino} ya existe: renómbralo o bórralo antes, para no perder cambios.")
    n = exportar(destino, radar.clasificacion_original(), radar.nombres_cno(datos))
    print(f"OK -> {destino} ({n} ocupaciones)")


if __name__ == "__main__":
    main()
