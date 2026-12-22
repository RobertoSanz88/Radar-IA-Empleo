#!/usr/bin/env python3
"""
radar.py -- punto de entrada de la habilidad de Copilot del Radar IA-Empleo.
No calcula nada: valida el Excel y llama a los scripts del Radar.

    python radar.py borrador  datos_radar.xlsx --mes "noviembre 2026" [--salida DIR] [--clasificaciones XLSX]
    python radar.py clasificaciones datos_radar.xlsx [--salida DIR] [--clasificaciones XLSX]
    python radar.py comprobar analisis_final.md [--salida DIR]
    python radar.py final     analisis_final.md [--salida DIR] [--aceptar-avisos]

Código de salida: 0 = bien, 1 = avisos que el usuario debe ver, 2 = no se puede seguir.
"""
import argparse
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

AQUI = Path(__file__).resolve().parent
# en la habilidad los scripts están junto a este; en el repositorio, en la carpeta de arriba
SCRIPTS = AQUI if (AQUI / "embeber_datos.py").exists() else AQUI.parent
sys.path.insert(0, str(SCRIPTS))
# En la habilidad el HTML está en ../plantilla; en el repositorio, en la carpeta de arriba
PLANTILLA = next((p for p in (AQUI.parent / "plantilla" / "radar-ia-empleo-produccion.html",
                              AQUI.parent / "radar-ia-empleo-produccion.html") if p.exists()), None)
ENTREGA = ("radar-ia-empleo-embebido.html", "radar-ia-empleo-produccion.html",
           "datos_radar.json", "analisis_final.md")


def parar(mensaje):
    print(f"ERROR: {mensaje}")
    sys.exit(2)


def ejecutar(script, *args, cwd):
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    r = subprocess.run([sys.executable, str(SCRIPTS / script), *map(str, args)], cwd=cwd, env=env,
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    print(r.stdout, end="")
    if r.stderr:
        print(r.stderr, end="")
    return r.returncode


def cargar_clasificacion(args, excel):
    """-> (ruta del Excel de clasificaciones o None, clasificación que se va a usar)."""
    import clasificaciones
    import Crear_datos_json_y_borrador_analisis as radar

    junto = excel.parent / clasificaciones.ARCHIVO
    ruta = Path(args.clasificaciones).resolve() if args.clasificaciones else (junto if junto.exists() else None)
    clasif = radar.clasificacion_original()
    if ruta is None:
        return None, clasif
    if not ruta.exists():
        parar(f"No encuentro {ruta}")
    try:
        clasif, cambios = clasificaciones.leer(ruta, clasif)
        radar.validar_tramos(clasif)
    except SystemExit as e:
        parar(str(e))
    return ruta, clasif


def exportar_clasificaciones(args, salida):
    import clasificaciones
    import Crear_datos_json_y_borrador_analisis as radar

    excel = Path(args.fichero).resolve()
    if not excel.exists():
        parar(f"No encuentro {excel}")
    _, clasif = cargar_clasificacion(args, excel)
    destino = salida / clasificaciones.ARCHIVO
    n = clasificaciones.exportar(destino, clasif, radar.nombres_cno(excel))
    print(f"CLASIFICACIONES ({n} ocupaciones): {destino}")
    return 0


def validar_excel(excel, mes, clasif):
    """Comprueba pestañas, periodo y códigos antes de calcular nada. -> lista de avisos."""
    import openpyxl
    import Crear_datos_json_y_borrador_analisis as radar

    wb = openpyxl.load_workbook(excel, data_only=True)
    partes = mes.lower().replace(" de ", " ").split()
    if len(partes) != 2 or not partes[1].isdigit():
        parar(f"El mes se escribe como «noviembre 2026», no «{mes}».")
    nombre, anio = partes[0].capitalize(), int(partes[1])
    esperado = (f"{nombre} {anio - 1}", f"{nombre} {anio}")

    avisos, anuales, codigos = [], set(), set()
    for (_, periodo), (hoja, cols) in radar.SHEETS.items():
        ws = radar.buscar_hoja(wb, hoja)  # para con la lista de hojas si falta alguna
        filas, cab1, cab2 = radar.read_sheet_rows(ws, cols)
        leido = (radar.parse_period_label(cab1), radar.parse_period_label(cab2))
        if periodo == "mes" and leido != esperado:
            parar(f"La pestaña «{ws.title}» trae {leido[0]} y {leido[1]}; "
                  f"se esperaba {esperado[0]} y {esperado[1]}.")
        if periodo == "anio":
            if not all(t.isdigit() and len(t) == 4 for t in leido):
                parar(f"Las cabeceras anuales de «{ws.title}» deben llevar el año con cuatro cifras.")
            anuales.add(leido)
        # nombres y códigos acaban dentro del HTML de la página: no se admite nada que parezca código
        raro = next((f for f in filas if any(c in f"{f['cno']}{f['desc']}" for c in '<>"')), None)
        if raro:
            parar(f"La pestaña «{ws.title}», fila {raro['fila_excel']}, tiene un código o nombre con < > o comillas.")
        if not filas or not sum(f["total1"] for f in filas) or not sum(f["total2"] for f in filas):
            parar(f"La pestaña «{ws.title}» no tiene cifras en alguno de los dos periodos.")
        codigos |= {f["cno"] for f in filas}
    if len(anuales) != 1:
        parar(f"Las dos pestañas anuales no traen los mismos años: {sorted(anuales)}.")

    nuevos = sorted(codigos - set(clasif["oit"]))
    if nuevos:
        avisos.append(f"{len(nuevos)} códigos CNO sin nivel de exposición (no entran en los niveles): "
                      + ", ".join(nuevos[:15]))
    faltan = sorted({c for c, v in clasif["oit"].items() if v in ("Gradient 4", "Gradient 3")} - codigos)
    if faltan:
        avisos.append("Faltan en el Excel ocupaciones de exposición máxima o significativa: " + ", ".join(faltan))
    a1, a2 = next(iter(anuales))
    print(f"Excel correcto: mes {esperado[1]} frente a {esperado[0]}; año {a2} frente a {a1}.")
    return avisos


def borrar_entrega(salida):
    """Quita los ficheros finales de una ejecución anterior, para que nunca se entreguen por error."""
    for nombre in ("radar_ficheros_de_salida.zip", "radar-ia-empleo-embebido.html"):
        (salida / nombre).unlink(missing_ok=True)


def borrador(args, salida):
    borrar_entrega(salida)
    excel = Path(args.fichero).resolve()
    if not excel.exists():
        parar(f"No encuentro {excel}")
    if not args.mes:
        parar("Falta --mes (por ejemplo, --mes \"noviembre 2026\").")
    ruta_clasif, clasif = cargar_clasificacion(args, excel)
    avisos = validar_excel(excel, args.mes, clasif)
    extra = ("--clasificaciones", ruta_clasif) if ruta_clasif else ()
    if ejecutar("Crear_datos_json_y_borrador_analisis.py", excel, salida / "datos_radar.json", *extra, cwd=salida):
        parar("El script de datos ha fallado (mensaje de arriba).")
    for a in avisos:
        print("AVISO:", a)
    print(f"BORRADOR: {salida / 'analisis_borrador.md'}")
    return 1 if avisos else 0


def copiar_analisis(args, salida):
    origen = Path(args.fichero).resolve()
    if not origen.exists():
        parar(f"No encuentro {origen}")
    if not (salida / "datos_radar.json").exists():
        parar("Falta datos_radar.json: ejecuta antes «borrador» con la misma --salida.")
    destino = salida / "analisis_final.md"
    if origen != destino:
        shutil.copyfile(origen, destino)
    return destino


def comprobar(args, salida):
    md = copiar_analisis(args, salida)
    return ejecutar("comprobar_analisis_final.py", md, salida / "datos_radar.json", cwd=salida)


def final(args, salida):
    if PLANTILLA is None:
        parar("No encuentro la plantilla radar-ia-empleo-produccion.html en la habilidad.")
    borrar_entrega(salida)
    if comprobar(args, salida) and not args.aceptar_avisos:
        print("No genero los ficheros finales: enseña los avisos al usuario y, solo si los acepta, "
              "repite con --aceptar-avisos.")
        return 1
    shutil.copyfile(PLANTILLA, salida / "radar-ia-empleo-produccion.html")
    if ejecutar("embeber_datos.py", salida / "radar-ia-empleo-produccion.html", salida / "datos_radar.json",
                salida / "radar-ia-empleo-embebido.html", salida / "analisis_final.md", cwd=salida):
        parar("No se ha podido generar el HTML embebido (mensaje de arriba).")
    paquete = salida / "radar_ficheros_de_salida.zip"
    with zipfile.ZipFile(paquete, "w", zipfile.ZIP_DEFLATED) as z:
        for nombre in ENTREGA:
            z.write(salida / nombre, nombre)
    print("FICHEROS FINALES:")
    for nombre in (*ENTREGA, paquete.name):
        print("  ", salida / nombre)
    return 0


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    p = argparse.ArgumentParser()
    p.add_argument("orden", choices=("borrador", "comprobar", "final", "clasificaciones"))
    p.add_argument("fichero")
    p.add_argument("--mes")
    p.add_argument("--clasificaciones")
    p.add_argument("--salida", default="salida_radar")
    p.add_argument("--aceptar-avisos", action="store_true")
    args = p.parse_args()
    salida = Path(args.salida).resolve()
    salida.mkdir(parents=True, exist_ok=True)
    ordenes = {"borrador": borrador, "comprobar": comprobar, "final": final,
               "clasificaciones": exportar_clasificaciones}
    sys.exit(ordenes[args.orden](args, salida))


if __name__ == "__main__":
    main()
