#!/usr/bin/env python3
"""Empaqueta la habilidad de Copilot (copilot/habilidad_radar.zip) con los scripts y la página actuales."""
import zipfile
from pathlib import Path

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent
CONTENIDO = {
    "SKILL.md": AQUI / "SKILL.md",
    "scripts/radar.py": AQUI / "radar.py",
    "scripts/Crear_datos_json_y_borrador_analisis.py": RAIZ / "Crear_datos_json_y_borrador_analisis.py",
    "scripts/clasificaciones.py": RAIZ / "clasificaciones.py",
    "scripts/comprobar_analisis_final.py": RAIZ / "comprobar_analisis_final.py",
    "scripts/embeber_datos.py": RAIZ / "embeber_datos.py",
    "plantilla/radar-ia-empleo-produccion.html": RAIZ / "radar-ia-empleo-produccion.html",
}

destino = AQUI / "habilidad_radar.zip"
with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
    for nombre, origen in CONTENIDO.items():
        z.write(origen, nombre)
print(f"OK -> {destino} ({destino.stat().st_size / 1024:.0f} KB, {len(CONTENIDO)} ficheros)")
