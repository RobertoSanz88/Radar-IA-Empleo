---
name: radar-ia-empleo
description: Genera los ficheros mensuales del Radar IA-Empleo (HTML embebido, HTML sin datos, datos_radar.json y analisis_final.md) a partir del Excel datos_radar.xlsx. Úsala siempre que el usuario aporte datos del radar o pida revisar el borrador, comprobar cifras, ver o cambiar las clasificaciones de exposición (OIT, JRC, Anthropic) o generar los ficheros de salida.
---

# Radar IA-Empleo

## Contenido

- `scripts/radar.py`: único script que se llama. Valida y ejecuta los demás.
- `scripts/Crear_datos_json_y_borrador_analisis.py`, `comprobar_analisis_final.py`, `embeber_datos.py`: el cálculo.
- `scripts/clasificaciones.py`: lee y escribe el Excel de clasificaciones.
- `plantilla/radar-ia-empleo-produccion.html`: la página.

Requisitos: Python 3 y `openpyxl`. No hace falta internet. No modifiques ningún fichero de la habilidad.

## Órdenes

Usa siempre la misma carpeta `--salida` durante toda la conversación.

1. `python scripts/radar.py borrador <ruta de datos_radar.xlsx> --mes "noviembre 2026" --salida <carpeta>`
   Crea `datos_radar.json` y `analisis_borrador.md`.
2. `python scripts/radar.py comprobar <analisis corregido.md> --salida <carpeta>`
   Comprueba el periodo y las cifras del texto.
3. `python scripts/radar.py final <analisis corregido.md> --salida <carpeta>`
   Crea los cuatro ficheros finales y `radar_ficheros_de_salida.zip`.

## Clasificaciones de exposición (OIT, JRC, Anthropic)

La habilidad trae las originales. El usuario puede cambiarlas con un Excel:

- Para dárselo: `python scripts/radar.py clasificaciones <datos_radar.xlsx> --salida <carpeta>` crea
  `clasificaciones.xlsx` (hace falta el Excel de datos para poner los nombres).
- Cuando lo devuelva modificado, añade `--clasificaciones <su fichero>` a la orden `borrador`. La salida lista los
  cambios respecto a las originales. Si ya se había generado el borrador, hay que repetirlo y revisar el texto otra vez.

Nunca edites tú ese Excel ni decidas niveles: los pone el usuario.

Código de salida: 0 = bien; 1 = hay avisos que el usuario debe ver; 2 = no se puede seguir.

Si la conversación se ha reiniciado y la carpeta de salida ya no existe, repite la orden 1 antes de seguir
(sin perder el texto que el usuario haya corregido).

## Formato del análisis (la página deja de mostrarlo si se rompe)

```
<!-- periodo: Noviembre 2026 vs Noviembre 2025 -->

## oit
### Subtítulo
Párrafo.

Otro párrafo con **negrita**.

## jrc
...

## anthropic
...
```
