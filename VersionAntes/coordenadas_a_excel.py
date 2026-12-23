#!/usr/bin/env python3
"""
coordenadas_a_excel.py
Llena las columnas Latitud / Longitud de uno o varios Excel a partir de un
GeoJSON exportado de Google Maps, cruzando por el nombre del TAG.

Uso:
  python coordenadas_a_excel.py                          -> abre ventanas para elegir archivos
  python coordenadas_a_excel.py lugares.json A.xlsx B.xlsx
  python coordenadas_a_excel.py lugares.json *.xlsx --sobrescribir

Requisito: pip install openpyxl
"""
import argparse, json, re, sys, unicodedata
from collections import Counter
from pathlib import Path
import openpyxl

FILAS_BUSQUEDA_ENCABEZADO = 30   # busca los encabezados en las primeras N filas


# ---------------------------------------------------------------- normalización
def limpiar_texto(s):
    """minúsculas, sin tildes, solo letras (ignora números, espacios, símbolos)."""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z]", "", s.lower())


def normalizar_tag(nombre):
    """
    Clave de comparación tolerante al relleno de ceros:
      TA01-PS016-PO  -> TA1-PS16-PO
      TA001-PS016-PO -> TA1-PS16-PO
      TA001-PS04B-PO -> TA1-PS4B-PO
    """
    s = re.sub(r"\s+", "", str(nombre).upper())
    s = re.sub(r"[_–—]", "-", s)
    return "-".join(re.sub(r"(?<![0-9])0+(?=[0-9])", "", seg) for seg in s.split("-"))


# ---------------------------------------------------------------- leer JSON
def nombre_feature(props):
    for k in ("name", "Name", "Title", "title"):
        if props.get(k):
            return props[k]
    loc = props.get("location") or {}
    return loc.get("name")


def leer_json(ruta):
    with open(ruta, encoding="utf-8") as f:
        data = json.load(f)
    exacto, normal, repetidos = {}, {}, Counter()
    for feat in data.get("features", []):
        geom = feat.get("geometry") or {}
        coords = geom.get("coordinates")
        nombre = nombre_feature(feat.get("properties") or {})
        if not nombre or not coords or len(coords) < 2:
            continue
        lon, lat = float(coords[0]), float(coords[1])   # GeoJSON = [lon, lat]
        nombre = str(nombre).strip()
        repetidos[normalizar_tag(nombre)] += 1
        exacto.setdefault(nombre.upper(), (lat, lon))
        normal.setdefault(normalizar_tag(nombre), (lat, lon))
    dup = [k for k, v in repetidos.items() if v > 1]
    print(f"JSON: {len(normal)} puntos con nombre leídos de {Path(ruta).name}")
    if dup:
        print(f"  ⚠ {len(dup)} nombres repetidos en el JSON (se usa el primero): {', '.join(dup[:10])}")
    return exacto, normal


# ---------------------------------------------------------------- Excel
def buscar_encabezados(ws):
    """Devuelve (fila, col_tag, col_lat, col_lon) o None si la hoja no tiene la tabla."""
    for fila in ws.iter_rows(min_row=1, max_row=FILAS_BUSQUEDA_ENCABEZADO):
        col_tag = col_lat = col_lon = None
        for c in fila:
            if c.value is None:
                continue
            t = limpiar_texto(c.value)
            if col_tag is None and ("tablero" in t or t in ("tag", "tagname")):
                col_tag = c.column
            elif col_lat is None and t.startswith("lat"):
                col_lat = c.column
            elif col_lon is None and t.startswith("lon"):
                col_lon = c.column
        if col_tag and col_lat and col_lon:
            return fila[0].row, col_tag, col_lat, col_lon
    return None


def procesar_excel(ruta, exacto, normal, sobrescribir):
    ruta = Path(ruta)
    wb = openpyxl.load_workbook(ruta, keep_vba=ruta.suffix.lower() == ".xlsm")
    total_ok, faltantes, hojas = 0, [], 0

    for ws in wb.worksheets:
        enc = buscar_encabezados(ws)
        if not enc:
            continue
        hojas += 1
        fila_enc, c_tag, c_lat, c_lon = enc
        sufijos = Counter()
        ok = saltados = 0
        for r in range(fila_enc + 1, ws.max_row + 1):
            tag = ws.cell(r, c_tag).value
            if tag is None or not str(tag).strip():
                continue
            tag = str(tag).strip()
            sufijos[tag.split("-")[-1].upper()] += 1
            celda_lat, celda_lon = ws.cell(r, c_lat), ws.cell(r, c_lon)
            if not sobrescribir and celda_lat.value not in (None, "") and celda_lon.value not in (None, ""):
                saltados += 1
                continue
            coord = exacto.get(tag.upper()) or normal.get(normalizar_tag(tag))
            if coord:
                celda_lat.value, celda_lon.value = coord
                celda_lat.number_format = celda_lon.number_format = "0.0000000"
                ok += 1
            else:
                faltantes.append(f"{ws.title}!fila {r}: {tag}")
        suf = ", ".join(f"-{s} ({n})" for s, n in sufijos.most_common(3))
        print(f"  Hoja '{ws.title}': encabezado en fila {fila_enc} | sufijos {suf} | "
              f"{ok} llenados, {saltados} ya tenían dato")
        total_ok += ok

    if not hojas:
        print("  ⚠ No encontré en ninguna hoja las columnas Tablero/TAG, Latitud y Longitud.")
        return
    salida = ruta.with_name(f"{ruta.stem}_coordenadas{ruta.suffix}")
    wb.save(salida)
    print(f"  ✔ {total_ok} filas actualizadas -> {salida.name}")
    if faltantes:
        print(f"  ✘ {len(faltantes)} TAGs sin coordenada en el JSON:")
        for f in faltantes:
            print(f"      {f}")


# ---------------------------------------------------------------- main
def pedir_archivos_gui():
    import tkinter as tk
    from tkinter import filedialog
    tk.Tk().withdraw()
    j = filedialog.askopenfilename(title="Selecciona el JSON de Google Maps",
                                   filetypes=[("JSON / GeoJSON", "*.json *.geojson")])
    if not j:
        sys.exit("Cancelado.")
    x = filedialog.askopenfilenames(title="Selecciona uno o varios Excel",
                                    filetypes=[("Excel", "*.xlsx *.xlsm")])
    if not x:
        sys.exit("Cancelado.")
    return j, list(x)


def main():
    ap = argparse.ArgumentParser(description="Llena Latitud/Longitud en Excel desde un GeoJSON de Google Maps.")
    ap.add_argument("json", nargs="?", help="Archivo JSON exportado de Google Maps")
    ap.add_argument("excels", nargs="*", help="Uno o varios archivos Excel")
    ap.add_argument("--sobrescribir", action="store_true",
                    help="Reemplaza coordenadas que ya existan en el Excel")
    a = ap.parse_args()

    ruta_json, excels = (a.json, a.excels) if a.json and a.excels else pedir_archivos_gui()
    exacto, normal = leer_json(ruta_json)
    for x in excels:
        if Path(x).stem.endswith("_coordenadas"):
            continue
        print(f"\n== {Path(x).name}")
        procesar_excel(x, exacto, normal, a.sobrescribir)

    if not (a.json and a.excels):
        input("\nListo. Presiona Enter para cerrar...")


if __name__ == "__main__":
    main()
