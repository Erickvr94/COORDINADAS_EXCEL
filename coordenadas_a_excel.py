#!/usr/bin/env python3
"""
coordenadas_a_excel.py
Llena las columnas Latitud / Longitud de uno o varios Excel a partir de un
GeoJSON exportado de Google Maps, cruzando por el nombre del TAG.

Como un mismo TAG puede existir en varias fincas, se puede indicar la ZONA y
solo se usan los puntos del JSON que caen dentro de ella.

Uso:
  python coordenadas_a_excel.py                          -> abre ventanas para elegir archivos
  python coordenadas_a_excel.py lugares.json A.xlsx B.xlsx
  python coordenadas_a_excel.py lugares.json *.xlsx --sobrescribir

  Si el nombre de una zona de zonas.json aparece en el nombre del archivo o en
  las primeras 5 filas (ej. 'PROYECTO: MARAGRO'), se usa automáticamente.

  Con zona (cualquiera de estas formas):
  --zona Maricultura                       -> nombre guardado en zonas.json
  --zona "-2.306580,-79.866305" --radio 1.5  -> círculo: centro y radio en km
  --zona "lat,lon; lat,lon"                -> rectángulo: 2 esquinas opuestas
  --zona "lat,lon; lat,lon; lat,lon; lat,lon" -> 4 esquinas, en cualquier orden
  (con 5 o más puntos se usa como polígono: van en orden, recorriendo el borde)

Si un TAG sigue teniendo más de una ubicación posible NO se llena: se reporta.

Requisito: pip install openpyxl
"""
import argparse, difflib, json, math, re, sys, unicodedata
from collections import Counter, defaultdict
from pathlib import Path
import openpyxl

FILAS_BUSQUEDA_ENCABEZADO = 30   # busca los encabezados en las primeras N filas
RADIO_KM = 1.5                   # radio por defecto cuando la zona es un solo punto
MISMO_PUNTO_KM = 0.03            # repetidos a menos de 30 m se consideran el mismo tablero

# Sinónimos de encabezados (minúsculas, sin tildes). Agrega aquí los que uses.
# No importan mayúsculas, tildes, símbolos ni errores leves como "Logitud".
SINONIMOS_TAG = {"tag", "tags", "tagname", "tablero", "tableros", "etiqueta", "nombre", "name",
                 "codigo", "equipo", "dispositivo", "panel", "identificador", "id"}
SINONIMOS_LAT = {"lat", "latitud", "latitude"}
SINONIMOS_LON = {"lon", "long", "lng", "longitud", "longitude"}
# Si el encabezado tiene alguna de estas palabras, no es una coordenada
NO_COORDENADA = {"cable", "enlace", "onda", "metros", "distancia", "altitud", "altura", "latencia"}

ARCHIVO_ZONAS = Path(__file__).resolve().with_name("zonas.json")


# ---------------------------------------------------------------- normalización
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


# ---------------------------------------------------------------- zonas
def distancia_km(a, b):
    """Distancia aproximada entre dos (lat, lon); suficiente para decenas de km."""
    dx = (a[1] - b[1]) * math.cos(math.radians((a[0] + b[0]) / 2))
    return 111.195 * math.hypot(a[0] - b[0], dx)


def leer_zonas():
    if not ARCHIVO_ZONAS.exists():
        return {}
    with open(ARCHIVO_ZONAS, encoding="utf-8") as f:
        return json.load(f)


class Zona:
    """Un punto = círculo; 2 = rectángulo; 3 o más = polígono."""

    def __init__(self, nombre, puntos, radio_km):
        self.nombre, self.radio_km = nombre, radio_km
        self.puntos = [(float(lat), float(lon)) for lat, lon in puntos]
        if not self.puntos:
            raise ValueError("la zona no tiene puntos")
        for lat, lon in self.puntos:
            if not (-90 <= lat <= 90 and -180 <= lon <= 180):
                raise ValueError(f"coordenada fuera de rango: {lat}, {lon}")
        if len(self.puntos) == 1 and radio_km <= 0:
            raise ValueError("el radio debe ser mayor que 0")
        if len(self.puntos) == 2:
            (a, b), (c, d) = self.puntos
            self.puntos = [(a, b), (a, d), (c, d), (c, b)]
        elif len(self.puntos) == 4:      # ordenar esquinas para que no se cruce el cuadro
            cy = sum(p[0] for p in self.puntos) / 4
            cx = sum(p[1] for p in self.puntos) / 4
            self.puntos.sort(key=lambda p: math.atan2(p[0] - cy, p[1] - cx))

    def contiene(self, p):
        if len(self.puntos) == 1:
            return distancia_km(p, self.puntos[0]) <= self.radio_km
        lat, lon = p
        dentro = False
        for (y1, x1), (y2, x2) in zip(self.puntos, self.puntos[1:] + self.puntos[:1]):
            if (y1 > lat) != (y2 > lat) and lon < (x2 - x1) * (lat - y1) / (y2 - y1) + x1:
                dentro = not dentro
        return dentro

    def __str__(self):
        if len(self.puntos) == 1:
            return f"{self.nombre} (círculo de {self.radio_km} km)"
        return f"{self.nombre} (área de {len(self.puntos)} esquinas)"


def crear_zona(texto, radio_km=None):
    """texto = nombre de zonas.json, o coordenadas 'lat,lon; lat,lon; ...'."""
    texto = (texto or "").strip()
    if not texto:
        return None
    if re.search(r"[A-Za-zÀ-ÿ]", texto):
        zonas = leer_zonas()
        for nombre, z in zonas.items():
            if nombre.strip().lower() == texto.lower():
                return Zona(nombre, z["puntos"], radio_km or z.get("radio_km", RADIO_KM))
        raise ValueError(f"no existe la zona '{texto}' en {ARCHIVO_ZONAS.name}. "
                         f"Disponibles: {', '.join(zonas) or '(ninguna)'}")
    nums = re.findall(r"-?\d+(?:\.\d+)?", texto)
    if len(nums) % 2:
        raise ValueError("cada punto necesita latitud y longitud, con punto decimal")
    puntos = list(zip(nums[::2], nums[1::2]))
    return Zona("coordenadas indicadas", puntos, RADIO_KM if radio_km is None else radio_km)


# ---------------------------------------------------------------- leer JSON
def nombre_feature(props):
    for k in ("name", "Name", "Title", "title"):
        if props.get(k):
            return props[k]
    loc = props.get("location") or {}
    return loc.get("name")


def leer_json(ruta):
    """Devuelve la lista completa de puntos [(nombre, (lat, lon))], sin descartar repetidos."""
    with open(ruta, encoding="utf-8") as f:
        data = json.load(f)
    puntos = []
    for feat in data.get("features", []):
        geom = feat.get("geometry") or {}
        coords = geom.get("coordinates")
        nombre = nombre_feature(feat.get("properties") or {})
        if geom.get("type") != "Point" or not nombre or not coords or len(coords) < 2:
            continue
        lon, lat = float(coords[0]), float(coords[1])   # GeoJSON = [lon, lat]
        if lat == 0 and lon == 0:                       # punto sin ubicación real
            continue
        puntos.append((str(nombre).strip(), (lat, lon)))
    print(f"JSON: {len(puntos)} puntos con nombre leídos de {Path(ruta).name}")
    return puntos


def indexar(puntos, zona):
    """Agrupa por TAG normalizado los puntos que están dentro de la zona."""
    indice = defaultdict(list)
    for nombre, coord in puntos:
        if zona is None or zona.contiene(coord):
            indice[normalizar_tag(nombre)].append((nombre, coord))
    return indice


def distintos(candidatos):
    """Quita los que están prácticamente en el mismo sitio."""
    unicos = []
    for c in candidatos:
        if all(distancia_km(c[1], u[1]) > MISMO_PUNTO_KM for u in unicos):
            unicos.append(c)
    return unicos


def buscar_coord(tag, indice, hay_zona):
    """Devuelve la lista de ubicaciones posibles: 0 = no está, 1 = segura, 2+ = ambigua."""
    cand = distintos(indice.get(normalizar_tag(tag), []))
    if len(cand) > 1 and hay_zona:       # dentro de una finca, la escritura exacta desempata
        iguales = distintos([c for c in indice[normalizar_tag(tag)] if c[0].upper() == tag.upper()])
        if len(iguales) == 1:
            return iguales
    return cand


def parecidos(tag, indice):
    """Nombres de la zona con texto extra: TA058-1 -> 'TA058-1 2024', 'TA058-1-CAPI'."""
    n = normalizar_tag(tag)
    return [nombre for v in indice.values() for nombre, _ in v
            if normalizar_tag(nombre) != n
            and (normalizar_tag(nombre.split()[0]) == n or normalizar_tag(nombre).startswith(n + "-"))]


# ---------------------------------------------------------------- Excel
def palabras(valor):
    t = unicodedata.normalize("NFKD", str(valor)).encode("ascii", "ignore").decode().lower()
    return re.findall(r"[a-z]+", t)


def coincide(valor, sinonimos):
    """True si alguna palabra es un sinónimo, exacto o con un error leve de escritura."""
    for p in palabras(valor):
        if p in sinonimos:
            return True
        if len(p) >= 6 and p[:2] != "al" and difflib.get_close_matches(
                p, [x for x in sinonimos if len(x) >= 7], n=1, cutoff=0.8):
            return True
    return False


def buscar_encabezados(ws, tags_json):
    """Devuelve (fila, col_tag, col_lat, col_lon) o None si la hoja no tiene la tabla."""
    ultima = min(FILAS_BUSQUEDA_ENCABEZADO, ws.max_row)
    for fila in ws.iter_rows(min_row=1, max_row=ultima):
        celdas = [c for c in fila if isinstance(c.value, str) and c.value.strip()]
        coord = [c for c in celdas if not NO_COORDENADA & set(palabras(c.value))]
        lat = next((c.column for c in coord if coincide(c.value, SINONIMOS_LAT)), None)
        lon = next((c.column for c in coord if coincide(c.value, SINONIMOS_LON)), None)
        if not lat or not lon or lat == lon:
            continue

        # Si hay varias columnas posibles (Nombre, Equipo, TAG...), gana la que
        # contiene más nombres que existen en el JSON.
        def aciertos(col):
            return sum(normalizar_tag(v) in tags_json
                       for (v,) in ws.iter_rows(min_row=fila[0].row + 1, min_col=col,
                                                max_col=col, values_only=True) if v is not None)
        posibles = [c.column for c in celdas
                    if c.column not in (lat, lon) and coincide(c.value, SINONIMOS_TAG)]
        mejor = max(posibles, key=aciertos) if posibles else None
        if mejor is None or not aciertos(mejor):
            # Encabezado de TAG desconocido: se deduce por el contenido
            otras = [c.column for c in celdas if c.column not in (lat, lon)]
            otra = max(otras, key=aciertos) if otras else None
            if otra and aciertos(otra) >= 3:
                mejor = otra
        if mejor:
            return fila[0].row, mejor, lat, lon
    return None


def detectar_zona(ruta):
    """Busca un nombre de zonas.json en el nombre del archivo o en las primeras filas."""
    zonas = leer_zonas()
    if not zonas:
        return None
    textos = [Path(ruta).stem]
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    for fila in wb.worksheets[0].iter_rows(max_row=5, values_only=True):
        textos += [v for v in fila if isinstance(v, str)]
    wb.close()
    todo = " ".join(" ".join(palabras(t)) for t in textos)
    halladas = [z for z in zonas if palabras(z)
                and re.search(rf"\b{' '.join(palabras(z))}\b", todo)]
    return halladas[0] if len(halladas) == 1 else None


def procesar_excel(ruta, puntos, zona, sobrescribir):
    indice = indexar(puntos, zona)
    en_zona = [c for v in indice.values() for c in v]
    if zona:
        print(f"  Zona: {zona} -> {len(en_zona)} puntos del JSON")
        lugares = [n for n, _ in en_zona if not re.match(r"(TA|PS|PC)\s*[0-9]", n.upper())]
        if lugares:
            print(f"  Lugares en la zona (verifica que sea la finca): {', '.join(lugares[:6])}")
        if not en_zona:
            print("  ⚠ La zona no contiene ningún punto. No se generó archivo.")
            return
    else:
        print("  ⚠ Sin zona: los TAG repetidos en varias fincas quedarán sin llenar,\n"
              "    y los que aparecen una sola vez podrían ser de otra finca.")
    ruta = Path(ruta)
    wb = openpyxl.load_workbook(ruta, keep_vba=ruta.suffix.lower() == ".xlsm")
    total_ok, faltantes, ambiguos, hojas = 0, [], [], 0

    tags_json = {normalizar_tag(n) for n, _ in puntos}
    for ws in wb.worksheets:
        enc = buscar_encabezados(ws, tags_json)
        if not enc:
            continue
        hojas += 1
        fila_enc, c_tag, c_lat, c_lon = enc
        print(f"  Hoja '{ws.title}': encabezado en fila {fila_enc} -> " + ", ".join(
            f"{q} = '{ws.cell(fila_enc, c).value}' ({ws.cell(fila_enc, c).column_letter})"
            for q, c in (("TAG", c_tag), ("Latitud", c_lat), ("Longitud", c_lon))))
        ok = saltados = 0
        for r in range(fila_enc + 1, ws.max_row + 1):
            tag = ws.cell(r, c_tag).value
            if tag is None or not str(tag).strip():
                continue
            tag = str(tag).strip()
            celda_lat, celda_lon = ws.cell(r, c_lat), ws.cell(r, c_lon)
            if not sobrescribir and celda_lat.value not in (None, "") and celda_lon.value not in (None, ""):
                saltados += 1
                continue
            cand = buscar_coord(tag, indice, zona is not None)
            if len(cand) == 1:
                celda_lat.value, celda_lon.value = cand[0][1]
                celda_lat.number_format = celda_lon.number_format = "0.0000000"
                ok += 1
            elif cand:
                sitios = " | ".join(f"{la:.6f},{lo:.6f}" for _, (la, lo) in cand)
                ambiguos.append(f"{ws.title}!fila {r}: {tag} -> {sitios}")
            else:
                sug = parecidos(tag, indice) if zona else []
                faltantes.append(f"{ws.title}!fila {r}: {tag}"
                                 + (f"   (¿será {' / '.join(sug[:3])}?)" if sug else ""))
        print(f"    {ok} llenados, {saltados} ya tenían dato")
        total_ok += ok

    if not hojas:
        print(f"  ⚠ No encontré TAG, Latitud y Longitud en las primeras {FILAS_BUSQUEDA_ENCABEZADO} filas de "
              "ninguna hoja. Si usas otro nombre, agrégalo a SINONIMOS_* al inicio del script.")
        return
    salida = ruta.with_name(f"{ruta.stem}_coordenadas{ruta.suffix}")
    wb.save(salida)
    print(f"  ✔ {total_ok} filas actualizadas -> {salida.name}")
    if ambiguos:
        print(f"  ⚠ {len(ambiguos)} TAGs con varias ubicaciones, NO llenados (indica o reduce la zona):")
        for f in ambiguos:
            print(f"      {f}")
    if faltantes:
        print(f"  ✘ {len(faltantes)} TAGs sin coordenada en {'la zona' if zona else 'el JSON'}:")
        for f in faltantes:
            print(f"      {f}")


# ---------------------------------------------------------------- main
def pedir_archivos_gui(zona_fija):
    """Devuelve (json, [(excel, zona), ...]); pide la zona de cada Excel."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog
    raiz = tk.Tk()
    raiz.withdraw()
    j = filedialog.askopenfilename(title="Selecciona el JSON de Google Maps",
                                   filetypes=[("JSON / GeoJSON", "*.json *.geojson")])
    if not j:
        sys.exit("Cancelado.")
    x = filedialog.askopenfilenames(title="Selecciona uno o varios Excel",
                                    filetypes=[("Excel", "*.xlsx *.xlsm")])
    if not x:
        sys.exit("Cancelado.")
    trabajos, nombres = [], ", ".join(leer_zonas()) or "(ninguna)"
    for excel in x:
        if Path(excel).stem.endswith("_coordenadas"):
            continue
        zona = zona_fija
        while zona_fija is None:
            t = simpledialog.askstring(
                "Zona de la finca",
                f"Excel: {Path(excel).name}\n\n"
                f"Zonas guardadas: {nombres}\n\n"
                f"Escribe un nombre, una coordenada cercana (radio {RADIO_KM} km)\n"
                "o las 4 esquinas separadas por ;\n"
                "Vacío = sin zona (los repetidos no se llenan)",
                initialvalue=detectar_zona(excel) or "", parent=raiz)
            if t is None:
                sys.exit("Cancelado.")
            try:
                zona = crear_zona(t)
                break
            except ValueError as e:
                messagebox.showerror("Zona no válida", str(e), parent=raiz)
        trabajos.append((excel, zona))
    raiz.destroy()
    return j, trabajos


def main():
    ap = argparse.ArgumentParser(description="Llena Latitud/Longitud en Excel desde un GeoJSON de Google Maps.")
    ap.add_argument("json", nargs="?", help="Archivo JSON exportado de Google Maps")
    ap.add_argument("excels", nargs="*", help="Uno o varios archivos Excel")
    ap.add_argument("--sobrescribir", action="store_true",
                    help="Reemplaza coordenadas que ya existan en el Excel")
    ap.add_argument("--zona", help="Nombre en zonas.json, o coordenadas 'lat,lon' separadas por ;")
    ap.add_argument("--radio", type=float, help=f"Radio en km si la zona es un punto (por defecto {RADIO_KM})")
    # argparse confunde "-2.30,-79.86" con una opción: se une como --zona=-2.30,-79.86
    argv = sys.argv[1:]
    if "--zona" in argv[:-1]:
        i = argv.index("--zona")
        argv[i:i + 2] = [f"--zona={argv[i + 1]}"]
    a = ap.parse_args(argv)
    try:
        zona = crear_zona(a.zona, a.radio)
    except ValueError as e:
        sys.exit(f"Zona no válida: {e}")

    if a.json and a.excels:
        ruta_json = a.json
        trabajos = [(x, zona or crear_zona(detectar_zona(x), a.radio)) for x in a.excels
                    if not Path(x).stem.endswith("_coordenadas")]
    else:
        ruta_json, trabajos = pedir_archivos_gui(zona)
    puntos = leer_json(ruta_json)
    for x, z in trabajos:
        print(f"\n== {Path(x).name}")
        procesar_excel(x, puntos, z, a.sobrescribir)

    if not (a.json and a.excels):
        input("\nListo. Presiona Enter para cerrar...")


if __name__ == "__main__":
    main()
