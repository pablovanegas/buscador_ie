#!/usr/bin/env python3
"""Tablero de permanencia escolar y auditoría de ubicaciones para el Buscador IE.

Qué hace, en este orden:
  1. Ubicaciones. Cruza por código DANE la sede principal de cada institución del buscador (DATA, en
     index.html) y cada sede de SINEB con la capa de sedes educativas del DUE (sedes_educativas_p.xls):
       - coordenadas: siempre las de la capa;
       - dirección: se conserva la del buscador si es la misma dirección (solo cambia el formato); si es
         distinta, se reemplaza por la de la capa en formato legible («Carrera 70 # 53-02»);
       - barrio: el de la capa.
     Si una sede no está en la capa, usa la ubicación geocodificada del DUE.
     Escribe en index.html la variable UBIC (una línea), que la página aplica al cargar. Así
     integrar_sineb.py puede volver a correr sin borrar las correcciones.
     Qué sedes tiene cada institución lo sigue diciendo SINEB 2026: la capa es vigencia 2024.
  2. Indicadores. Calcula por institución y por sede los indicadores del tablero de permanencia y los
     escribe en datos/tablero.js. Solo conteos: ningún dato de estudiantes sale de las bases.
  3. Reportes. datos/auditoria_ubicaciones.xlsx (cada cambio con su antes y después) y
     datos/reporte_tablero.xlsx (indicadores por institución, cruces sin resolver, duplicados, fechas).

Fuentes. Se leen desde una carpeta FUERA del repositorio, porque tienen datos personales de estudiantes y
nunca se suben. Con --bases el script reconoce cada archivo por su nombre:
  ausentismo  Reporte de ausentismo para informes (hoja Gestión)          «ausentismo»
  retirados   Base completa cruzada de RETIRADOS                           «retirad»
  matricula   Matrícula oficial por institución                            «matricula»
  mesas       Mesas de permanencia (exportación de Forms)                  «mesas»
  due         DUE y directorio de núcleos (hoja DUE): rector, guardián,    «due»
              apoyo transversal y ubicación geocodificada
  sedes       Capa de sedes educativas (sedes_educativas_p.xls)            «sedes_educativas»

Reglas (las mismas del tablero de ejemplo de la I.E. Marco Fidel Suárez):
  - Ausentes: casos del reporte de ausentismo con FECHA DE REPORTE hasta el corte, asignados a la
    institución de matrícula (DANE institucion matricula). Con --regla-ausentes reportada se asignan a la
    institución que reportó. Acompañado y activo = ESTADO DEL CASO «Reintegrado».
    Sede = DANE_SEDE. Si esa sede no es de la institución, el caso se cuenta en la sede principal (regla
    de matrícula) o en «Hoy en otra institución» (regla reportada).
  - Retirados con matrícula gestionada: Estado SIMAT = MATRICULADO en la institución de «IE SIMAT», sin
    repetir estudiante (mismo per_id o mismo documento). Sede = la sede de la que se retiró
    (codigo_dane_sede de la base); si se retiró de otra institución, va a «Venían de otras instituciones».
  - Mesas de permanencia: registros con fecha hasta el corte. Se cuentan todas las filas, como en el
    ejemplo; las que se repiten salen en el reporte.
  - Matrícula: «Matrícula oficial total» del archivo de matrícula (es por institución, no por sede).

Uso:
  python3 scripts/actualizar_tablero.py --bases "C:/ruta/a/las/bases" [--corte 2026-11-01]
         [--regla-ausentes matricula|reportada] [--solo-auditoria]
  Cualquier archivo se puede indicar a mano: --ausentismo, --retirados, --matricula, --mesas, --due, --sedes.

Correr DESPUÉS de integrar_sineb.py. Es idempotente: reemplaza UBIC, datos/tablero.js y los reportes.
"""
import argparse
import json
import math
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
HTML = ROOT / "index.html"
OUT_JS = ROOT / "datos" / "tablero.js"
OUT_AUD = ROOT / "datos" / "auditoria_ubicaciones.xlsx"
OUT_REP = ROOT / "datos" / "reporte_tablero.xlsx"

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
FUENTES = {  # rol -> patrón del nombre de archivo
    "ausentismo": r"ausentismo",
    "retirados": r"retirad",
    "matricula": r"matr[ií]cula",
    "mesas": r"mesas",
    "sedes": r"sedes[_ ]educativas",
    "due": r"(^|[^a-z])due([^a-z]|$)",
}
UMBRAL_OK, UMBRAL_MAL = 200, 500   # metros: hasta 200 m es la misma ubicación; más de 500 m está mal ubicada


# ── texto ────────────────────────────────────────────────────────────
def deacc(s):
    return unicodedata.normalize("NFD", str(s if s is not None else "")).encode("ascii", "ignore").decode()


def norm(s):
    return re.sub(r"[^a-z0-9]", "", deacc(s).lower())


def limpio(v):
    """Texto sin espacios sobrantes; vacío para NaN/None."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return ""
    s = re.sub(r"\s+", " ", str(v)).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def dane(v):
    """Código DANE como texto de dígitos (tolera 105001002119.0)."""
    s = limpio(v)
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return re.sub(r"\D", "", s)


def norm_ie(s):
    """Llave para cruzar instituciones por nombre (Mesas, IE SIMAT)."""
    t = " " + deacc(s).upper() + " "
    t = re.sub(r"\s-\s*\d{9,}\s*$", " ", t)                       # «NOMBRE -305001022640»
    t = re.sub(r"\b(INSTITUCION EDUCATIVA|INST\.? EDUCATIVA|I\.\s?E\.?|IE)(?=\s)", " IE ", t)
    t = re.sub(r"\b(CENTRO EDUCATIVO|C\.\s?E\.?)(?=\s)", " CE ", t)
    return re.sub(r"[^A-Z0-9]", "", t)


# Tildes que las fuentes omiten (se aplican solo a nombres de instituciones, sedes y personas)
ACENTOS = {deacc(w).lower(): w for w in """
Institución Educación Sección Técnico Técnica Académico Académica Básica Pública Pedagógico Politécnico
Ecológico Agrícola Música Católico Católica República América México Perú Panamá Japón Bogotá Medellín
Belén Itagüí Alcázar Arví Sabiduría Corazón Asunción Concepción Ancón José María Jesús Ángel Ángela Bolívar
Suárez Gómez López Pérez Martínez Rodríguez Ramírez Hernández Jiménez González Sánchez Gutiérrez Díaz Álvarez
Fernández Vásquez Velásquez Vélez Andrés Simón Ramón Inés Héctor Débora Félix Núñez García Martín Agustín
Sebastián Cristóbal Joaquín Julián Damián Fátima Pío Raúl Rubén Germán Adrián Iván Tomás Lucía Sofía Mónica
Márquez Benítez Garcés Córdoba Guzmán Mejía Peláez Sáenz Páez León Galán Tobón Rendón Girón Colón Gaitán
Juárez Darío Belalcázar Hernán Víctor Monseñor Ríos Úsuga Muñoz Ángeles Nicolás Alcaldía Alegría Travesías
Playón Echavarría Arbeláez Eliécer Berrío Céspedes Mendía César Castrillón Múnera Benjamín Fabián Elías Matías
Zúñiga Ávila Moisés Efraín Policarpa Avendaño
""".split()}
# Medias técnicas: se muestran en tipo oración («Ejecución de programas deportivos»)
MT_ACENTOS = {deacc(w).lower(): w for w in """
agrícola analítica animación aplicación arquitectónico automatización conservación construcción contabilización
contemporáneos distribución edición ejecución elaboración eléctricas eléctricos electromecánico electrónicos
escénicas expresión fabricación fundición grabación gráfico implementación informáticos ingeniería instalación
integración interpretación línea logística logísticas marroquinería mecánica metalistería música nómina operación
organización orientación producción programación promotoría químico recreación técnicas técnico teleinformáticos
turística visualización diseño
""".split()}
MT_ACENTOS.update({"asitencia": "asistencia", "ntegracion": "integración"})
CONECTORES = {"de", "del", "y", "e", "en", "al", "a", "con", "para", "por", "o"}
ARTICULOS = {"la", "el", "los", "las"}
SIGLAS = {"IE", "CE", "II", "III", "IV", "INEM", "CEFA", "UPB", "ITM", "SENA", "CLEI", "PFC", "ITI", "UCN"}


def bonito(s):
    """«INSTITUCION EDUCATIVA MARCO FIDEL SUAREZ» -> «Institución Educativa Marco Fidel Suárez»."""
    s = limpio(s)
    if not s:
        return ""
    out = []
    for i, w in enumerate(s.split(" ")):
        partes = []
        for p in w.split("-"):
            lw = p.lower()
            prev = out[-1].lower() if out else ""
            if p.upper().strip(".,()") in SIGLAS:
                partes.append(p.upper())
            elif i and lw in CONECTORES:
                partes.append(lw)
            elif i and lw in ARTICULOS and prev in ("de", "del"):
                partes.append(lw)
            else:
                c = lw[:1].upper() + lw[1:]
                partes.append(ACENTOS.get(deacc(lw), c) if deacc(lw) in ACENTOS else c)
        out.append("-".join(partes))
    return " ".join(out)


def persona(s):
    """Nombres de personas: si vienen en mayúsculas se pasan a tipo título con tildes."""
    s = limpio(s)
    if not s or s.lower() in ("privada", "no aplica", "sin asignar", "pendiente", "n/a", "na", "0"):
        return ""
    return bonito(s) if s.isupper() else s


def frase(s):
    """«Ejecucion De Programas Deportivos» -> «Ejecución de programas deportivos»."""
    palabras = [MT_ACENTOS.get(deacc(w).lower(), w.lower()) for w in limpio(s).split(" ") if w]
    t = " ".join(palabras)
    return t[:1].upper() + t[1:]


def personas_unicas(df, columnas):
    """Etiqueta de persona para cada fila: dos filas son la misma persona si comparten cualquiera de las
    columnas (per_id o documento). Así un estudiante sin documento en la base no se pierde ni se repite."""
    padre = list(range(len(df)))

    def raiz(i):
        while padre[i] != i:
            padre[i] = padre[padre[i]]
            i = padre[i]
        return i

    for c in columnas:
        visto = {}
        for i, v in enumerate(df[c].map(limpio).tolist()):
            if v:
                if v in visto:
                    padre[raiz(i)] = raiz(visto[v])
                else:
                    visto[v] = i
    return [raiz(i) for i in range(len(df))]


def corto(nombre_sede, principal):
    if principal:
        return "Sede principal"
    n = re.sub(r"^(secci[oó]n|sec\.?)\s+", "", nombre_sede, flags=re.I)
    return n[:1].upper() + n[1:]


# ── direcciones ──────────────────────────────────────────────────────
VIA = {"CARRERA": "KR", "CRA": "KR", "CR": "KR", "KR": "KR", "KRA": "KR", "CARR": "KR", "K": "KR",
       "CALLE": "CL", "CLL": "CL", "CL": "CL", "CALL": "CL",
       "DIAGONAL": "DG", "DG": "DG", "DIAG": "DG", "TRANSVERSAL": "TV", "TV": "TV", "TR": "TV",
       "TRANSV": "TV", "TRV": "TV", "CIRCULAR": "CQ", "CQ": "CQ", "CIR": "CQ", "CIRC": "CQ",
       "AVENIDA": "AV", "AV": "AV", "AVE": "AV"}
VIA_TXT = {"KR": "Carrera", "CL": "Calle", "DG": "Diagonal", "TV": "Transversal", "CQ": "Circular", "AV": "Avenida"}
PALABRAS = {"VDA": "Vereda", "VEREDA": "Vereda", "CORREG": "Corregimiento", "CORREGIMIENTO": "Corregimiento",
            "CORR": "Corregimiento", "SECT": "Sector", "SEC": "Sector", "KM": "Km", "KILOMETRO": "Km",
            "VIA": "Vía", "SN": "San", "STA": "Santa", "STO": "Santo", "ARVI": "Arví", "FRIAS": "Frías",
            "TRAVESIAS": "Travesías", "CORAZON": "Corazón", "BELEN": "Belén", "MEDELLIN": "Medellín",
            "JOSE": "José", "MARIA": "María", "SEBASTIAN": "Sebastián", "CRISTOBAL": "Cristóbal",
            "AREA": "Área", "ALTAVISTA": "Altavista"}
ARREGLOS = [(r"^C\s+S\s+ANTONIO", "CORREG SAN ANTONIO"), (r"^C\s+SANTONIO", "CORREG SAN ANTONIO"),
            (r"^C\s+SANTA\s+ELENA", "CORREG SANTA ELENA"), (r"ELENAVDA", "ELENA VDA"),
            (r"VOLCA\s+A\b", "VOLCANA"), (r"ALTA\s+VISTA", "ALTAVISTA")]
CORTE_DIR = {"INT", "IN", "INTERIOR", "LOCAL", "APTO", "BLOQUE", "DIRECCION", "SECUNDARIA", "Y", "SEDE", "PRINCIPAL"}


def _tokens(s):
    s = re.sub(r"\bN\s*[°º]|[°º]|\bN[O0]\.?(?=\s*\d)|\bNRO\.?|\bNO(?=\s+\d)|\bN(?=\s+\d)", " ", s, flags=re.I)
    s = re.sub(r"[#\-.,;/()]", " ", s)
    s = re.sub(r"(\d)([A-Za-z])", r"\1 \2", s)
    s = re.sub(r"([A-Za-z])(\d)", r"\1 \2", s)
    s = re.sub(r"\b([A-Za-z]{1,2})(SUR|ESTE)\b", r"\1 \2", s, flags=re.I)
    return s.split()


def _arreglar(s):
    s = re.split(r"-?\s*DIRECCI[OÓ]N SECUNDARIA", s, flags=re.I)[0]
    for a, b in ARREGLOS:
        s = re.sub(a, b, s, flags=re.I)
    return s


def _titulo(palabras):
    out = []
    for i, w in enumerate(palabras):
        u = deacc(w).upper()
        if u in PALABRAS:
            v = PALABRAS[u]
            if v == "Vereda" and out and not out[-1].endswith(","):
                out[-1] += ","
            out.append(v)
            continue
        lw = w.lower()
        out.append(lw if (i and lw in CONECTORES) else lw[:1].upper() + lw[1:])
    return " ".join(out)


def legible(raw):
    """«CR 70 49 70» -> «Carrera 70 # 49-70»; «VDA EL MANZANILLO» -> «Vereda El Manzanillo»."""
    s = limpio(raw)
    if not s:
        return ""
    s = _arreglar(s)
    t = _tokens(s)
    if t and deacc(t[0]).upper() == "IND":
        t = t[1:]
    if not t or deacc(t[0]).upper() not in VIA or len(t) < 3 or not t[1].isdigit():
        return _titulo(re.sub(r"[\-,;()]", " ", s).split())
    via = VIA_TXT[VIA[deacc(t[0]).upper()]]

    def grupo(i):
        if i >= len(t) or not t[i].isdigit():
            return "", i
        g, i, letras = t[i], i + 1, ""
        while i < len(t) and re.fullmatch(r"[A-Za-z]{1,2}", t[i]) and t[i].upper() != "Y" and len(letras) < 2:
            letras += t[i].upper()
            i += 1
        g += letras
        while i < len(t) and t[i].upper() in ("BIS", "SUR", "ESTE"):
            g += " " + t[i].capitalize()
            i += 1
        return g, i

    n1, i = grupo(1)
    n2, i = grupo(i)
    placa = ""
    if i < len(t) and t[i].isdigit():
        placa, i = t[i], i + 1
        while i < len(t) and t[i].upper() in ("SUR", "ESTE"):
            placa += " " + t[i].capitalize()
            i += 1
    resto = t[i:]
    txt = f"{via} {n1}" + (f" # {n2}" + (f"-{placa}" if placa else "") if n2 else "")
    while resto and resto[0].isdigit():                       # «68-20-120»: placa con rango
        txt += "-" + resto.pop(0)
    if resto:
        if deacc(resto[0]).upper() in ("INT", "IN", "INTERIOR"):
            txt += " Int. " + " ".join(resto[1:])
        else:
            txt += ", " + _titulo(resto)
    return re.sub(r"\s+", " ", txt).strip()


def clave_dir(raw):
    """Llave para saber si dos direcciones son la misma aunque cambie el formato."""
    s = _arreglar(limpio(raw))
    out = []
    for w in _tokens(s):
        u = deacc(w).upper()
        if u in CORTE_DIR:
            break
        if u in ("IND", "NO", "NRO", "N"):
            continue
        if u.isdigit():
            u = str(int(u))
        u = {"SN": "SAN", "STA": "SANTA"}.get(u, u)
        u = VIA.get(u, {"VEREDA": "VDA", "CORREGIMIENTO": "CORREG"}.get(u, u))
        if out and re.fullmatch(r"[A-Z]", u) and re.fullmatch(r"[A-Z]{1,2}", out[-1]) and len(out) > 1 and out[-2].isdigit():
            out[-1] += u                                       # 86 B B -> 86 BB
            continue
        out.append(u)
    keep = [w for w in out if w in VIA.values() or w.isdigit() or re.fullmatch(r"[A-Z]{1,3}", w)]
    return " ".join(w for w in keep if w not in ("DE", "LA", "EL", "LOS", "LAS", "DEL"))


def hav(a, b, c, d):
    R = 6371000.0
    x, y = math.radians(c - a), math.radians(d - b)
    q = math.sin(x / 2) ** 2 + math.cos(math.radians(a)) * math.cos(math.radians(c)) * math.sin(y / 2) ** 2
    return 2 * R * math.atan2(math.sqrt(q), math.sqrt(1 - q))


def coord(v):
    try:
        f = float(str(v).replace(",", "."))
        return f if not math.isnan(f) and f != 0 else None
    except (TypeError, ValueError):
        return None


# ── lectura de fuentes ───────────────────────────────────────────────
def buscar_fuentes(args):
    rutas = {}
    carpeta = Path(args.bases).expanduser() if args.bases else None
    if carpeta and not carpeta.is_dir():
        sys.exit(f"No encuentro la carpeta de bases: {carpeta}")
    archivos = [p for p in carpeta.iterdir() if p.is_file() and not p.name.startswith(("~$", "."))
                and p.suffix.lower() in (".xlsx", ".xlsm", ".xls")] if carpeta else []
    for rol, pat in FUENTES.items():
        manual = getattr(args, rol)
        if manual:
            rutas[rol] = Path(manual).expanduser()
            continue
        cand = [p for p in archivos if re.search(pat, p.stem, flags=re.I)]
        if len(cand) > 1:
            cand.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            print(f"  ! {rol}: hay {len(cand)} archivos; uso el más reciente: {cand[0].name}")
        if cand:
            rutas[rol] = cand[0]
    faltan = [r for r in FUENTES if r not in rutas]
    if faltan:
        sys.exit("Faltan bases: " + ", ".join(faltan) + ". Indícalas con --bases o con --" + " / --".join(faltan))
    for rol, p in rutas.items():
        if not p.exists():
            sys.exit(f"No existe el archivo de {rol}: {p}")
    return rutas


def col(df, *nombres, requerido=True, fuente=""):
    m = {norm(c): c for c in df.columns}
    for n in nombres:
        if norm(n) in m:
            return m[norm(n)]
    if requerido:
        sys.exit(f"{fuente}: falta la columna «{nombres[0]}». Columnas: {', '.join(map(str, df.columns))}")
    return None


def leer_spreadsheetml(path):
    """Excel 2003 en XML (así exporta GeoMedellín la capa de sedes como .xls)."""
    ns = "{urn:schemas-microsoft-com:office:spreadsheet}"
    filas = []
    for _, el in ET.iterparse(path, events=("end",)):
        if el.tag == ns + "Row":
            vals = []
            for c in el.findall(ns + "Cell"):
                idx = c.get(ns + "Index")
                if idx:
                    vals += [None] * (int(idx) - 1 - len(vals))
                d = c.find(ns + "Data")
                vals.append(d.text if d is not None else None)
            filas.append(vals)
            el.clear()
    cab = [str(c).strip() for c in filas[0]]
    cuerpo = [(r + [None] * len(cab))[:len(cab)] for r in filas[1:]]
    return pd.DataFrame(cuerpo, columns=cab, dtype=str)


def leer_tabla(path, hoja=None, cabecera_con=None, usecols=None):
    """Lee una hoja como texto. Si se da `cabecera_con`, busca la fila de encabezados que la contiene."""
    with open(path, "rb") as fh:
        if fh.read(64).lstrip().startswith(b"<?xml"):
            return leer_spreadsheetml(path)
    try:
        xl = pd.ExcelFile(path)
    except ImportError:
        sys.exit(f"{Path(path).name}: para leer este .xls instala xlrd (pip install xlrd) o guárdalo como .xlsx")
    if hoja is None or hoja not in xl.sheet_names:
        if hoja is not None:
            alt = [h for h in xl.sheet_names if norm(h) == norm(hoja)]
            hoja = alt[0] if alt else xl.sheet_names[0]
        else:
            hoja = xl.sheet_names[0]
    h = 0
    if cabecera_con:
        crudo = xl.parse(hoja, header=None, nrows=15, dtype=str)
        for i in range(len(crudo)):
            if any(norm(v) == norm(cabecera_con) for v in crudo.iloc[i].tolist()):
                h = i
                break
    df = xl.parse(hoja, header=h, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    if usecols:
        keep = [c for c in df.columns if norm(c) in {norm(u) for u in usecols}]
        df = df[keep]
    return df


def cargar_html():
    lineas = HTML.read_text(encoding="utf-8").split("\n")

    def var(nombre):
        ln = next((l for l in lineas if l.startswith(f"var {nombre}=")), None)
        return json.loads(ln[len(f"var {nombre}="):].rstrip().rstrip(";")) if ln else None

    data = var("DATA")
    if data is None:
        sys.exit("index.html no tiene la línea `var DATA=`")
    return lineas, data + (var("MF_EXTRA") or []), var("SINEB") or {}


def escribir_ubic(lineas, ubic, meta):
    lineas = [l for l in lineas if not l.startswith(("var UBIC=", "var UBIC_META="))]
    i = next(n for n, l in enumerate(lineas) if l.startswith("var DATA="))
    j = next(n for n in range(i, len(lineas)) if lineas[n].strip() == "</script>")
    lineas[j:j] = ["var UBIC=" + json.dumps(ubic, ensure_ascii=False, separators=(",", ":")) + ";",
                   "var UBIC_META=" + json.dumps(meta, ensure_ascii=False) + ";"]
    HTML.write_text("\n".join(lineas), encoding="utf-8")


def fecha_larga(d):
    return f"{d.day} de {MESES[d.month - 1]} de {d.year}"


def fechas(serie):
    """Fechas de Excel leídas como texto: «2026-05-06 00:00:00», «06/05/2026» o número de serie."""
    s = serie.fillna("").astype(str).str.strip()
    num = pd.to_numeric(s.where(s.str.fullmatch(r"\d{5}(\.\d+)?")), errors="coerce")
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{2}-\d{2}")).str[:10], errors="coerce", format="%Y-%m-%d")
    dmy = pd.to_datetime(s.where(s.str.match(r"^\d{1,2}/\d{1,2}/\d{4}")), errors="coerce", dayfirst=True)
    ser = pd.to_datetime("1899-12-30") + pd.to_timedelta(num, unit="D")
    return iso.fillna(dmy).fillna(ser)


# ── 1. ubicaciones ───────────────────────────────────────────────────
def ubicaciones(ies, sineb, capa, due):
    c_cod, c_cons = col(capa, "codigo_dan", fuente="sedes"), col(capa, "cons_sede", fuente="sedes")
    c_ie = col(capa, "dane_sede", fuente="sedes")
    c_dir, c_bar = col(capa, "direccion", fuente="sedes"), col(capa, "nombre_bar", fuente="sedes")
    c_lat, c_lon = col(capa, "latitud", fuente="sedes"), col(capa, "longitud", fuente="sedes")
    c_nom = col(capa, "sede_educa", fuente="sedes")
    capa = capa.assign(_cod=capa[c_cod].map(dane), _cons=capa[c_cons].map(dane), _ie=capa[c_ie].map(dane))
    por_cod = capa.drop_duplicates("_cod").set_index("_cod")
    por_cons = capa.drop_duplicates("_cons").set_index("_cons")

    d_cod, d_cons = col(due, "DANE", fuente="due"), col(due, "CONSECUTIVO DANE", fuente="due")
    d_dir, d_lat, d_lon = col(due, "DIRECCION SEDE", fuente="due"), col(due, "Latitud", fuente="due"), col(due, "Longitud", fuente="due")
    d_bar = col(due, "Barrio2", "BARRIO", fuente="due")
    d_pre = col(due, "Precision Geocoding", requerido=False)
    due = due.assign(_cod=due[d_cod].map(dane), _cons=due[d_cons].map(dane))
    due_cod = due.drop_duplicates("_cod").set_index("_cod")
    due_cons = due.drop_duplicates("_cons").set_index("_cons")

    def fuente_de(fila_capa, fila_due):
        if fila_capa is not None and coord(fila_capa[c_lat]) and coord(fila_capa[c_lon]):
            return ("Capa de sedes educativas (DUE 2024)", coord(fila_capa[c_lat]), coord(fila_capa[c_lon]),
                    limpio(fila_capa[c_dir]), limpio(fila_capa[c_bar]))
        if fila_due is not None and coord(fila_due[d_lat]) and coord(fila_due[d_lon]):
            return ("DUE geocodificado", coord(fila_due[d_lat]), coord(fila_due[d_lon]),
                    limpio(fila_due[d_dir]), limpio(fila_due[d_bar]))
        return None

    ubic, f_ie, f_sede = {"ie": {}, "sede": {}}, [], []
    for ie in ies:
        d14 = ie["dane"]
        fc = por_cons.loc[d14] if d14 in por_cons.index else None
        fd = due_cons.loc[d14] if d14 in due_cons.index else None
        src = fuente_de(fc, fd)
        lat0, lon0 = coord(ie.get("lat")), coord(ie.get("lon"))
        fila = {"DANE": d14, "Institución": ie["nombre"], "Comuna": ie.get("comuna", ""),
                "Dirección en el buscador": ie.get("dir", ""), "Barrio en el buscador": ie.get("barrio", ""),
                "Latitud buscador": lat0, "Longitud buscador": lon0,
                "Precisión geocodificación DUE": limpio(fd[d_pre]) if (fd is not None and d_pre) else ""}
        if not src:
            f_ie.append({**fila, "Fuente": "Sin fuente", "Estado": "Sin dato: se conserva"})
            continue
        fuente, lat, lon, sdir, sbar = src
        misma = bool(ie.get("dir")) and clave_dir(ie.get("dir")) == clave_dir(sdir)
        nueva_dir = ie.get("dir") if misma else (legible(sdir) or ie.get("dir", ""))
        nuevo_bar = sbar or ie.get("barrio", "")
        dist = round(hav(lat0, lon0, lat, lon)) if (lat0 and lon0) else None
        rec = {"lat": round(lat, 7), "lon": round(lon, 7)}
        if nueva_dir != ie.get("dir"):
            rec["dir"] = nueva_dir
        if nuevo_bar and norm(nuevo_bar) != norm(ie.get("barrio")):
            rec["b"] = nuevo_bar
        ubic["ie"][d14] = rec
        estado = ("Sin coordenadas en el buscador" if dist is None else
                  "Bien ubicada" if dist <= UMBRAL_OK else "Revisar" if dist <= UMBRAL_MAL else "Mal ubicada")
        f_ie.append({**fila, "Fuente": fuente, "Dirección en la fuente": sdir, "Dirección que queda": nueva_dir,
                     "¿Cambia la dirección?": "No" if misma else "Sí", "Barrio que queda": nuevo_bar,
                     "¿Cambia el barrio?": "Sí" if "b" in rec else "No",
                     "Latitud nueva": rec["lat"], "Longitud nueva": rec["lon"], "Distancia (m)": dist, "Estado": estado})

    sede_ie = {}
    for d14, s in sineb.items():
        for x in s.get("sedes", []):
            c = dane(x.get("c"))
            sede_ie[c] = d14
            fc = por_cod.loc[c] if c in por_cod.index else None
            fd = due_cod.loc[c] if c in due_cod.index else None
            src = fuente_de(fc, fd)
            fila = {"Código sede": c, "Sede": x.get("n", ""), "Institución (DANE)": d14,
                    "Dirección SINEB": x.get("dir", "")}
            if not src:
                f_sede.append({**fila, "Fuente": "Sin fuente"})
                continue
            fuente, lat, lon, sdir, sbar = src
            nueva = legible(sdir) or legible(x.get("dir", ""))
            ubic["sede"][c] = {"lat": round(lat, 7), "lon": round(lon, 7), "dir": nueva, "b": sbar}
            f_sede.append({**fila, "Fuente": fuente, "Dirección en la fuente": sdir, "Dirección que queda": nueva,
                           "¿Es la misma dirección de SINEB?": "Sí" if clave_dir(x.get("dir")) == clave_dir(sdir) else "No",
                           "Barrio": sbar, "Latitud": round(lat, 7), "Longitud": round(lon, 7)})

    # Pertenencia: qué dice la capa 2024 frente a SINEB 2026
    ies12 = {ie["dane"][:12] for ie in ies}
    f_per = []
    for c, d14 in sede_ie.items():
        if c in por_cod.index and por_cod.loc[c, "_ie"] != d14[:12]:
            f_per.append({"Código sede": c, "Sede": limpio(por_cod.loc[c, c_nom]), "Caso": "La capa 2024 la asigna a otra institución",
                          "Institución según SINEB 2026": d14, "Institución según la capa 2024": por_cod.loc[c, "_ie"]})
        if c not in por_cod.index:
            f_per.append({"Código sede": c, "Sede": "", "Caso": "Sede de SINEB que no está en la capa 2024",
                          "Institución según SINEB 2026": d14, "Institución según la capa 2024": ""})
    for c, r in por_cod.iterrows():
        if r["_ie"] in ies12 and c not in sede_ie:
            f_per.append({"Código sede": c, "Sede": limpio(r[c_nom]), "Caso": "Sede de la capa 2024 que SINEB 2026 no lista",
                          "Institución según SINEB 2026": "", "Institución según la capa 2024": r["_ie"]})
    return ubic, f_ie, f_sede, f_per


# ── 2. indicadores ───────────────────────────────────────────────────
def indice_nombres(ies, sineb, mat, due):
    """nombre normalizado -> DANE institución (12). Usa los nombres del buscador, de la matrícula, del DUE y de las sedes."""
    idx, conflicto = {}, set()

    def add(nombre, d12, debil=False):
        k = norm_ie(nombre)
        if not k or not d12:
            return
        if k in idx and idx[k] != d12:
            if not debil:
                conflicto.add(k)
            return
        idx.setdefault(k, d12)

    for ie in ies:
        add(ie["nombre"], ie["dane"][:12])
    for n, d in zip(mat["_nom"], mat["_d12"]):
        add(n, d)
    for n, d, t in zip(due["_nom"], due["_d12"], due["_tipo"]):
        if t == "PRINCIPAL":
            add(n, d)
    for d14, s in sineb.items():
        for x in s.get("sedes", []):
            add(x.get("n"), d14[:12], debil=True)
    for k in conflicto:
        idx.pop(k, None)
    return idx, conflicto


def indicadores(ies, sineb, ubic, src, due, corte, regla):
    rep = {}
    # Matrícula
    mat = leer_tabla(src["matricula"], cabecera_con="DANE establecimiento")
    m_d, m_t = col(mat, "DANE establecimiento", fuente="matrícula"), col(mat, "Matrícula oficial total", fuente="matrícula")
    m_n = col(mat, "Institución educativa", fuente="matrícula")
    mat = mat.assign(_d12=mat[m_d].map(dane), _nom=mat[m_n].map(limpio))
    mat = mat[mat["_d12"].str.len() == 12]
    mat_tot = {d: int(float(v)) for d, v in zip(mat["_d12"], mat[m_t]) if limpio(v)}

    # DUE: equipo de cada institución (fila de la sede principal)
    due = due.assign(_cons=due[col(due, "CONSECUTIVO DANE", fuente="due")].map(dane),
                     _d12=due[col(due, "DANE ESTABLECIMIENTO", fuente="due")].map(dane),
                     _nom=due[col(due, "NOMBRE ESTABLECIMIENTO", fuente="due")].map(limpio),
                     _tipo=due[col(due, "TIPO DE SEDE", fuente="due")].map(lambda v: limpio(v).upper()))
    c_rec, c_gua, c_apo = col(due, "RECTOR", fuente="due"), col(due, "Guardián", "Guardian", fuente="due"), col(due, "Apoyo transversal", fuente="due")
    equipo = {}
    for _, r in due[due["_tipo"] == "PRINCIPAL"].iterrows():
        equipo.setdefault(r["_d12"], {k: v for k, v in (("rec", persona(r[c_rec])), ("gua", persona(r[c_gua])), ("apo", persona(r[c_apo]))) if v})

    idx, conflicto = indice_nombres(ies, sineb, mat, due)
    rep["Nombres ambiguos"] = pd.DataFrame({"Nombre normalizado": sorted(conflicto)})

    # Mesas de permanencia
    me = leer_tabla(src["mesas"])
    me_n, me_f = col(me, "NOMBRE SEDE", "Institución", fuente="mesas"), col(me, "Fecha", fuente="mesas")
    me_g = col(me, "Guardián", "Guardian", requerido=False)
    me_c = col(me, "¿Cuántos estudiantes se caracterizaron en la mesa?", requerido=False)
    me = me[me[me_n].map(limpio) != ""].copy()
    me["_d12"] = me[me_n].map(lambda n: idx.get(norm_ie(n)))
    me["_f"] = fechas(me[me_f])
    valida = me["_f"].notna() & (me["_f"] <= pd.Timestamp(corte))
    cols_pub = [c for c in (me_n, me_f, me_g, me_c) if c]          # nunca la columna de nombres de estudiantes
    fuera = me[~valida][cols_pub].assign(Motivo=me.loc[~valida, "_f"].map(lambda f: "Fecha posterior al corte" if pd.notna(f) else "Fecha no válida"))
    rep["Mesas fuera de corte"] = fuera
    me_ok = me[valida]
    rep["Mesas sin cruce"] = (me_ok[me_ok["_d12"].isna()].groupby(me_n).size().rename("Filas").reset_index())
    dup_cols = [c for c in me.columns if c not in ("_d12", "_f") and not norm(c).startswith("adjuntar")]
    dups = me_ok[me_ok.duplicated(subset=dup_cols, keep=False)]
    rep["Mesas repetidas"] = (dups.groupby([me_n, me_f] + ([me_g] if me_g else []), dropna=False).size()
                              .rename("Filas iguales (salvo el acta)").reset_index())
    mesas = me_ok.dropna(subset=["_d12"]).groupby("_d12").size().to_dict()

    # Ausentismo
    au = leer_tabla(src["ausentismo"], hoja="Gestión",
                    usecols=["DANE institucion reportada", "DANE institucion matricula", "DANE_IE_MATRICULA", "DANE_SEDE",
                             "ESTADO DEL CASO", "FECHA DE REPORTE", "CICLO_ORIGEN", "ID_CASO"])
    a_rep = col(au, "DANE institucion reportada", fuente="ausentismo")
    a_mat = col(au, "DANE institucion matricula", "DANE_IE_MATRICULA", fuente="ausentismo")
    a_mat2 = col(au, "DANE_IE_MATRICULA", requerido=False)
    a_sede, a_est = col(au, "DANE_SEDE", fuente="ausentismo"), col(au, "ESTADO DEL CASO", fuente="ausentismo")
    a_fec, a_cic = col(au, "FECHA DE REPORTE", requerido=False), col(au, "CICLO_ORIGEN", requerido=False)
    a_id = col(au, "ID_CASO", requerido=False)
    au = au.copy()
    if a_id:
        au = au.drop_duplicates(a_id)
    ie_m = au[a_mat].map(dane)
    if a_mat2:
        ie_m = ie_m.where(ie_m != "", au[a_mat2].map(dane))
    au["_ie"] = au[a_rep].map(dane) if regla == "reportada" else ie_m
    au["_sede"] = au[a_sede].map(dane)
    au["_act"] = au[a_est].map(lambda v: norm(v) == "reintegrado")
    if a_fec:
        f = fechas(au[a_fec])
        rep_fuera = int((f > pd.Timestamp(corte)).sum())
        au = au[~(f > pd.Timestamp(corte))]
    else:
        rep_fuera = 0
    ciclo = ""
    if a_cic and au[a_cic].notna().any():
        c = limpio(au[a_cic].mode().iloc[0])
        ciclo = f"{c[:2]}/{c[2:4]}/{c[4:]}" if re.fullmatch(r"\d{8}", c) else c

    # Retirados con matrícula gestionada
    rt = leer_tabla(src["retirados"], usecols=["doc", "per_id", "dane", "codigo_dane_sede", "estado_del_cupo", "Estado SIMAT", "IE SIMAT"])
    r_doc, r_sede = col(rt, "doc", fuente="retirados"), col(rt, "codigo_dane_sede", fuente="retirados")
    r_per = col(rt, "per_id", requerido=False)
    r_cupo, r_est, r_ie = col(rt, "estado_del_cupo", fuente="retirados"), col(rt, "Estado SIMAT", fuente="retirados"), col(rt, "IE SIMAT", fuente="retirados")
    rt = rt[rt[r_est].map(lambda v: limpio(v).upper()) == "MATRICULADO"].copy()
    rt["_ie"] = rt[r_ie].map(lambda n: idx.get(norm_ie(n)))
    rep["Retirados sin cruce"] = (rt[rt["_ie"].isna()].groupby(r_ie, dropna=False).size().rename("Estudiantes (filas)")
                                  .reset_index().sort_values("Estudiantes (filas)", ascending=False))
    ies12 = {ie["dane"][:12] for ie in ies}
    ret_fuera = int((rt["_ie"].notna() & ~rt["_ie"].isin(ies12)).sum())   # privadas y otras que no están en el buscador
    rt = rt[rt["_ie"].isin(ies12)].reset_index(drop=True)
    rt["_p"] = personas_unicas(rt, [c for c in (r_per, r_doc) if c])     # mismo per_id o mismo documento
    rt = rt.drop_duplicates(["_ie", "_p"])
    rt["_sede"] = rt[r_sede].map(dane)
    rt["_cupo"] = rt[r_cupo].map(lambda v: {"matriculado": "ok", "datosinconsistentes": "inc"}.get(norm(v), "otro"))

    # Armado por institución
    tablero, filas = {}, []
    aus_g = {k: g for k, g in au.groupby("_ie")}
    rt_g = {k: g for k, g in rt.groupby("_ie")}
    for ie in sorted(ies, key=lambda r: norm(r["nombre"])):
        d14, d12 = ie["dane"], ie["dane"][:12]
        sedes = [dict(x, c=dane(x.get("c"))) for x in (sineb.get(d14, {}).get("sedes") or [])]
        if not sedes:
            sedes = [{"c": d12, "n": ie["nombre"]}]
        sedes.sort(key=lambda x: (x["c"] != d12, x["c"]))
        codigos = {x["c"] for x in sedes}
        u_ie = ubic["ie"].get(d14, {})
        sd = []
        for k, x in enumerate(sedes):
            u = ubic["sede"].get(x["c"], {})
            principal = k == 0
            lat = u.get("lat") or ((u_ie.get("lat") or coord(ie.get("lat"))) if principal else None)
            lon = u.get("lon") or ((u_ie.get("lon") or coord(ie.get("lon"))) if principal else None)
            dir_ = u.get("dir") or ((u_ie.get("dir") or ie.get("dir")) if principal else legible(x.get("dir")))
            bar = u.get("b") or ((u_ie.get("b") or ie.get("barrio")) if principal else "")
            sd.append({"c": x["c"], "n": corto(bonito(x.get("n", "")), principal), "full": bonito(x.get("n", "")),
                       "dir": dir_ or "", "b": bar or "", "lat": lat, "lon": lon, "a": [0, 0], "r": 0})
        pos = {s["c"]: i for i, s in enumerate(sd)}
        otr = {"a": [0, 0], "r": 0}
        g = aus_g.get(d12)
        if g is not None:
            for sede, act in zip(g["_sede"], g["_act"]):
                if sede in codigos:
                    destino = sd[pos[sede]]["a"]
                elif regla == "reportada":
                    destino = otr["a"]
                else:
                    destino = sd[0]["a"]              # como el ejemplo: otras sedes se cuentan en la principal
                    otr.setdefault("a_princ", 0)
                    otr["a_princ"] += 1
                destino[0] += 1
                destino[1] += int(act)
        ret = [0, 0, 0, 0]
        g = rt_g.get(d12)
        if g is not None:
            for sede, cupo in zip(g["_sede"], g["_cupo"]):
                ret[0] += 1
                ret[{"ok": 1, "inc": 2}.get(cupo, 3)] += 1
                if sede in codigos:
                    sd[pos[sede]]["r"] += 1
                else:
                    otr["r"] += 1
        aus_t = [sum(s["a"][0] for s in sd) + otr["a"][0], sum(s["a"][1] for s in sd) + otr["a"][1]]
        rec = {"n": bonito(ie["nombre"]), "com": ie.get("comuna", ""), "nuc": ie.get("nucleo", ""),
               "mat": mat_tot.get(d12), "mes": int(mesas.get(d12, 0)), "eq": equipo.get(d12, {}),
               "mt": [frase(m) for m in (ie.get("prg_mt") or [])], "pae": bool(ie.get("pae")), "tra": bool(ie.get("trans")),
               "sd": sd, "aus": aus_t, "ret": ret}
        o = {k: v for k, v in (("a", otr["a"]), ("r", otr["r"])) if (v[0] if isinstance(v, list) else v)}
        if o:
            rec["otr"] = o
        tablero[d14] = rec
        filas.append({"DANE": d14, "Institución": rec["n"], "Comuna": rec["com"], "Núcleo": rec["nuc"],
                      "Matrícula oficial": rec["mat"], "Mesas de permanencia": rec["mes"],
                      "Ausentes": aus_t[0], "Acompañados y activos": aus_t[1], "En seguimiento": aus_t[0] - aus_t[1],
                      "% activos acompañados": round(aus_t[1] / aus_t[0] * 100, 1) if aus_t[0] else None,
                      "Ausentes en sedes de otra IE": otr.get("a_princ", 0) if regla != "reportada" else otr["a"][0],
                      "Retirados con matrícula gestionada": ret[0], "Con cupo matriculado": ret[1],
                      "Con datos inconsistentes": ret[2], "Otros estados de la gestión": ret[3],
                      "Retirados desde sedes propias": ret[0] - otr["r"], "Venían de otras instituciones": otr["r"],
                      "Sedes": len(sd), "Sedes sin coordenadas": sum(1 for s in sd if not s["lat"]),
                      "Rector": rec["eq"].get("rec", ""), "Guardián de permanencia": rec["eq"].get("gua", ""),
                      "Apoyo transversal": rec["eq"].get("apo", "")})

    rep["Ausentismo fuera"] = (au[~au["_ie"].isin(ies12)].groupby("_ie", dropna=False).size().rename("Casos").reset_index()
                               .rename(columns={"_ie": "DANE institución (vacío = sin dato)"}))
    mat_n = re.search(r"(\d{8})", src["matricula"].stem)
    meta_f = {
        "ausentismo": "Reporte de ausentismo para informes 2026" + (f" (ciclo {ciclo})" if ciclo else ""),
        "retirados": "Base completa cruzada de retirados con SIMAT",
        "matricula": "Matrícula oficial por institución" + (f" (corte {mat_n.group(1)[6:]}/{mat_n.group(1)[4:6]}/{mat_n.group(1)[:4]})" if mat_n else ""),
        "mesas": "Mesas de permanencia escolar (registros hasta el corte)",
        "due": "Directorio Único de Establecimientos (DUE) y directorio de núcleos",
        "sedes": "Capa de sedes educativas del DUE (vigencia 2024) para la ubicación de las sedes",
    }
    resumen = {"aus_casos": len(au), "aus_fuera_corte": rep_fuera, "mesas_validas": int(len(me_ok)),
               "mesas_sin_cruce": int(me_ok["_d12"].isna().sum()), "mesas_fuera": int(len(fuera)),
               "ret_ok": int(len(rt)), "ret_fuera": ret_fuera,
               "ret_sin_cruce": int(rep["Retirados sin cruce"]["Estudiantes (filas)"].sum()) if len(rep["Retirados sin cruce"]) else 0}
    return tablero, pd.DataFrame(filas), rep, meta_f, resumen


# ── salida ───────────────────────────────────────────────────────────
def write_xlsx(path, hojas):
    cab = PatternFill("solid", fgColor="102341")
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        for nombre, df in hojas.items():
            df = df if len(df.columns) else pd.DataFrame({"(sin registros)": []})
            df.to_excel(w, sheet_name=nombre[:31], index=False)
            ws = w.sheets[nombre[:31]]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = cab
                c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.freeze_panes = "A2"
            if len(df):
                ws.auto_filter.ref = ws.dimensions
            for i, cname in enumerate(df.columns, 1):
                ancho = max([len(str(cname))] + [len(str(v)) for v in df[cname].head(300)]) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(max(ancho, 10), 60)


def main():
    ap = argparse.ArgumentParser(description="Actualiza el tablero de permanencia y las ubicaciones del Buscador IE.")
    ap.add_argument("--bases", help="carpeta con las bases (fuera del repositorio)")
    for rol in FUENTES:
        ap.add_argument(f"--{rol}", help=f"ruta del archivo de {rol} (opcional si se da --bases)")
    ap.add_argument("--corte", default="2026-11-01", help="fecha de corte AAAA-MM-DD (por defecto 2026-11-01)")
    ap.add_argument("--regla-ausentes", choices=["matricula", "reportada"], default="matricula",
                    help="institución a la que se asigna cada ausente (por defecto: la de matrícula, como el ejemplo)")
    ap.add_argument("--solo-auditoria", action="store_true", help="solo genera el Excel de auditoría; no toca index.html ni el tablero")
    args = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")          # consolas de Windows sin UTF-8
    try:
        corte = date.fromisoformat(args.corte)
    except ValueError:
        sys.exit("--corte debe tener el formato AAAA-MM-DD")

    print("Bases:")
    src = buscar_fuentes(args)
    for rol, p in src.items():
        print(f"  {rol:<11} {p.name}")
    for p in src.values():
        try:
            p.resolve().relative_to(ROOT)
            print(f"  ! {p.name} está dentro del repositorio: tiene datos personales, no lo subas a GitHub.")
        except ValueError:
            pass

    lineas, ies, sineb = cargar_html()
    capa = leer_tabla(src["sedes"])
    due = leer_tabla(src["due"], hoja="DUE")
    ubic, f_ie, f_sede, f_per = ubicaciones(ies, sineb, capa, due)
    aud = pd.DataFrame(f_ie)
    est = aud["Estado"].value_counts()

    def si(columna):
        return int((aud[columna] == "Sí").sum()) if columna in aud else 0
    resumen_aud = pd.DataFrame([
        {"Indicador": "Instituciones del buscador", "Valor": len(ies)},
        {"Indicador": "Sede principal encontrada en la capa de sedes", "Valor": int((aud["Fuente"] == "Capa de sedes educativas (DUE 2024)").sum())},
        {"Indicador": "Sede principal con ubicación del DUE geocodificado", "Valor": int((aud["Fuente"] == "DUE geocodificado").sum())},
        {"Indicador": f"Bien ubicadas (≤ {UMBRAL_OK} m)", "Valor": int(est.get("Bien ubicada", 0))},
        {"Indicador": f"Revisar ({UMBRAL_OK}–{UMBRAL_MAL} m)", "Valor": int(est.get("Revisar", 0))},
        {"Indicador": f"Mal ubicadas (> {UMBRAL_MAL} m): se corrigen", "Valor": int(est.get("Mal ubicada", 0))},
        {"Indicador": "Direcciones de sede principal que cambian", "Valor": si("¿Cambia la dirección?")},
        {"Indicador": "Barrios que cambian", "Valor": si("¿Cambia el barrio?")},
        {"Indicador": "Sedes SINEB con ubicación", "Valor": len(ubic["sede"])},
        {"Indicador": "Sedes SINEB sin ubicación", "Valor": sum(1 for f in f_sede if f["Fuente"] == "Sin fuente")},
        {"Indicador": "Casos de pertenencia distinta entre capa 2024 y SINEB 2026", "Valor": len(f_per)},
    ])
    leeme = pd.DataFrame({"Auditoría de ubicaciones": [
        "Compara la ubicación de cada institución del buscador con la capa de sedes educativas del DUE (fuente correcta).",
        "Coordenadas: siempre las de la capa. Dirección: se conserva la del buscador si es la misma; si no, se reemplaza.",
        f"Estado: Bien ubicada ≤ {UMBRAL_OK} m · Revisar {UMBRAL_OK}–{UMBRAL_MAL} m · Mal ubicada > {UMBRAL_MAL} m.",
        "La pertenencia de las sedes a cada institución se toma de SINEB 2026 (la capa es vigencia 2024).",
        f"Generado: {date.today().isoformat()} con scripts/actualizar_tablero.py"]})
    write_xlsx(OUT_AUD, {"Léeme": leeme, "Resumen": resumen_aud,
                         "Sedes principales": aud.sort_values("Distancia (m)", ascending=False, na_position="first"),
                         "Sedes": pd.DataFrame(f_sede), "Pertenencia": pd.DataFrame(f_per)})
    print(f"Auditoría: {int(est.get('Mal ubicada', 0))} mal ubicadas, {int(est.get('Revisar', 0))} por revisar, "
          f"{si('¿Cambia la dirección?')} direcciones cambian -> {OUT_AUD.relative_to(ROOT)}")
    if args.solo_auditoria:
        return

    meta_u = {"fuente": "Capa de sedes educativas del DUE (vigencia 2024)", "generado": date.today().isoformat(),
              "instituciones": len(ubic["ie"]), "sedes": len(ubic["sede"])}
    escribir_ubic(lineas, ubic, meta_u)
    print(f"index.html: UBIC con {len(ubic['ie'])} instituciones y {len(ubic['sede'])} sedes")

    tablero, ind, rep, meta_f, res = indicadores(ies, sineb, ubic, src, due, corte, args.regla_ausentes)
    meta = {"v": 1, "corte": corte.isoformat(), "corte_txt": fecha_larga(corte), "generado": date.today().isoformat(),
            "regla_ausentes": args.regla_ausentes, "fuentes": meta_f}
    OUT_JS.write_text("/* Tablero de permanencia escolar. Generado por scripts/actualizar_tablero.py: no editar a mano.\n"
                      "   Solo contiene conteos por institución y sede; ningún dato de estudiantes. */\n"
                      "var TABLERO_META=" + json.dumps(meta, ensure_ascii=False) + ";\n"
                      "var TABLERO=" + json.dumps(tablero, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    print(f"datos/tablero.js: {len(tablero)} instituciones ({OUT_JS.stat().st_size / 1024:.0f} KB), "
          f"corte {meta['corte_txt']}, regla de ausentes: {args.regla_ausentes}")

    resumen = pd.DataFrame([
        {"Indicador": "Fecha de corte", "Valor": meta["corte_txt"]},
        {"Indicador": "Regla de ausentes", "Valor": "Institución de matrícula" if args.regla_ausentes == "matricula" else "Institución que reportó"},
        {"Indicador": "Casos de ausentismo usados", "Valor": res["aus_casos"]},
        {"Indicador": "Casos de ausentismo con fecha posterior al corte (excluidos)", "Valor": res["aus_fuera_corte"]},
        {"Indicador": "Mesas con fecha hasta el corte", "Valor": res["mesas_validas"]},
        {"Indicador": "Mesas excluidas (fecha posterior o no válida)", "Valor": res["mesas_fuera"]},
        {"Indicador": "Mesas sin cruce con una institución", "Valor": res["mesas_sin_cruce"]},
        {"Indicador": "Retirados matriculados en una institución del buscador (estudiantes únicos)", "Valor": res["ret_ok"]},
        {"Indicador": "Retirados matriculados en instituciones que no están en el buscador (filas)", "Valor": res["ret_fuera"]},
        {"Indicador": "Retirados matriculados cuya «IE SIMAT» no se pudo identificar (filas)", "Valor": res["ret_sin_cruce"]},
        {"Indicador": "Instituciones sin matrícula", "Valor": int(ind["Matrícula oficial"].isna().sum())},
        {"Indicador": "Instituciones sin rector en el DUE", "Valor": int((ind["Rector"] == "").sum())},
        {"Indicador": "Instituciones sin guardián en el DUE", "Valor": int((ind["Guardián de permanencia"] == "").sum())},
    ] + [{"Indicador": f"Fuente · {k}", "Valor": v} for k, v in meta_f.items()])
    write_xlsx(OUT_REP, {"Resumen": resumen, "Indicadores por IE": ind, **rep})
    print(f"Reporte de calidad -> {OUT_REP.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
