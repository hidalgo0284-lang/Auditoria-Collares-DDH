"""COLLAR·3D · motor de validación de collares de sondajes (mismo motor que el notebook de Colab).
Generado a partir de COLLAR3D_Auditoria_Collares_DDH.ipynb · celda 3."""
# %% [Celda 3] Motor COLLAR·3D (lectura CSV/Excel/PDF, cruces, validaciones, Excel, dashboard, informes)
import os, re, io, json, math
from collections import Counter
from datetime import datetime

import numpy as np
import pandas as pd

try:
    import pdfplumber
except Exception:
    pdfplumber = None
try:
    import fitz  # PyMuPDF
except Exception:
    try:
        import pymupdf as fitz
    except Exception:
        fitz = None
try:
    import pytesseract
    from PIL import Image
    HAS_OCR = True
except Exception:
    HAS_OCR = False
try:
    import cv2
except Exception:
    cv2 = None

from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

OUT_XLSX = "Auditoria_Collares_DDH.xlsx"
OUT_HTML = "COLLAR3D_Dashboard_Validacion.html"
OUT_LOG = "Log_Auditoria_Collares.txt"


def _now_lima():
    from datetime import timedelta, timezone
    return datetime.now(timezone.utc).replace(tzinfo=None) - timedelta(hours=5)


# ---------------------------------------------------------------- utilidades
def norm_id(x):
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return ""
    return re.sub(r"\s+", "", str(x)).upper()


def to_float(x):
    if x is None:
        return np.nan
    if isinstance(x, (int, float, np.number)):
        return float(x)
    s = str(x).strip().replace(" ", "")
    if not s:
        return np.nan
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    elif "," in s and "." in s:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return np.nan


def is_temp_file(path):
    return os.path.basename(path).startswith("~$")


class Logger:
    def __init__(self):
        self.lines = []

    def __call__(self, msg):
        line = f"[{_now_lima():%H:%M:%S}] {msg}"
        self.lines.append(line)
        try:
            print(line)
        except Exception:          # consola Windows (cp1252) sin ◆ ✓ ·: nunca debe detener la validación
            try:
                print(line.encode("ascii", "replace").decode("ascii"))
            except Exception:
                pass

    def save(self, path):
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(self.lines))


# ------------------------------------------------------- extracción de PDFs
ROW_RE = re.compile(
    r"([A-Z]{1,4}\d{4,6}-\d{1,3})\s+"
    r"(\d{5,6}(?:[.,]\d+)?)\s+"
    r"(\d{6,7}(?:[.,]\d+)?)\s+"
    r"(\d{3,4}(?:[.,]\d+)?)\s+"
    r"([A-Za-z]+\s?-?\d{0,2})\s+"
    r"(\d{1,2}\s?[A-Za-z])\b", re.IGNORECASE)
ID_RE = re.compile(r"\b([A-Z]{1,4}\d{4,6}-\d{1,3})\b", re.IGNORECASE)
EAST_RE = re.compile(r"(?<![\d.])(\d{6}[.,]\d+)")
NORTH_RE = re.compile(r"(?<![\d.])(\d{7}[.,]\d+)")
COTA_RE = re.compile(r"(?<![\d.])(\d{4}[.,]\d+)")
DATUM_RE = re.compile(r"(PSAD\s?-?56|WGS\s?-?84|SIRGAS\s?\d*|PSAD\s?-?69)", re.IGNORECASE)
ZONA_RE = re.compile(r"\b(1[7-9][SsNn])\b")
SONDAJE_RE = re.compile(r"Sondaje\s*[:\-]?\s*([A-Z]{1,4}\d{4,6}-\d{1,3})", re.IGNORECASE)


def _text_pdfplumber(path):
    with pdfplumber.open(path) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


def _text_fitz(path):
    with fitz.open(path) as doc:
        return "\n".join((p.get_text("text") or "") for p in doc)


def _strip_table_lines(gray):
    """Quita las lineas de la tabla (rompen el OCR). Requiere OpenCV; si no esta, devuelve la imagen binarizada."""
    binar = (gray < 170).astype(np.uint8) * 255
    if cv2 is None:
        return 255 - binar
    h = cv2.morphologyEx(binar, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (60, 1)))
    v = cv2.morphologyEx(binar, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, 60)))
    lines = cv2.dilate(cv2.bitwise_or(h, v), np.ones((3, 3), np.uint8))
    return 255 - cv2.bitwise_and(binar, cv2.bitwise_not(lines))


def _text_ocr(path):
    """OCR para PDFs escaneados: 300 dpi, sin lineas de tabla, dos modos de segmentacion."""
    if not (HAS_OCR and fitz):
        raise RuntimeError("PDF escaneado y OCR no disponible (activa INSTALAR_OCR en la celda 1 y reinicia)")
    out = []
    with fitz.open(path) as doc:
        for page in doc:
            pix = page.get_pixmap(dpi=300, colorspace=fitz.csGRAY)
            gray = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width)
            img = Image.fromarray(_strip_table_lines(gray))
            for psm in (6, 11):  # se concatenan: el parser toma lo que encuentre en cualquiera
                out.append(pytesseract.image_to_string(img, config=f"--psm {psm}"))
    return "\n".join(out)


def get_pdf_text(path, log):
    text, method = "", ""
    if pdfplumber:
        try:
            text, method = _text_pdfplumber(path), "pdfplumber"
        except Exception as e:
            log(f"  pdfplumber falló en {os.path.basename(path)}: {e}")
    if len(text.strip()) < 30 and fitz:
        try:
            text, method = _text_fitz(path), "fitz"
        except Exception as e:
            log(f"  fitz falló en {os.path.basename(path)}: {e}")
    if len(text.strip()) < 30:
        try:
            text, method = _text_ocr(path), "ocr"
        except Exception as e:
            log(f"  [SIN TEXTO] {os.path.basename(path)}: {e}")
            return "", "sin_texto"
    return text, method


def parse_certificate_text(text):
    flat = re.sub(r"[ \t]+", " ", text)
    recs, seen = [], set()
    for m in ROW_RE.finditer(flat):
        r = {"Sondaje": norm_id(m.group(1)), "ESTE_UTM": to_float(m.group(2)),
             "NORTE_UTM": to_float(m.group(3)), "COTA": to_float(m.group(4)),
             "DATUM": re.sub(r"[\s-]", "", m.group(5)).upper(),
             "ZONA": re.sub(r"\s+", "", m.group(6)).upper()}
        key = (r["Sondaje"], r["ESTE_UTM"], r["NORTE_UTM"], r["COTA"])
        if key not in seen:
            seen.add(key)
            recs.append(r)
    if recs:
        return recs
    ids = SONDAJE_RE.findall(flat) or ID_RE.findall(flat)
    east, north, cota = EAST_RE.findall(flat), NORTH_RE.findall(flat), COTA_RE.findall(flat)
    if ids and east and north and cota:
        dm, zn = DATUM_RE.search(flat), ZONA_RE.search(flat)
        recs.append({"Sondaje": norm_id(ids[0]), "ESTE_UTM": to_float(east[0]),
                     "NORTE_UTM": to_float(north[0]), "COTA": to_float(cota[0]),
                     "DATUM": re.sub(r"[\s-]", "", dm.group(1)).upper() if dm else "",
                     "ZONA": zn.group(1).upper() if zn else ""})
    return recs


def _empty_row(fname, lectura):
    return {"Archivo_PDF": fname, "Sondaje": "", "ESTE_UTM": np.nan, "NORTE_UTM": np.nan,
            "COTA": np.nan, "DATUM": "", "ZONA": "", "Lectura": lectura}


def extract_all_pdfs(folder, log):
    rows, n_pdf, n_err = [], 0, 0
    files = sorted(f for f in os.listdir(folder) if f.lower().endswith(".pdf"))
    for fname in files:
        path = os.path.join(folder, fname)
        if is_temp_file(path):
            log(f"Omitido temporal: {fname}")
            continue
        n_pdf += 1
        try:
            text, method = get_pdf_text(path, log)
            if not text:
                n_err += 1
                rows.append(_empty_row(fname, "SIN TEXTO / ILEGIBLE"))
                continue
            recs = parse_certificate_text(text)
            if not recs:
                n_err += 1
                log(f"  [SIN DATOS] No se hallaron coordenadas en {fname} ({method})")
                rows.append(_empty_row(fname, "SIN COORDENADAS"))
                continue
            for r in recs:
                r["Archivo_PDF"], r["Lectura"] = fname, f"OK ({method})"
                rows.append(r)
            log(f"OK  {fname}: {', '.join(r['Sondaje'] for r in recs)}")
        except Exception as e:
            n_err += 1
            log(f"  [ERROR] {fname}: {e}")
            rows.append(_empty_row(fname, f"ERROR: {e}"))
    cols = ["Archivo_PDF", "Sondaje", "ESTE_UTM", "NORTE_UTM", "COTA", "DATUM", "ZONA", "Lectura"]
    return pd.DataFrame(rows, columns=cols), n_pdf, n_err




# ======================================================================================
#  LECTURA DE TABLAS (CSV / Excel / PDF)  ·  formato Collar master y Programa v5
# ======================================================================================
ID_FMT_RE = re.compile(r"^[A-Z]{2,4}\d{5}-\d{2}$")          # formato estándar: MR26045-11

ALIAS_COLLAR = {
    "HOLEID": "DDH_ID", "HOLE_ID": "DDH_ID", "DDHID": "DDH_ID", "DDH": "DDH_ID", "DHID": "DDH_ID",
    "SONDAJE": "DDH_ID", "BHID": "DDH_ID",
    "X": "EAST", "ESTE": "EAST", "ESTE_UTM": "EAST", "EASTING": "EAST",
    "Y": "NORTH", "NORTE": "NORTH", "NORTE_UTM": "NORTH", "NORTHING": "NORTH",
    "Z": "ELEV", "RL": "ELEV", "COTA": "ELEV", "ELEVATION": "ELEV", "ELEVACION": "ELEV",
    "DEPTH": "DEPTH", "LENGTH": "DEPTH", "LENGHT": "DEPTH", "PROF": "DEPTH", "PROFUNDIDAD": "DEPTH",
    "MAX_DEPTH": "DEPTH", "LONGITUD": "DEPTH",
}
ALIAS_PLAN = {
    "DDHID": "DDH", "DDH_ID": "DDH", "HOLEID": "DDH", "HOLE_ID": "DDH", "DHID": "DDH", "SONDAJE": "DDH", "DDH": "DDH",
    "PLAT": "PLATAFORMA", "PLATAFORMA": "PLATAFORMA", "PAD": "PLATAFORMA",
    "ESTE": "ESTE", "EAST": "ESTE", "X": "ESTE",
    "NORTE": "NORTE", "NORTH": "NORTE", "Y": "NORTE",
    "ELEV": "COTA", "COTA": "COTA", "RL": "COTA", "Z": "COTA",
    "LENGTH": "LENGTH", "LENGHT": "LENGTH", "LONGITUD": "LENGTH", "DEPTH": "LENGTH", "PROF": "LENGTH",
    "DIP": "DIP", "INCLINACION": "DIP", "AZIMUTH": "AZIMUTH", "AZIMUT": "AZIMUTH", "AZ": "AZIMUTH",
}
ID_HEADERS = ("HOLEID", "HOLE_ID", "DDHID", "DDH_ID", "DDH", "DHID", "SONDAJE", "BHID")


def _norm_col(c):
    s = str(c).strip().upper()
    s = s.replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U")
    return re.sub(r"[\s\.]+", "_", s).strip("_")


def _find_header(raw, needed=ID_HEADERS, max_rows=60):
    """Fila de encabezado = primera fila que contiene una columna de ID de sondaje."""
    for i in range(min(len(raw), max_rows)):
        vals = [_norm_col(v) for v in raw.iloc[i].tolist() if not pd.isna(v)]
        if any(v in needed for v in vals):
            return i
    return None


def _frame_from_raw(raw, hdr):
    cols, seen = [], {}
    for j, v in enumerate(raw.iloc[hdr].tolist()):
        name = _norm_col(v) if not pd.isna(v) else f"_C{j}"
        seen[name] = seen.get(name, 0) + 1
        cols.append(name if seen[name] == 1 else f"{name}_{seen[name]}")   # 1a aparición = la válida
    df = raw.iloc[hdr + 1:].copy()
    df.columns = cols
    return df.dropna(how="all")


def read_table(path, prefer_sheet=None, log=None):
    """Lee CSV/TXT/Excel y devuelve (DataFrame con encabezados normalizados, nombre de hoja)."""
    if is_temp_file(path):
        raise ValueError(f"{os.path.basename(path)} es un temporal de Excel (~$).")
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".txt"):
        raw = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                raw = pd.read_csv(path, sep=None, engine="python", encoding=enc, header=None, dtype=str)
                break
            except Exception:
                continue
        if raw is None:
            raise ValueError(f"No se pudo leer {os.path.basename(path)}")
        hdr = _find_header(raw)
        if hdr is None:
            raise ValueError(f"{os.path.basename(path)}: no se encontró columna de ID (HOLEID / DDHID / DDH).")
        return _frame_from_raw(raw, hdr), "csv"
    xls = pd.ExcelFile(path)
    sheets = list(xls.sheet_names)
    if prefer_sheet:
        sheets.sort(key=lambda s: 0 if s.strip().upper() == prefer_sheet.upper() else 1)
    for sh in sheets:
        raw = pd.read_excel(xls, sheet_name=sh, header=None)
        hdr = _find_header(raw)
        if hdr is not None:
            return _frame_from_raw(raw, hdr), sh
    raise ValueError(f"{os.path.basename(path)}: ninguna hoja tiene columna de ID (HOLEID / DDHID / DDH).")


def _rename(df, alias):
    ren = {}
    for c in df.columns:
        tgt = alias.get(c)
        if tgt and tgt not in ren.values() and tgt not in df.columns.drop(c, errors="ignore"):
            ren[c] = tgt
    return df.rename(columns=ren)


def load_collar(path, log, fmt="CSV"):
    """Collar master / ejecutado. Formato esperado: HOLEID, EAST, NORTH, RL, DEPTH (CSV o Excel) o certificados PDF."""
    if fmt == "PDF" or (os.path.isdir(path)):
        folder = path if os.path.isdir(path) else os.path.dirname(path)
        dfp, n_pdf, n_err = extract_all_pdfs(folder, log)
        dfp = dfp[dfp["Sondaje"] != ""]
        df = pd.DataFrame({"DDH_ID": dfp["Sondaje"], "EAST": dfp["ESTE_UTM"], "NORTH": dfp["NORTE_UTM"],
                           "ELEV": dfp["COTA"], "DEPTH": np.nan, "FUENTE": dfp["Archivo_PDF"]})
        log(f"Collar desde PDF: {len(df)} registros leídos de {n_pdf} PDF(s) ({n_err} sin datos).")
    else:
        df, sh = read_table(path, log=log)
        df = _rename(df, ALIAS_COLLAR)
        for c in ("DDH_ID", "EAST", "NORTH", "ELEV"):
            if c not in df.columns:
                raise ValueError(f"Collar: falta la columna '{c}'. Columnas halladas: {list(df.columns)}")
        if "DEPTH" not in df.columns:
            df["DEPTH"] = np.nan
        df["FUENTE"] = os.path.basename(path)
        log(f"Collar leído ({os.path.basename(path)} · {sh}): columnas {', '.join(c for c in df.columns if not c.startswith('_C'))}")
    df["DDH_ID"] = df["DDH_ID"].astype(str).str.strip()
    df["DDH_KEY"] = df["DDH_ID"].map(norm_id)
    for c in ("EAST", "NORTH", "ELEV", "DEPTH"):
        df[c] = df[c].map(to_float)
    df = df[(df["DDH_KEY"] != "") & (df["DDH_KEY"] != "NAN")].copy()
    dups = df.loc[df["DDH_KEY"].duplicated(keep=False), "DDH_KEY"].unique().tolist()
    if dups:
        log(f"Aviso: {len(dups)} HOLEID duplicados en Collar (se conserva el último): {', '.join(dups[:8])}")
        df = df[~df["DDH_KEY"].duplicated(keep="last")]
    log(f"Collar cargado: {len(df)} sondajes ejecutados.")
    return df.reset_index(drop=True), dups


def load_plan(path, log):
    """Programa (DDH_Avance_Plan_..._v5.xlsx · hoja DDH): DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH.
    Las plataformas sin DDHID se separan como 'pendientes de perforar'."""
    df, sh = read_table(path, prefer_sheet="DDH", log=log)
    df = _rename(df, ALIAS_PLAN)
    for c in ("ESTE", "NORTE", "COTA"):
        if c not in df.columns:
            raise ValueError(f"Programa: falta la columna '{c}'. Columnas halladas: {list(df.columns)}")
    if "DDH" not in df.columns:
        raise ValueError("Programa: falta la columna de ID (DDHID).")
    for c, d in (("PLATAFORMA", ""), ("LENGTH", np.nan), ("DIP", np.nan), ("AZIMUTH", np.nan)):
        if c not in df.columns:
            df[c] = d
    for c in ("ESTE", "NORTE", "COTA", "LENGTH", "DIP", "AZIMUTH"):
        df[c] = df[c].map(to_float)
    df["PLATAFORMA"] = df["PLATAFORMA"].fillna("").astype(str).str.strip()
    df = df[df["ESTE"].notna() & df["NORTE"].notna()].copy()          # descarta totales / filas vacías
    df["DDH"] = df["DDH"].where(df["DDH"].notna(), "").astype(str).str.strip()
    df.loc[df["DDH"].str.upper().isin(["NAN", "NONE"]), "DDH"] = ""
    df["DDH_KEY"] = df["DDH"].map(norm_id)
    pend = df[df["DDH_KEY"] == ""].copy()
    prog = df[df["DDH_KEY"] != ""].copy()
    dups = prog.loc[prog["DDH_KEY"].duplicated(keep=False), "DDH_KEY"].unique().tolist()
    if dups:
        log(f"Aviso: {len(dups)} DDHID duplicados en el programa (se conserva el último): {', '.join(dups[:8])}")
        prog = prog[~prog["DDH_KEY"].duplicated(keep="last")]
    log(f"Programa cargado (hoja '{sh}'): {len(prog)} sondajes con DDHID · {len(pend)} plataformas sin DDHID (pendientes).")
    cols = ["PLATAFORMA", "DDH", "DDH_KEY", "ESTE", "NORTE", "COTA", "LENGTH", "DIP", "AZIMUTH"]
    return prog[cols].reset_index(drop=True), pend[cols].reset_index(drop=True), dups, df[cols].reset_index(drop=True)


FILE_ID_RE = re.compile(r"([A-Z]{2,4})[-_ ]?(\d{2})[-_ ]?(\d{3})[-_ ]?(\d{1,2})", re.IGNORECASE)
SRC_ID_ALIAS = ID_HEADERS + ("PUNTO", "PTO", "POINT", "NOMBRE", "NAME", "DESCRIPCION", "DESC", "CODIGO", "COD", "ID", "PT", "ESTACION")


def canon_id(x):
    """Clave de cruce tolerante al formato: MR26-045-11, MR26045-11 y MR26045_11 → MR2604511."""
    k = norm_id(x)
    m = FILE_ID_RE.search(k)
    if m:
        return f"{m.group(1).upper()}{m.group(2)}{m.group(3)}-{int(m.group(4)):02d}"
    return re.sub(r"[^A-Z0-9]", "", k)


def _id_from_name(path):
    m = FILE_ID_RE.search(os.path.splitext(os.path.basename(path))[0].upper())
    return f"{m.group(1).upper()}{m.group(2)}{m.group(3)}-{int(m.group(4)):02d}" if m else ""


def _guess_numeric_cols(df):
    """Sin encabezado reconocible: identifica Este (6 díg.), Norte (7 díg.) y Cota (3-4 díg.) por magnitud."""
    num = {c: pd.to_numeric(df[c].map(to_float), errors="coerce") for c in df.columns}
    med = {c: v.median() for c, v in num.items() if v.notna().mean() > 0.6}
    e = next((c for c, m in med.items() if 100_000 <= m < 1_000_000), None)
    n = next((c for c, m in med.items() if 1_000_000 <= m < 10_000_000), None)
    z = next((c for c, m in med.items() if 1_000 <= m < 7_000 and c not in (e, n)), None)
    return e, n, z


def load_source_table(path, log):
    """Archivo fuente del collar (CSV/Excel de topografía): una o varias filas con ID + Este/Norte/Cota.
    Acepta encabezados en español/inglés, archivos sin encabezado y archivos por sondaje (ID en el nombre)."""
    base = os.path.basename(path)
    fid = _id_from_name(path)
    ext = os.path.splitext(path)[1].lower()
    sheets = []
    if ext in (".csv", ".txt"):
        raw = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                raw = pd.read_csv(path, sep=None, engine="python", encoding=enc, header=None, dtype=str)
                break
            except Exception:
                continue
        if raw is None:
            raise ValueError("no se pudo leer el archivo")
        sheets.append(("csv", raw))
    else:
        xls = pd.ExcelFile(path)
        sheets = [(sh, pd.read_excel(xls, sheet_name=sh, header=None, dtype=str)) for sh in xls.sheet_names]
    frames = []
    for sh, raw in sheets:
        raw = raw.dropna(how="all").dropna(axis=1, how="all")
        if raw.empty:
            continue
        hdr = None
        for k in range(min(len(raw), 40)):
            vals = {_norm_col(v) for v in raw.iloc[k].tolist() if not pd.isna(v)}
            if vals & {"EAST", "ESTE", "X", "ESTE_UTM", "EASTING"} and vals & {"NORTH", "NORTE", "Y", "NORTE_UTM", "NORTHING"}:
                hdr = k
                break
        if hdr is not None:
            df = _rename(_frame_from_raw(raw, hdr), ALIAS_COLLAR)
            idc = "DDH_ID" if "DDH_ID" in df.columns else next((c for c in df.columns if c in SRC_ID_ALIAS), None)
            e, n, z = "EAST", "NORTH", ("ELEV" if "ELEV" in df.columns else None)
            if e not in df.columns or n not in df.columns:
                continue
        else:
            df = raw.copy()
            df.columns = [f"C{j}" for j in range(df.shape[1])]
            e, n, z = _guess_numeric_cols(df)
            if not (e and n):
                continue
            idc = next((c for c in df.columns if c not in (e, n, z) and df[c].astype(str).str.contains(r"[A-Za-z]{2}\d", regex=True).any()), None)
        ids = df[idc].map(canon_id) if idc else pd.Series([""] * len(df), index=df.index)
        if fid:                                   # el nombre del archivo manda cuando el contenido no trae un ID de sondaje
            bad = ~ids.map(lambda k: bool(FILE_ID_RE.search(k or "")))
            ids = ids.where(~bad, fid)
        datum = next((c for c in df.columns if c in ("DATUM", "SISTEMA")), None)
        zona = next((c for c in df.columns if c in ("ZONA", "ZONE", "HUSO")), None)
        out = pd.DataFrame({"Archivo_PDF": base + (f" · {sh}" if sh != "csv" and len(sheets) > 1 else ""),
                            "Sondaje": ids, "ESTE_UTM": df[e].map(to_float), "NORTE_UTM": df[n].map(to_float),
                            "COTA": df[z].map(to_float) if z else np.nan,
                            "DATUM": df[datum].fillna("").astype(str).str.upper() if datum else "",
                            "ZONA": df[zona].fillna("").astype(str).str.upper() if zona else ""})
        out = out[out["ESTE_UTM"].notna() & out["NORTE_UTM"].notna() & out["Sondaje"].ne("")]
        # archivo de un solo sondaje con varias filas (BM, referencias): se queda la fila del collar
        if fid and len(out) > 1 and (out["Sondaje"] == fid).sum() > 1:
            desc = next((c for c in df.columns if c in ("DESCRIPCION", "DESC", "CODIGO", "COD", "OBS")), None)
            pick = None
            if desc is not None:
                d = df.loc[out.index, desc].astype(str).str.upper()
                hit = d.str.contains("COLLAR|DDH|SONDAJE|BOCA", regex=True)
                if hit.any():
                    pick = out[hit.values].iloc[[0]]
            out = pick if pick is not None else out.iloc[[0]]
            log(f"  {base}: varias filas para {fid}; se tomó {'la fila COLLAR' if pick is not None else 'la primera'}.")
        frames.append(out)
    if not frames:
        raise ValueError("no se hallaron columnas Este/Norte (con o sin encabezado)")
    out = pd.concat(frames, ignore_index=True)
    out["Lectura"] = np.where(out[["ESTE_UTM", "NORTE_UTM", "COTA"]].notna().all(axis=1), "OK (tabla)", "SIN COTA")
    log(f"Certificado {base}: {len(out)} registro(s) · {', '.join(out['Sondaje'].unique()[:4])}{'…' if out['Sondaje'].nunique() > 4 else ''}")
    return out


load_cert_table = load_source_table


def load_certificates(src, fmt, log):
    """Devuelve (df_cert, n_archivos, n_err) para PDF (carpeta) o Excel/CSV (carpeta o archivo)."""
    if fmt == "PDF":
        if os.path.isfile(src):                     # carga individual: un solo PDF
            import tempfile, shutil as _sh
            tmp = tempfile.mkdtemp(prefix="cert_")
            _sh.copy(src, tmp)
            return extract_all_pdfs(tmp, log)
        pdf_dirs = sorted({r for r, _, fs in os.walk(src) for f in fs if f.lower().endswith(".pdf")})
        if len(pdf_dirs) <= 1:
            return extract_all_pdfs(pdf_dirs[0] if pdf_dirs else src, log)
        frames, n_pdf, n_err = [], 0, 0                # carga masiva con subcarpetas
        for d in pdf_dirs:
            f, a, b = extract_all_pdfs(d, log)
            frames.append(f); n_pdf += a; n_err += b
        return pd.concat(frames, ignore_index=True), n_pdf, n_err
    exts = {"CSV": (".csv", ".txt", ".dat", ".prn", ".xyz", ".asc"), "Excel": (".xlsx", ".xls", ".xlsm")}.get(
        fmt, (".csv", ".txt", ".dat", ".prn", ".xyz", ".asc", ".xlsx", ".xls", ".xlsm"))
    if os.path.isfile(src):
        files = [src]
    else:
        files = sorted(os.path.join(r, f) for r, _, fs in os.walk(src) for f in fs
                       if f.lower().endswith(exts) and not f.startswith("~$") and "__MACOSX" not in r)
        if not files:
            log(f"[AVISO] La carpeta de certificados no contiene archivos {fmt} ({', '.join(exts)}).")
    frames, n_err = [], 0
    for f in files:
        try:
            frames.append(load_cert_table(f, log))
        except Exception as e:
            n_err += 1
            log(f"  [ERROR] {os.path.basename(f)}: {e}")
            frames.append(pd.DataFrame([_empty_row(os.path.basename(f), f"ERROR: {e}")]))
    cols = ["Archivo_PDF", "Sondaje", "ESTE_UTM", "NORTE_UTM", "COTA", "DATUM", "ZONA", "Lectura"]
    df = pd.concat(frames, ignore_index=True)[cols] if frames else pd.DataFrame(columns=cols)
    return df, len(files), n_err


# ======================================================================================
#  CRUCES Y VALIDACIONES
# ======================================================================================
def _natkey(s):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", str(s))]


def _similar_ids(a, b):
    """True si dos IDs difieren solo por un error de digitación probable (p. ej. MR26093-1 vs MR26093-11)."""
    import difflib
    if not a or not b:
        return False
    core = lambda s: re.sub(r"[^A-Z0-9]", "", s)
    ca, cb = core(a), core(b)
    if ca == cb:
        return True
    ma, mb = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
    if ma and mb and ma.group(0) == mb.group(0):       # mismo prefijo + número de pozo, cambia el sufijo
        return True
    return difflib.SequenceMatcher(None, ca, cb).ratio() >= 0.88


def pair_similar_ids(df_collar, df_plan, max_dist, log):
    """Empareja IDs del programa sin collar con collares sin programa cuando el ID es casi igual
    y la posición es coherente (≤ max_dist). Devuelve {clave_plan: clave_collar}."""
    cset, pset = set(df_collar["DDH_KEY"]), set(df_plan["DDH_KEY"])
    c_only = df_collar[~df_collar["DDH_KEY"].isin(pset)]
    p_only = df_plan[~df_plan["DDH_KEY"].isin(cset)]
    pairs, used = {}, set()
    for _, p in p_only.iterrows():
        best, bd = None, None
        for _, c in c_only.iterrows():
            if c["DDH_KEY"] in used or not _similar_ids(p["DDH_KEY"], c["DDH_KEY"]):
                continue
            d = math.hypot(c["EAST"] - p["ESTE"], c["NORTH"] - p["NORTE"]) if pd.notna(c["EAST"]) else 1e9
            if d <= max_dist and (bd is None or d < bd):
                best, bd = c["DDH_KEY"], d
        if best:
            pairs[p["DDH_KEY"]] = best
            used.add(best)
            log(f"ID emparejado por similitud: programa {p['DDH']} → collar {best} (Δ2D {bd:.1f} m)")
    return pairs


def merge_collar_plan(df_collar, df_plan, plan_all, pairs, log):
    """Cruce ejecutado (collar master) vs programado. Incluye longitud, plataforma más cercana e ID sugerido."""
    p = df_plan.copy()
    p["ID_PROGRAMA"] = p["DDH"]
    p["DDH_KEY"] = p["DDH_KEY"].map(lambda k: pairs.get(k, k))
    c = df_collar[["DDH_KEY", "DDH_ID", "EAST", "NORTH", "ELEV", "DEPTH"]]
    m = c.merge(p[["DDH_KEY", "ID_PROGRAMA", "PLATAFORMA", "ESTE", "NORTE", "COTA", "LENGTH", "DIP", "AZIMUTH"]],
                on="DDH_KEY", how="outer")
    m["DDH_ID"] = m["DDH_ID"].fillna(m["ID_PROGRAMA"]).fillna(m["DDH_KEY"])
    m["PLATAFORMA"] = m["PLATAFORMA"].fillna("")
    m["ID_PROGRAMA"] = m["ID_PROGRAMA"].fillna("")
    inv = {v: k for k, v in pairs.items()}
    m["ID_CORREGIDO"] = m["DDH_KEY"].map(lambda k: f"{inv[k]} → {k}" if k in inv else "")

    # plataforma programada más cercana a cada collar ejecutado (incluye plataformas aún sin DDHID)
    pa = plan_all[plan_all["ESTE"].notna() & plan_all["NORTE"].notna()]
    PE, PN, PP = pa["ESTE"].to_numpy(float), pa["NORTE"].to_numpy(float), pa["PLATAFORMA"].tolist()
    near_p, near_d, asg_d = [], [], []
    for _, r in m.iterrows():
        if pd.isna(r["EAST"]) or not len(PE):
            near_p.append(""); near_d.append(np.nan); asg_d.append(np.nan); continue
        d = np.hypot(PE - r["EAST"], PN - r["NORTH"])
        j = int(np.argmin(d))
        near_p.append(PP[j]); near_d.append(float(d[j]))
        asg_d.append(float(math.hypot(r["EAST"] - r["ESTE"], r["NORTH"] - r["NORTE"])) if pd.notna(r["ESTE"]) else np.nan)
    m["PLAT_CERCANA"], m["DIST_PLAT_CERCANA"], m["_d_asg"] = near_p, near_d, asg_d

    raw = pd.DataFrame({"ddh": m["DDH_ID"], "idp": m["ID_PROGRAMA"], "plat": m["PLATAFORMA"],
                        "e_ex": m["EAST"], "e_pl": m["ESTE"], "n_ex": m["NORTH"], "n_pl": m["NORTE"],
                        "z_ex": m["ELEV"], "z_pl": m["COTA"], "l_ex": m["DEPTH"], "l_pl": m["LENGTH"],
                        "dip": m["DIP"], "az": m["AZIMUTH"], "near": m["PLAT_CERCANA"],
                        "near_d": m["DIST_PLAT_CERCANA"], "asg_d": m["_d_asg"], "fix": m["ID_CORREGIDO"]})
    for k in ("e_ex", "e_pl", "n_ex", "n_pl", "z_ex", "z_pl", "l_ex", "l_pl", "dip", "az", "near_d", "asg_d"):
        raw[k] = pd.to_numeric(raw[k], errors="coerce").astype(float)
    return raw.sort_values("ddh", key=lambda s: s.map(_natkey)).reset_index(drop=True)


def merge_pdf_collar(df_pdf, df_collar):
    """Certificados topográficos vs collar master (cruce sin redondear)."""
    p = df_pdf.copy()
    p["DDH_KEY"] = p["Sondaje"].map(canon_id)
    c = df_collar[["DDH_KEY", "DDH_ID", "EAST", "NORTH", "ELEV"]].copy()
    c["DDH_KEY"] = c["DDH_KEY"].map(canon_id)
    m = p.merge(c, on="DDH_KEY", how="outer")
    m["DDH_ID"] = m["DDH_ID"].fillna(m["Sondaje"]).fillna(m["DDH_KEY"])
    m["DDH_ID"] = m["DDH_ID"].replace("", np.nan).fillna(m["Archivo_PDF"])
    for k in ("Archivo_PDF", "DATUM", "ZONA"):
        m[k] = m[k].fillna("")
    raw = pd.DataFrame({"ddh": m["DDH_ID"], "file": m["Archivo_PDF"], "datum": m["DATUM"], "zona": m["ZONA"],
                        "e_pdf": m["ESTE_UTM"], "e_col": m["EAST"], "n_pdf": m["NORTE_UTM"],
                        "n_col": m["NORTH"], "z_pdf": m["COTA"], "z_col": m["ELEV"]})
    for k in ("e_pdf", "e_col", "n_pdf", "n_col", "z_pdf", "z_col"):
        raw[k] = pd.to_numeric(raw[k], errors="coerce").astype(float)
    return raw.sort_values("ddh", key=lambda s: s.map(_natkey)).reset_index(drop=True)


def _digit_diag(a, b, dec):
    """Tipo de error de copiado entre dos valores (fuente vs collar)."""
    sa, sb = f"{a:.{dec}f}", f"{b:.{dec}f}"
    if sa == sb:
        return ""
    if len(sa) != len(sb):
        return "dígito faltante o sobrante"
    d = [k for k in range(len(sa)) if sa[k] != sb[k]]
    if len(d) == 1:
        return "un dígito distinto (tipeo)"
    if len(d) == 2 and d[1] == d[0] + 1 and sa[d[0]] == sb[d[1]] and sa[d[1]] == sb[d[0]]:
        return "dígitos transpuestos"
    if round(a) == round(b):
        return "diferencia en decimales"
    return ""


def copy_diagnosis(raw, tol, dec):
    """Diagnóstico por fila: E/N intercambiados, ID cruzado (coincide con otro collar) o error de dígito por eje."""
    eps = 1e-9
    col = raw[raw["e_col"].notna() & raw["n_col"].notna()][["ddh", "e_col", "n_col"]].drop_duplicates("ddh")
    out = []
    for _, r in raw.iterrows():
        if any(pd.isna(r[k]) for k in ("e_pdf", "n_pdf", "e_col", "n_col")):
            out.append("")
            continue
        dE, dN = r["e_pdf"] - r["e_col"], r["n_pdf"] - r["n_col"]
        dZ = (r["z_pdf"] - r["z_col"]) if pd.notna(r["z_pdf"]) and pd.notna(r["z_col"]) else 0.0
        if max(abs(dE), abs(dN), abs(dZ)) <= tol + eps:
            out.append("")
            continue
        if abs(r["e_pdf"] - r["n_col"]) < 1 and abs(r["n_pdf"] - r["e_col"]) < 1:
            out.append("Este y Norte intercambiados")
            continue
        d = np.hypot(col["e_col"] - r["e_pdf"], col["n_col"] - r["n_pdf"])
        hit = col[(d <= max(5 * tol, 0.5)) & (col["ddh"] != r["ddh"])]
        if len(hit):
            out.append(f"Coordenadas del collar {hit.iloc[0]['ddh']} (ID cruzado)")
            continue
        parts = []
        for nm, a, b, dd in (("E", r["e_pdf"], r["e_col"], dE), ("N", r["n_pdf"], r["n_col"], dN), ("Z", r["z_pdf"], r["z_col"], dZ)):
            if abs(dd) > tol + eps and pd.notna(a) and pd.notna(b):
                t = _digit_diag(float(a), float(b), dec)
                parts.append(f"{nm}: {t}" if t else f"{nm}: {dd:+.{dec}f} m")
        out.append(" · ".join(parts))
    return out


def evaluate_pdf(raw, tol, dec):
    eps = 1e-9
    o = pd.DataFrame({"DDH_ID": raw["ddh"], "Archivo": raw["file"], "DATUM": raw["datum"], "ZONA": raw["zona"],
                      "ESTE_Cert": raw["e_pdf"].round(dec), "EAST_Collar": raw["e_col"].round(dec)})
    o["Diff_Este"] = (o["ESTE_Cert"] - o["EAST_Collar"]).round(dec)
    o["NORTE_Cert"], o["NORTH_Collar"] = raw["n_pdf"].round(dec), raw["n_col"].round(dec)
    o["Diff_Norte"] = (o["NORTE_Cert"] - o["NORTH_Collar"]).round(dec)
    o["COTA_Cert"], o["RL_Collar"] = raw["z_pdf"].round(dec), raw["z_col"].round(dec)
    o["Diff_Cota"] = (o["COTA_Cert"] - o["RL_Collar"]).round(dec)
    o["Error_2D"] = np.sqrt(o["Diff_Este"] ** 2 + o["Diff_Norte"] ** 2).round(max(dec, 3))
    miss = o[["Diff_Este", "Diff_Norte", "Diff_Cota"]].isna().any(axis=1)
    ok = (o["Diff_Este"].abs() <= tol + eps) & (o["Diff_Norte"].abs() <= tol + eps) & (o["Diff_Cota"].abs() <= tol + eps)
    o["Estado"] = np.where(miss, "NO ENCONTRADO", np.where(ok, "OK", "FUERA DE RANGO"))
    o["Motivo"] = ""
    o.loc[miss & raw["e_pdf"].isna(), "Motivo"] = "Collar sin certificado"
    o.loc[miss & raw["e_pdf"].notna() & raw["e_col"].isna(), "Motivo"] = "Certificado sin collar en el collar master"
    o["Diagnostico"] = copy_diagnosis(raw, tol, dec) if len(raw) else []
    # alias para el informe Word/PPT (mismos nombres que la versión anterior)
    o["ESTE_PDF"], o["NORTE_PDF"], o["COTA_PDF"], o["ELEV_Collar"] = o["ESTE_Cert"], o["NORTE_Cert"], o["COTA_Cert"], o["RL_Collar"]
    return o


def _flags_row(r, tol, tol_len_pct):
    """Observaciones por sondaje (lo mismo que calcula el dashboard)."""
    f = []
    if r["fix"]:
        f.append(f"ID corregido por similitud ({r['fix']})")
    if r["idp"] and not ID_FMT_RE.match(norm_id(r["idp"])):
        f.append(f"ID del programa con formato no estándar: {r['idp']}")
    if pd.notna(r["e_ex"]) and r["near"] and r["plat"] and r["near"] != r["plat"] and pd.notna(r["asg_d"]) \
            and r["near_d"] + 1 < r["asg_d"] and r["asg_d"] > tol:
        f.append(f"Collar más cercano a la plataforma {r['near']} ({r['near_d']:.1f} m) que a la asignada {r['plat']} ({r['asg_d']:.1f} m)")
    if pd.notna(r["e_ex"]) and pd.isna(r["l_ex"]):
        f.append("Collar sin profundidad (DEPTH vacío · en perforación o no cargado)")
    if pd.notna(r["l_ex"]) and pd.notna(r["l_pl"]) and r["l_pl"]:
        dl = r["l_ex"] - r["l_pl"]
        if abs(100 * dl / r["l_pl"]) > tol_len_pct + 1e-9:
            f.append(f"Longitud {dl:+.1f} m ({100 * dl / r['l_pl']:+.1f} %) respecto a lo programado")
    return f


def evaluate_plan(raw, tol, dec, tol_len_pct):
    eps = 1e-9
    o = pd.DataFrame({"DDH_ID": raw["ddh"], "ID_PROGRAMA": raw["idp"], "PLATAFORMA": raw["plat"],
                      "EAST_Ejecutado": raw["e_ex"].round(dec), "ESTE_Programado": raw["e_pl"].round(dec)})
    o["Delta_E"] = (o["EAST_Ejecutado"] - o["ESTE_Programado"]).round(dec)
    o["NORTH_Ejecutado"], o["NORTE_Programado"] = raw["n_ex"].round(dec), raw["n_pl"].round(dec)
    o["Delta_N"] = (o["NORTH_Ejecutado"] - o["NORTE_Programado"]).round(dec)
    o["ELEV_Ejecutado"], o["COTA_Programado"] = raw["z_ex"].round(dec), raw["z_pl"].round(dec)
    o["Delta_Z"] = (o["ELEV_Ejecutado"] - o["COTA_Programado"]).round(dec)
    o["Desviacion_2D"] = np.sqrt(o["Delta_E"] ** 2 + o["Delta_N"] ** 2).round(max(dec, 3))
    o["Desviacion_3D"] = np.sqrt(o["Delta_E"] ** 2 + o["Delta_N"] ** 2 + o["Delta_Z"] ** 2).round(max(dec, 3))
    miss = o[["Delta_E", "Delta_N", "Delta_Z"]].isna().any(axis=1)
    ok = (o["Delta_E"].abs() <= tol + eps) & (o["Delta_N"].abs() <= tol + eps) & (o["Delta_Z"].abs() <= tol + eps)
    o["Estado"] = np.where(miss, "NO ENCONTRADO", np.where(ok, "DENTRO DE PLAN", "DESVIADO DEL PLAN"))
    o["Motivo"] = ""
    o.loc[miss & raw["e_ex"].isna() & raw["e_pl"].notna(), "Motivo"] = "Programado sin collar ejecutado"
    o.loc[miss & raw["e_ex"].notna() & raw["e_pl"].isna(), "Motivo"] = "Collar ejecutado que no figura en el programa"
    # longitud
    o["DEPTH_Ejecutado"], o["LENGTH_Programado"] = raw["l_ex"].round(2), raw["l_pl"].round(2)
    o["Delta_L"] = (o["DEPTH_Ejecutado"] - o["LENGTH_Programado"]).round(2)
    o["Delta_L_pct"] = (100 * o["Delta_L"] / o["LENGTH_Programado"].replace(0, np.nan)).round(1)
    lmiss = o[["DEPTH_Ejecutado", "LENGTH_Programado"]].isna().any(axis=1)
    o["Estado_Longitud"] = np.where(lmiss, "SIN DATO", np.where(o["Delta_L_pct"].abs() <= tol_len_pct + eps, "OK", "FUERA DE TOLERANCIA"))
    o["DIP_Prog"], o["AZIMUTH_Prog"] = raw["dip"], raw["az"]
    o["Plataforma_Cercana"], o["Dist_Plat_Cercana"] = raw["near"], raw["near_d"].round(2)
    flags = [_flags_row(r, tol, tol_len_pct) for _, r in raw.iterrows()]
    o["Observaciones"] = [" · ".join(f) for f in flags]
    # dictamen integral
    dic = []
    for i in range(len(o)):
        st, sl = o.at[i, "Estado"], o.at[i, "Estado_Longitud"]
        if st == "NO ENCONTRADO":
            dic.append("PENDIENTE" if o.at[i, "Motivo"].startswith("Programado") else "SIN PROGRAMA")
        elif st == "DESVIADO DEL PLAN":
            dic.append("NO CONFORME")
        elif flags[i]:
            dic.append("OBSERVADO")
        else:
            dic.append("CONFORME")
    o["Dictamen"] = dic
    return o


def integrity_checks(df_collar, collar_dups, df_plan, plan_dups, df_pend, raw2, pairs, tol_dup, log):
    """Controles de integridad de datos: formatos de ID, duplicados, gemelos, vacíos y pares sin cruce."""
    R = []
    add = lambda sev, tipo, ddh, det: R.append({"Severidad": sev, "Control": tipo, "Sondaje": ddh, "Detalle": det})
    for k in collar_dups:
        add("Alta", "ID duplicado en Collar", k, "El HOLEID aparece más de una vez en el collar master; se conservó el último registro.")
    for k in plan_dups:
        add("Alta", "ID duplicado en Programa", k, "El DDHID aparece más de una vez en el programa; se conservó el último registro.")
    for _, r in df_collar.iterrows():
        if not ID_FMT_RE.match(r["DDH_KEY"]):
            add("Media", "Formato de ID (Collar)", r["DDH_ID"], "No cumple el patrón estándar AA#####-## (p. ej. MR26045-11).")
        miss = [c for c, n in (("EAST", "EAST"), ("NORTH", "NORTH"), ("ELEV", "RL")) if pd.isna(r[c])]
        if miss:
            add("Alta", "Coordenadas vacías (Collar)", r["DDH_ID"], "Sin " + ", ".join(miss) + ".")
        if pd.isna(r["DEPTH"]):
            add("Media", "Profundidad vacía (Collar)", r["DDH_ID"], "DEPTH vacío: sondaje en perforación o profundidad final no cargada.")
        elif r["DEPTH"] <= 0:
            add("Alta", "Profundidad inválida (Collar)", r["DDH_ID"], f"DEPTH = {r['DEPTH']}")
    for _, r in df_plan.iterrows():
        if not ID_FMT_RE.match(r["DDH_KEY"]):
            fx = next((f"{a} → {b}" for a, b in pairs.items() if a == r["DDH_KEY"]), "")
            add("Media", "Formato de ID (Programa)", r["DDH"],
                "No cumple el patrón estándar AA#####-##." + (f" Emparejado con el collar {fx.split(' → ')[1]}." if fx else ""))
    # plataformas con más de un sondaje programado (gemelos / re-perforación)
    pl = df_plan[df_plan["PLATAFORMA"] != ""].groupby("PLATAFORMA")["DDH"].apply(list)
    for plat, ids in pl.items():
        if len(ids) > 1:
            add("Info", "Plataforma con varios sondajes", ", ".join(ids), f"Plataforma {plat}: {len(ids)} sondajes programados (gemelo / re-perforación).")
    # collares ejecutados casi en la misma posición
    cc = df_collar.dropna(subset=["EAST", "NORTH"]).reset_index(drop=True)
    E, N = cc["EAST"].to_numpy(float), cc["NORTH"].to_numpy(float)
    for i in range(len(cc)):
        for j in range(i + 1, len(cc)):
            d = math.hypot(E[i] - E[j], N[i] - N[j])
            if d < tol_dup:
                add("Media", "Collares superpuestos", f"{cc.at[i, 'DDH_ID']}, {cc.at[j, 'DDH_ID']}",
                    f"Separación horizontal {d:.2f} m (< {tol_dup:g} m): verificar gemelo o coordenada copiada.")
    # IDs sin cruce
    for _, r in raw2.iterrows():
        if pd.isna(r["e_ex"]) and pd.notna(r["e_pl"]):
            add("Media", "Programado sin collar", r["ddh"], f"Plataforma {r['plat'] or '—'}: sin registro en el collar master.")
        elif pd.notna(r["e_ex"]) and pd.isna(r["e_pl"]):
            add("Alta", "Collar fuera del programa", r["ddh"], "El sondaje ejecutado no figura en el programa (verificar ID o actualizar programa).")
    for _, r in df_pend.iterrows():
        add("Info", "Plataforma pendiente", r["PLATAFORMA"] or "—",
            f"Plataforma programada sin DDHID asignado (E {r['ESTE']:.0f} · N {r['NORTE']:.0f} · {r['LENGTH'] if pd.notna(r['LENGTH']) else '—'} m).")
    sev = {"Alta": 0, "Media": 1, "Info": 2}
    df = pd.DataFrame(R, columns=["Severidad", "Control", "Sondaje", "Detalle"])
    if len(df):
        df["_s"] = df["Severidad"].map(sev)
        df["_k"] = df["Sondaje"].map(lambda x: tuple((0, t, "") if isinstance(t, int) else (1, 0, t) for t in _natkey(x)))
        df = df.sort_values(["_s", "Control", "_k"]).drop(columns=["_s", "_k"]).reset_index(drop=True)
    log(f"Integridad: {len(df)} hallazgos ({', '.join(f'{k}={v}' for k, v in df['Severidad'].value_counts().items())})")
    return df


# ======================================================================================
#  CONFORMIDAD CON SUSTENTO (CSV exportado del dashboard, o tabla propia)
# ======================================================================================
SUSL = "CONFORME C/ SUSTENTO"


def load_sustentos(path, log):
    """CSV/Excel con DDH_ID + Sustento (+ Conforme_con_sustento = SI, Fecha). Devuelve DataFrame DDH_ID, Sustento, Fecha."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".txt"):
        df = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                df = pd.read_csv(path, sep=None, engine="python", encoding=enc, dtype=str)
                break
            except Exception:
                continue
    else:
        df = pd.read_excel(path, dtype=str)
    if df is None or df.empty:
        log("[AVISO] Archivo de sustentos vacío o ilegible.")
        return pd.DataFrame(columns=["DDH_ID", "Sustento", "Fecha"])
    df.columns = [_norm_col(c) for c in df.columns]
    idc = next((c for c in df.columns if c in ("DDH_ID", "DDHID", "HOLEID", "SONDAJE", "DDH")), None)
    if not idc:
        raise ValueError("Sustentos: falta la columna DDH_ID.")
    flag = next((c for c in df.columns if c.startswith("CONFORME")), None)
    if flag:
        df = df[df[flag].fillna("").str.strip().str.upper().isin(["SI", "SÍ", "S", "X", "1", "TRUE", "VERDADERO"])]
    sc = next((c for c in df.columns if c.startswith("SUSTENTO")), None)
    fc = next((c for c in df.columns if c == "FECHA"), None)
    out = pd.DataFrame({"DDH_ID": df[idc].fillna("").str.strip(),
                        "Sustento": df[sc].fillna("").str.strip() if sc else "",
                        "Fecha": df[fc].fillna("").str.strip() if fc else ""})
    out = out[out["DDH_ID"] != ""].drop_duplicates("DDH_ID", keep="last").reset_index(drop=True)
    log(f"Sustentos cargados: {len(out)} DDH conforme(s) con sustento" + (f" · {int((out.Sustento == '').sum())} sin detalle" if (out.Sustento == "").any() else ""))
    return out


def apply_sustentos(df2, df1, sust):
    """Marca como CONFORME C/ SUSTENTO los DDH con sustento (se conserva el dictamen original)."""
    keys = {canon_id(k): (t, f) for k, t, f in sust[["DDH_ID", "Sustento", "Fecha"]].itertuples(index=False)} if len(sust) else {}
    for df, col in ((df2, "Dictamen"), (df1, "Estado")):
        if col not in df.columns:
            continue
        df[col + "_Original"] = df[col]
        k = df["DDH_ID"].map(canon_id)
        hit = k.isin(keys) & ~df[col].isin(["CONFORME", "OK"])
        df.loc[hit, col] = SUSL
        df["Sustento"] = k.map(lambda x: keys.get(x, ("", ""))[0]).where(k.isin(keys), "")
        df["Fecha_Sustento"] = k.map(lambda x: keys.get(x, ("", ""))[1]).where(k.isin(keys), "")
    return int((df2["Dictamen"] == SUSL).sum()) if "Dictamen" in df2 else 0


# ======================================================================================
#  EXCEL DE AUDITORÍA
# ======================================================================================
GREEN = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
RED = PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")
YELLOW = PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")
BLUE = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
TEAL = PatternFill("solid", start_color="CCF2EC", end_color="CCF2EC")
HEADER = PatternFill("solid", start_color="0B1F3A", end_color="0B1F3A")


def _base_style(ws, maxw=45):
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        cell.fill, cell.font = HEADER, Font(bold=True, color="22D3EE")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "B2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        w = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(w + 3, 11), maxw)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for c in row:
            c.border = border


def _cf(ws, col_name, rules):
    headers = [c.value for c in ws[1]]
    if col_name not in headers or ws.max_row < 2:
        return
    ecol = get_column_letter(headers.index(col_name) + 1)
    rng = f"A2:{get_column_letter(len(headers))}{ws.max_row}"
    for val, fill in rules:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'${ecol}2="{val}"'], fill=fill))


def write_excel(path, df2, df1, df_lect, df_pend, df_integ, has_cert):
    resumen = df2["Dictamen"].value_counts().rename_axis("Dictamen").reset_index(name="Sondajes")
    sx = pd.concat([d[d[c] == SUSL][["DDH_ID", c + "_Original", "Sustento", "Fecha_Sustento"]].rename(columns={c + "_Original": "Dictamen_original"}).assign(Control=n)
                    for d, c, n in ((df2, "Dictamen", "Ejecutado vs Programado"), (df1, "Estado", "Ejecutado vs Certificados")) if c + "_Original" in d.columns], ignore_index=True) \
        if "Dictamen_Original" in df2.columns else pd.DataFrame()
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        resumen.to_excel(xw, sheet_name="Resumen", index=False)
        df2.to_excel(xw, sheet_name="Ejecutado_vs_Programado", index=False)
        df_pend.rename(columns={"COTA": "ELEV"}).drop(columns=["DDH", "DDH_KEY"], errors="ignore").to_excel(
            xw, sheet_name="Plataformas_Pendientes", index=False)
        df_integ.to_excel(xw, sheet_name="Integridad_Datos", index=False)
        if len(sx):
            sx.to_excel(xw, sheet_name="Conformes_con_Sustento", index=False)
        if has_cert:
            df1.drop(columns=["ESTE_PDF", "NORTE_PDF", "COTA_PDF", "ELEV_Collar"], errors="ignore").to_excel(xw, sheet_name="Ejecutado_vs_Certificados", index=False)
            df_lect.rename(columns={"Archivo_PDF": "Archivo", "ESTE_UTM": "ESTE", "NORTE_UTM": "NORTE"}).to_excel(xw, sheet_name="Lectura_Certificados", index=False)
    wb = load_workbook(path)
    for ws in wb.worksheets:
        _base_style(ws, 70 if ws.title == "Integridad_Datos" else 45)
    ws = wb["Ejecutado_vs_Programado"]
    _cf(ws, "Dictamen", [("CONFORME", GREEN), (SUSL, TEAL), ("OBSERVADO", YELLOW), ("NO CONFORME", RED), ("PENDIENTE", BLUE), ("SIN PROGRAMA", RED)])
    _cf(wb["Integridad_Datos"], "Severidad", [("Alta", RED), ("Media", YELLOW), ("Info", BLUE)])
    if has_cert:
        _cf(wb["Ejecutado_vs_Certificados"], "Estado", [("OK", GREEN), (SUSL, TEAL), ("FUERA DE RANGO", RED), ("NO ENCONTRADO", YELLOW)])
    wb.save(path)


# ======================================================================================
#  TOPOGRAFÍA DXF (opcional) · curvas de nivel para la vista en planta y 3D
# ======================================================================================
def _rdp(pts, eps):
    """Simplificación Ramer–Douglas–Peucker (pts: array N×k, distancia en XY)."""
    if len(pts) < 3 or eps <= 0:
        return pts
    keep = np.zeros(len(pts), bool)
    keep[0] = keep[-1] = True
    stack = [(0, len(pts) - 1)]
    xy = pts[:, :2]
    while stack:
        i, j = stack.pop()
        if j <= i + 1:
            continue
        a, b = xy[i], xy[j]
        ab = b - a
        L = math.hypot(*ab)
        seg = xy[i + 1:j]
        d = np.abs(ab[0] * (seg[:, 1] - a[1]) - ab[1] * (seg[:, 0] - a[0])) / L if L > 0 else np.hypot(*(seg - a).T)
        k = int(np.argmax(d))
        if d[k] > eps:
            m = i + 1 + k
            keep[m] = True
            stack += [(i, m), (m, j)]
    return pts[keep]


def _dxf_entities(msp_or_block, depth=0):
    for e in msp_or_block:
        if e.dxftype() == "INSERT" and depth < 3:
            try:
                yield from _dxf_entities(e.virtual_entities(), depth + 1)
            except Exception:
                continue
        else:
            yield e


def load_topography(path, bbox, log, interval=0.0, layers="", max_vertices=60000, tin_interval=5.0):
    """Lee un DXF de topografía. Usa polilíneas/curvas (LWPOLYLINE, POLYLINE, LINE, SPLINE);
    si solo hay TIN (3DFACE / POINT) genera curvas con tricontour. Recorta al área del proyecto
    (bbox = xmin, ymin, xmax, ymax) y simplifica para que el HTML siga siendo liviano."""
    try:
        import ezdxf
    except ImportError:
        raise RuntimeError("Falta la librería ezdxf (ejecuta la celda 1).")
    try:
        doc = ezdxf.readfile(path)
    except Exception:
        from ezdxf import recover
        doc, _ = recover.readfile(path)
    want = {s.strip().upper() for s in str(layers or "").split(",") if s.strip()}
    lines, tin_pts, tin_faces, n_ent = [], [], [], Counter()
    for e in _dxf_entities(doc.modelspace()):
        t = e.dxftype()
        lay = str(e.dxf.get("layer", "0"))
        if want and lay.upper() not in want:
            continue
        try:
            if t == "LWPOLYLINE":
                z = float(e.dxf.get("elevation", 0.0) or 0.0)
                p = [(x, y, z) for x, y in e.get_points("xy")]
                if e.closed and p:
                    p.append(p[0])
            elif t == "POLYLINE":
                if e.is_poly_face_mesh or e.is_polygon_mesh:
                    for v in e.vertices:
                        if v.is_poly_face_mesh_vertex or v.is_polygon_mesh_vertex:
                            tin_pts.append(tuple(v.dxf.location))
                    n_ent[t] += 1
                    continue
                zoff = float(e.dxf.elevation.z) if e.is_2d_polyline else 0.0
                p = [(v.dxf.location.x, v.dxf.location.y, v.dxf.location.z + zoff) for v in e.vertices]
                if e.is_closed and p:
                    p.append(p[0])
            elif t == "LINE":
                s, f = e.dxf.start, e.dxf.end
                p = [(s.x, s.y, s.z), (f.x, f.y, f.z)]
            elif t == "SPLINE":
                p = [(v.x, v.y, v.z) for v in e.flattening(0.5)]
            elif t == "3DFACE":
                vs = [e.dxf.vtx0, e.dxf.vtx1, e.dxf.vtx2, e.dxf.vtx3]
                base = len(tin_pts)
                tin_pts += [(v.x, v.y, v.z) for v in vs[:3]]
                tin_faces.append((base, base + 1, base + 2))
                n_ent[t] += 1
                continue
            elif t == "POINT":
                v = e.dxf.location
                tin_pts.append((v.x, v.y, v.z))
                n_ent[t] += 1
                continue
            else:
                continue
        except Exception:
            continue
        n_ent[t] += 1
        if len(p) >= 2:
            lines.append((lay, np.asarray(p, float)))
    log(f"Topografía DXF {os.path.basename(path)}: " + (", ".join(f"{k} {v}" for k, v in n_ent.most_common()) or "sin entidades"))

    # TIN → curvas de nivel
    if not lines and len(tin_pts) >= 3:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        import matplotlib.tri as mtri
        P = np.asarray(tin_pts, float)
        P, inv = np.unique(np.round(P, 3), axis=0, return_inverse=True)
        inv = inv.ravel()
        sel = (P[:, 0] >= bbox[0]) & (P[:, 0] <= bbox[2]) & (P[:, 1] >= bbox[1]) & (P[:, 1] <= bbox[3])
        if sel.sum() >= 3:
            tri = None
            if tin_faces:
                F = inv[np.asarray(tin_faces)]
                F = F[sel[F].all(axis=1) & (F[:, 0] != F[:, 1]) & (F[:, 1] != F[:, 2]) & (F[:, 0] != F[:, 2])]
                if len(F):
                    tri = mtri.Triangulation(P[:, 0], P[:, 1], F)
            if tri is None:
                Q = P[sel]
                tri = mtri.Triangulation(Q[:, 0], Q[:, 1])
                zz = Q[:, 2]
            else:
                zz = P[:, 2]
            step = interval if interval and interval > 0 else tin_interval
            lv = np.arange(math.floor(np.nanmin(zz[np.isfinite(zz)]) / step) * step, np.nanmax(zz) + step, step)
            fig, ax = plt.subplots()
            cs = ax.tricontour(tri, zz, levels=lv)
            for z, segs in zip(cs.levels, cs.allsegs):
                for s in segs:
                    if len(s) >= 2:
                        lines.append(("TIN", np.column_stack([s, np.full(len(s), z)])))
            plt.close(fig)
            log(f"Curvas generadas desde TIN cada {step:g} m: {len(lines)} polilíneas.")

    if not lines:
        log("[AVISO] El DXF no tiene curvas, polilíneas ni TIN utilizables.")
        return None

    # recorte al área del proyecto (se cortan las polilíneas que salen del área)
    clipped = []
    for lay, p in lines:
        inside = (p[:, 0] >= bbox[0]) & (p[:, 0] <= bbox[2]) & (p[:, 1] >= bbox[1]) & (p[:, 1] <= bbox[3])
        if not inside.any():
            continue
        idx = np.flatnonzero(inside)
        for run in np.split(idx, np.flatnonzero(np.diff(idx) > 1) + 1):
            if len(run) >= 2:
                clipped.append((lay, p[run]))
    if not clipped:
        log("[AVISO] La topografía no se superpone con el área de los sondajes (¿otro sistema de coordenadas?).")
        return None

    # filtro por equidistancia (solo curvas de cota múltiplo del intervalo)
    zs = np.array([np.nanmedian(p[:, 2]) for _, p in clipped])
    if interval and interval > 0:
        m = np.abs(zs / interval - np.round(zs / interval)) < 0.02
        if m.any():
            clipped = [c for c, k in zip(clipped, m) if k]
            zs = zs[m]
    uz = np.unique(np.round(zs, 1))
    step = float(np.median(np.diff(uz))) if len(uz) > 2 else (interval or 0)
    major = step * 5 if step else 0

    # simplificación hasta el presupuesto de vértices
    eps = 0.5
    for _ in range(8):
        simp = [(lay, _rdp(p, eps)) for lay, p in clipped]
        nv = sum(len(p) for _, p in simp)
        if nv <= max_vertices:
            break
        eps *= 2
    out = []
    for (lay, p), z in zip(simp, zs):
        flat = np.ptp(p[:, 2]) < 0.05
        out.append({"z": round(float(z), 1), "x": np.round(p[:, 0], 1).tolist(), "y": np.round(p[:, 1], 1).tolist(),
                    "zs": None if flat else np.round(p[:, 2], 1).tolist(),
                    "mj": bool(major and abs(z / major - round(z / major)) < 0.02)})
    zz = [o["z"] for o in out]
    log(f"Topografía lista: {len(out)} curvas · {nv:,} vértices (simplificación {eps:g} m) · cotas {min(zz):.0f}–{max(zz):.0f} m"
        + (f" · equidistancia ≈ {step:g} m" if step else ""))
    return {"lines": out, "zmin": min(zz), "zmax": max(zz), "step": step, "file": os.path.basename(path),
            "layers": sorted({l for l, _ in clipped}), "eps": eps}


def project_bbox(df_collar, plan_all, buffer=300.0):
    E = pd.concat([df_collar["EAST"], plan_all["ESTE"]]).dropna()
    N = pd.concat([df_collar["NORTH"], plan_all["NORTE"]]).dropna()
    return (float(E.min()) - buffer, float(N.min()) - buffer, float(E.max()) + buffer, float(N.max()) + buffer)


# ======================================================================================
#  DASHBOARD FUTURISTA (HTML único, offline, con globo terráqueo animado)
# ======================================================================================
def _clean(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, (np.floating, float)):
        return float(v)
    if isinstance(v, (np.integer, int)):
        return int(v)
    return str(v)


def _records(df):
    return [{k: _clean(v) for k, v in row.items()} for row in df.to_dict("records")]


# Máscara tierra/océano 2°×2° (90×180 bits, base64) para dibujar el globo sin conexión
LAND_B64 = "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAHwAfvAAAAAAAAAAAAAAAAAAAAAAAAx37///+AAAAAGoABAAAAAAAAAAAAAIe8P///wAA8AAAAAA0AAAAAAAAAAAwADw////4AAIAAAAAAHAAAAAAAAAAALivwAf//wAAAAADAAP/wAHIAAAAAADsj38AH/+gAAAAAEAH///OAAAAgBgAAfw3/gB/+gAAAgAMHe///+/9gBAP/7/nbdrwD/+AAAH/Ag7H////////8H//////g8H/gAAAf/6//f////////Mf/////9H4D4A+AA+ev///////////AP/////4A0B4AAAD5/////////////Af1////gHgA4AAAP5///////////LwAHgD///gH0AAAAAG4/////////+AMAABAC///4D+AAAAGCx/////////4A4AAAAB////n/gAAAOCR/////////4A4AAAAAf///3/wAAAbH//////////9AgAAAAAP/////gAAADf//////////9AAAAAAAF////0YAAAB///////////8AAAAAAAD////8EAAAB///v///////5AAAAAAAD////+AAAAB/f5f///////wAAAAAAAD////gAAAAfxnwP///////jgAAAAAAD///+AAAAAPCb3///////+AAAAAAAAD///8AAAAAfCJf//////+ECAAAAAAAB///8AAAAAGDRf///////mMAAAAAAAA///8AAAAAH+Ai///////E8AAAAAAAAf//wAAAAAP/AA///////BgAAAAAAAAP//gAAAAAf/73///////gAAAAAAAAAD/AQAAAAAf//9/f/////gAAAAAAAAAF+AQAAAAB///+/n/////AAAAAAAAAAC+AAAAAAB///+fwH///+AAAAAAAAAAAeAwAAAAD////f/D///8gAAAAAAAAAAeGEAAAAD////v+B/j/AAAAAAAAAAAAPMAwAAAD////n+AfB+gAAAAAAAAAAAD8AAAAAD////34AeBfAgAAAAAAAAAAAPAAAAAH////3gAcAfAgAAAAAAAAAAADAAAAAD////6AAcAfgwAAAAAAAAAAABBwAAAD////8wAMATAIAAAAAAAAAAAAr/AAAB/////gAIASAAAAAAAAAAAAAAH/gAAA/////gACAAAIAAAAAAAAAAAAH/8AAAYH///AAAAsGAAAAAAAAAAAAAH/+AAAAB//+AAAAUOAAAAAAAAAAAAAP/+AAAAB//8AAAAc+gAAAAAAAAAAAAP//gAAAD//4AAAAMeBgAAAAAAAAAAAP//8AAAB//wAAAAGdCuAAAAAAAAAAAf///AAAA//wAAAACAAHgAAAAAAAAAAP///gAAA//wAAAAB4AHggAAAAAAAAAH///AAAAf/wAAAAACIDQIAAAAAAAAAH//+AAAAf/wAAAAAAAAAAAAAAAAAAAD//+AAAA//wgAAAAABxAAAAAAAAAAAD//8AAAA//wgAAAAAHxgBAAAAAAAAAA//8AAAA//zgAAAAAf/gAAAAAAAAAAAf/8AAAA//DgAAAAAf/gAAAAAAAAAAAf/8AAAAf/DAAAAAD//4CAAAAAAAAAAf/wAAAAf/DAAAAAH//4AAAAAAAAAAAf/AAAAAf+DAAAAAH//8AAAAAAAAAAAf/AAAAAP8AAAAAAH//+AAAAAAAAAAA/+AAAAAP8AAAAAAH//+AAAAAAAAAAA/8AAAAAH4AAAAAAD//+AAAAAAAAAAA/8AAAAAHwAAAAAADwf8AAAAAAAAAAA/gAAAAAAAAAAAAACAP4AAAAAAAAAAB/wAAAAAAAAAAAAAAAD4AEAAAAAAAAB+AAAAAAAAAAAAAAAAAAAGAAAAAAAAB6AAAAAAAAAAAAAAAAAwAMAAAAAAAAA8AAAAAAAAAAAAAAAAAQAYAAAAAAAAB4AAAAAAAAAAAAAAAAAAAwAAAAAAAAB4AAAAAAAAAAAAAAAAAAAAAAAAAAAABwAAAAAAAAAACAAAAAAAAAAAAAAAAADgAAAAAAAAAAAAAAAAAAAAAAAAAAAABwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMAAAAAAAAA8AAf/8d/AAAAAAAAAAAAkAAAAAAACP/+H//////AAAAAAAAAAA+AAAAIf////+////////AAAAAAAOMKPAAAB///////////////gAAAH/8D//8AAAH//////////////4AAAF/////8AAAP///////////////4AAIf/////gwBwf///////////////4AAAH//////AAD////////////////wAAA///////+f//////////////////A/wH///////////////////////////////////////////////////////////////////////////////////////"

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>COLLAR·3D · Auditoría de collares</title>
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="preload" as="style" href="https://fonts.googleapis.com/css2?family=Orbitron:wght@500;700;900&family=Rajdhani:wght@500;600;700&family=JetBrains+Mono:wght@400;600&display=swap" onload="this.onload=null;this.rel='stylesheet'">
__PLOTLY__
<style>
:root{--bg:#030a16;--bg2:#06142a;--panel:rgba(8,24,48,.72);--panel2:rgba(10,30,60,.55);--line:rgba(56,189,248,.18);--line2:rgba(56,189,248,.38);
 --ink:#d8ecff;--mute:#7f9cbf;--cy:#22d3ee;--cy2:#38bdf8;--ok:#2ee59d;--warn:#ffb020;--bad:#ff4d6d;--info:#8b7bff;--org:#ff7a1a;
 --hd:'Orbitron','Bahnschrift','Rajdhani',sans-serif;--tx:'Rajdhani','Bahnschrift','Segoe UI',system-ui,sans-serif;--mo:'JetBrains Mono',Consolas,monospace}
*{box-sizing:border-box}
html,body{margin:0;background:var(--bg);color:var(--ink);font-family:var(--tx);font-size:15px}
body{background:radial-gradient(1200px 600px at 75% -10%,rgba(34,211,238,.10),transparent 60%),radial-gradient(900px 500px at -10% 110%,rgba(139,123,255,.08),transparent 60%),var(--bg);min-height:100vh}
body:before{content:"";position:fixed;inset:0;pointer-events:none;z-index:0;
 background-image:linear-gradient(rgba(56,189,248,.045) 1px,transparent 1px),linear-gradient(90deg,rgba(56,189,248,.045) 1px,transparent 1px);background-size:44px 44px}
body:after{content:"";position:fixed;inset:0;pointer-events:none;z-index:0;background:repeating-linear-gradient(0deg,rgba(255,255,255,.012) 0 1px,transparent 1px 3px)}
header,nav,main,.ctrlbar{position:relative;z-index:1}
/* ---------- header ---------- */
header.top{display:flex;flex-wrap:wrap;gap:16px;align-items:center;justify-content:space-between;padding:14px 26px;border-bottom:1px solid var(--line);
 background:linear-gradient(180deg,rgba(6,20,42,.95),rgba(3,10,22,.85))}
.brand{display:flex;gap:14px;align-items:center}
.brand canvas{width:62px;height:62px}
.brand h1{margin:0;font-family:var(--hd);font-weight:900;letter-spacing:.42em;font-size:24px;color:var(--cy);text-shadow:0 0 14px rgba(34,211,238,.55)}
.brand .sub{font-weight:700;font-size:14px;color:#eaf6ff;margin-top:2px}
.brand .mono{font-family:var(--mo);font-size:11px;color:var(--mute);margin-top:3px}
.hright{display:flex;gap:14px;align-items:center;flex-wrap:wrap}
.pill{font-family:var(--hd);font-size:10.5px;letter-spacing:.18em;padding:8px 14px;border-radius:20px;border:1px solid;display:flex;gap:8px;align-items:center;white-space:nowrap}
.pill i{width:8px;height:8px;border-radius:50%;display:block;box-shadow:0 0 10px currentColor;background:currentColor;animation:blink 1.6s infinite}
@keyframes blink{50%{opacity:.25}}
.clock{text-align:right}.clock b{font-family:var(--mo);font-size:24px;color:#f2fbff;letter-spacing:.06em}.clock div{font-family:var(--mo);font-size:10.5px;color:var(--mute);letter-spacing:.2em}
.chipbtn{font-family:var(--hd);font-size:11px;letter-spacing:.2em;padding:11px 16px;border-radius:6px;background:linear-gradient(90deg,#22d3ee,#38bdf8);color:#03203a;font-weight:700;box-shadow:0 0 18px rgba(34,211,238,.45)}
#logo img{height:40px;border-radius:6px;background:#fff;padding:3px;display:block}
/* ---------- control bar ---------- */
.ctrlbar{display:flex;flex-wrap:wrap;gap:14px;align-items:flex-end;padding:12px 26px;border-bottom:1px solid var(--line);background:rgba(4,14,30,.7)}
.ctrlbar .ttl{font-family:var(--hd);font-size:10.5px;letter-spacing:.3em;color:var(--cy);margin-right:8px;align-self:center}
.ctrlbar label{display:flex;flex-direction:column;gap:4px;font-size:10.5px;letter-spacing:.14em;text-transform:uppercase;color:var(--mute);font-weight:700}
.ctrlbar input,.ctrlbar select{background:#04152b;color:#eaf6ff;border:1px solid var(--line2);border-radius:6px;padding:7px 10px;width:120px;font-family:var(--mo);font-size:13px}
.ctrlbar input:focus,.ctrlbar select:focus{outline:none;border-color:var(--cy);box-shadow:0 0 0 3px rgba(34,211,238,.2)}
.btn{background:transparent;border:1px solid var(--line2);color:var(--cy);border-radius:6px;padding:8px 14px;font-family:var(--hd);font-size:10.5px;letter-spacing:.16em;cursor:pointer}
.btn:hover{background:rgba(34,211,238,.12);box-shadow:0 0 12px rgba(34,211,238,.3)}
/* ---------- tabs ---------- */
nav.tabs{position:sticky;top:0;z-index:30;display:flex;gap:2px;padding:0 20px;flex-wrap:wrap;align-items:center;background:rgba(3,10,22,.92);backdrop-filter:blur(6px);border-bottom:1px solid var(--line)}
nav.tabs button{background:none;border:0;padding:14px 16px;font-family:var(--hd);font-size:10.5px;letter-spacing:.2em;color:var(--mute);cursor:pointer;border-bottom:2px solid transparent;text-transform:uppercase}
nav.tabs button:hover{color:#cfeaff}
nav.tabs button.on{color:var(--cy);border-bottom-color:var(--cy);text-shadow:0 0 10px rgba(34,211,238,.6)}
#focus{margin-left:auto;font-family:var(--mo);font-size:11px;background:rgba(34,211,238,.12);color:var(--cy);padding:6px 12px;border:1px solid var(--line2);border-radius:20px;display:none;cursor:pointer}
main{padding:20px 26px 60px;max-width:1680px;margin:0 auto}
section.tab{display:none}section.tab.on{display:block;animation:fade .35s ease}
@keyframes fade{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
.sect{font-family:var(--hd);font-size:11px;letter-spacing:.34em;color:var(--cy);margin:4px 0 10px;display:flex;align-items:center;gap:12px}
.sect:after{content:"";flex:1;height:1px;background:linear-gradient(90deg,var(--line2),transparent)}
/* ---------- panels ---------- */
.card{position:relative;background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 14px;margin-bottom:16px;box-shadow:inset 0 0 40px rgba(34,211,238,.03)}
.card:before,.card:after{content:"";position:absolute;width:14px;height:14px;border:2px solid var(--cy);opacity:.55}
.card:before{top:-1px;left:-1px;border-right:0;border-bottom:0;border-radius:10px 0 0 0}
.card:after{bottom:-1px;right:-1px;border-left:0;border-top:0;border-radius:0 0 10px 0}
.card h3{margin:2px 4px 2px;font-family:var(--hd);font-size:11.5px;letter-spacing:.22em;color:#eaf6ff;text-transform:uppercase;font-weight:700}
.card .sub{margin:2px 4px 6px;color:var(--mute);font-size:13px}
.grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(460px,1fr));gap:16px}
.grid3{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:16px}
@media(max-width:560px){.grid2,.grid3{grid-template-columns:1fr}main{padding:14px}}
/* hero */
.hero{display:grid;grid-template-columns:minmax(300px,420px) 1fr;gap:16px;margin-bottom:16px}
@media(max-width:980px){.hero{grid-template-columns:1fr}}
.globe-box{position:relative;height:320px;padding:0;overflow:hidden;background:radial-gradient(circle at 50% 50%,rgba(255,122,26,.10),transparent 55%),#020815}
.globe-box canvas{width:100%;height:100%;display:block}
.globe-box .tag{position:absolute;font-family:var(--hd);font-size:9.5px;letter-spacing:.22em;color:var(--cy)}
.globe-box .tl{top:10px;left:12px}.globe-box .br{bottom:10px;right:12px}.globe-box .bl{bottom:10px;left:12px;color:var(--org);font-family:var(--mo);letter-spacing:.06em}
.pipe{display:flex;flex-direction:column;justify-content:space-between;gap:14px}
.steps{display:flex;justify-content:space-between;position:relative;padding:18px 26px 4px}
.steps:before{content:"";position:absolute;left:52px;right:52px;top:36px;height:2px;background:linear-gradient(90deg,var(--cy),var(--cy2));box-shadow:0 0 10px rgba(34,211,238,.6)}
.step{position:relative;text-align:center;width:110px;font-size:12px;color:#cfe6ff;font-weight:600}
.step b{display:flex;margin:0 auto 8px;width:38px;height:38px;border-radius:50%;align-items:center;justify-content:center;font-family:var(--hd);font-size:13px;
 background:radial-gradient(circle,#0e3a5a,#04192e);border:2px solid var(--cy);color:#fff;box-shadow:0 0 14px rgba(34,211,238,.7)}
.status{display:flex;gap:14px;align-items:center;padding:14px 16px;border:1px solid var(--line);border-radius:8px;background:var(--panel2)}
.status .dot{width:14px;height:14px;border-radius:50%;flex:none;box-shadow:0 0 14px currentColor;background:currentColor}
.status .big{font-family:var(--hd);font-size:15px;letter-spacing:.12em;font-weight:700}
.status .s{font-family:var(--mo);font-size:11.5px;color:var(--mute);margin-top:3px}
/* KPIs */
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-bottom:16px}
.kpi{position:relative;background:var(--panel);border:1px solid var(--line);border-left:3px solid var(--cy);border-radius:8px;padding:12px 14px;overflow:hidden}
.kpi:after{content:"";position:absolute;right:-30px;top:-30px;width:90px;height:90px;border-radius:50%;background:radial-gradient(circle,currentColor,transparent 70%);opacity:.08}
.kpi .l{font-family:var(--hd);font-size:9.5px;letter-spacing:.22em;color:#bcd7f2;text-transform:uppercase}
.kpi .v{font-family:var(--mo);font-size:30px;font-weight:600;margin:4px 0 2px;line-height:1.1}
.kpi .s{font-size:12.5px;color:var(--mute)}
.kpi .bar{height:4px;border-radius:3px;background:rgba(127,156,191,.18);margin-top:8px;overflow:hidden}.kpi .bar i{display:block;height:100%;box-shadow:0 0 8px currentColor}
.kpi.good{border-left-color:var(--ok);color:var(--ok)}.kpi.good .v{color:var(--ok)}
.kpi.warn{border-left-color:var(--warn);color:var(--warn)}.kpi.warn .v{color:var(--warn)}
.kpi.bad{border-left-color:var(--bad);color:var(--bad)}.kpi.bad .v{color:var(--bad)}
.kpi.info{border-left-color:var(--info);color:var(--info)}.kpi.info .v{color:#b4a9ff}
.kpi.cy{color:var(--cy)}.kpi.cy .v{color:var(--cy)}
ul.bul{margin:6px 4px 6px;padding-left:18px;line-height:1.5;font-size:14.5px}ul.bul li{margin-bottom:6px}ul.bul li::marker{color:var(--cy)}
ul.bul b{color:#fff}
/* tables */
.tbar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;padding:6px 4px 10px}
.tbar input,.tbar select{background:#04152b;color:#eaf6ff;border:1px solid var(--line2);border-radius:6px;padding:8px 12px;font-family:var(--tx);font-size:14px}
.tbar input{min-width:260px}.tbar .cnt{color:var(--mute);font-family:var(--mo);font-size:11.5px;margin-left:auto}
.tw{max-height:540px;overflow:auto;border:1px solid var(--line);border-radius:8px}
table{border-collapse:collapse;width:100%;font-size:12.5px}
th{position:sticky;top:0;background:#071d38;color:var(--cy);padding:9px 10px;white-space:nowrap;cursor:pointer;user-select:none;text-align:right;font-family:var(--hd);font-size:9.5px;letter-spacing:.14em;font-weight:500;border-bottom:1px solid var(--line2)}
th.s,td.s{text-align:left}
td{padding:6px 10px;border-bottom:1px solid rgba(56,189,248,.08);white-space:nowrap;text-align:right;font-family:var(--mo);font-size:12px;color:#d7e9fb}
td.s{font-family:var(--tx);font-size:13.5px}
td.wrap{white-space:normal;min-width:280px}
tr.row{cursor:pointer}tr.row:hover td{background:rgba(34,211,238,.07)}
tr.row.bad td{background:rgba(255,77,109,.07)}tr.row.warn td{background:rgba(255,176,32,.06)}tr.row.sel td{background:rgba(34,211,238,.18)!important;color:#fff}
td.x{color:var(--bad);font-weight:600}
.badge{display:inline-block;border-radius:4px;padding:2px 8px;font-family:var(--hd);font-size:9px;letter-spacing:.12em;border:1px solid currentColor}
.badge.sus{color:#2dd4bf;background:rgba(45,212,191,.12);border-style:dashed}
td.sxc{text-align:center;width:46px}td.sxc input{width:17px;height:17px;accent-color:#2dd4bf;cursor:pointer}td.sxc input:disabled{opacity:.25;cursor:not-allowed}
td.sxt{min-width:260px}td.sxt input{width:100%;background:#04152b;color:#eaf6ff;border:1px solid rgba(45,212,191,.45);border-radius:5px;padding:5px 8px;font-family:var(--tx);font-size:13px}
td.sxt input.empty{border-color:var(--warn);box-shadow:0 0 0 2px rgba(255,176,32,.18)}
tr.row.sus td{background:rgba(45,212,191,.06)}
.sxbar{display:flex;gap:10px;align-items:center;margin-left:auto}.sxbar .n{font-family:var(--mo);font-size:11.5px;color:#2dd4bf}
.badge.good{color:var(--ok);background:rgba(46,229,157,.08)}.badge.bad{color:var(--bad);background:rgba(255,77,109,.1)}.badge.warn{color:var(--warn);background:rgba(255,176,32,.08)}.badge.info{color:#b4a9ff;background:rgba(139,123,255,.1)}
.chips{display:flex;flex-wrap:wrap;gap:6px;padding:6px 2px}
.chip{border:1px solid currentColor;background:transparent;border-radius:14px;padding:4px 11px;font-family:var(--mo);font-size:11.5px;cursor:pointer}
.chip.bad{color:var(--bad)}.chip.warn{color:var(--warn)}.chip.info{color:#b4a9ff}.chip.good{color:var(--ok)}
.muted{color:var(--mute);padding:8px}
.topochk{display:flex;gap:6px;align-items:center;font-family:var(--hd);font-size:10px;letter-spacing:.14em;color:var(--cy);cursor:pointer;border:1px solid var(--line2);border-radius:6px;padding:6px 10px}
.topochk input{accent-color:#22d3ee}
.foot{font-size:12px;color:var(--mute);margin:8px 4px 0}
.console{font-family:var(--mo);font-size:12px;line-height:1.65;background:#020a16;border:1px solid var(--line);border-radius:8px;padding:12px 14px;max-height:520px;overflow:auto}
.console .t{color:#4f6f93}.console .ok{color:var(--ok)}.console .wa{color:var(--warn)}.console .er{color:var(--bad)}.console .hd{color:var(--cy)}
.deliv{display:flex;align-items:center;gap:12px;padding:10px 12px;border:1px solid var(--line);border-radius:8px;margin-bottom:8px;background:var(--panel2)}
.deliv .ic{font-family:var(--hd);font-size:9px;letter-spacing:.1em;width:42px;height:30px;border:1px solid currentColor;border-radius:5px;display:flex;align-items:center;justify-content:center}
.deliv .n{font-weight:700}.deliv .d{color:var(--mute);font-size:12.5px}
footer{position:relative;z-index:1;display:flex;justify-content:space-between;padding:10px 26px;border-top:1px solid var(--line);font-family:var(--mo);font-size:10.5px;color:#4f6f93;letter-spacing:.06em}
@media print{
 @page{size:A4 landscape;margin:8mm}
 body{-webkit-print-color-adjust:exact;print-color-adjust:exact}
 body:before,body:after{display:none}
 .noprint,nav.tabs,.ctrlbar{display:none!important}
 section.tab{display:none!important}#tab-res{display:block!important}
 main{padding:6px 0;max-width:none}#tab-res{zoom:.6}
 .tw{max-height:none;overflow:visible}#tx tbody tr:nth-child(n+9){display:none}
}
@media (prefers-reduced-motion:reduce){*{animation:none!important}}
</style></head>
<body>
<header class="top">
  <div class="brand">
    <canvas id="g-mini" width="124" height="124"></canvas>
    <div>
      <h1>COLLAR·3D</h1>
      <div class="sub">Sistema de Validación de Collares de Sondajes · <span id="cliente">Minera Chinalco Perú S.A.</span></div>
      <div class="mono">QA/QC Collar · Programado vs. Ejecutado · Longitud · Integridad · Control de copiado vs certificados · v2.0</div>
    </div>
  </div>
  <div class="hright">
    <div class="pill" id="pill"><i></i><span id="pill-t">VALIDACIÓN COMPLETADA</span></div>
    <div class="clock"><b id="clk">--:--:--</b><div id="clkd">LIMA</div></div>
    <div id="logo"></div>
    <div class="chipbtn" id="area">ÁREA DE GEOLOGÍA</div>
  </div>
</header>
<div class="ctrlbar noprint">
  <span class="ttl">PARÁMETROS</span>
  <label>Tol. ejecutado vs programa (± m)<input id="tol2" type="number" step="0.5" min="0"></label>
  <label>Tol. longitud (± %)<input id="tolL" type="number" step="1" min="0"></label>
  <label id="lb-tol1">Tol. collar vs certificado (± m)<input id="tol1" type="number" step="0.01" min="0"></label>
  <label>Decimales<select id="dec"><option>0</option><option>1</option><option>2</option><option>3</option></select></label>
  <button class="btn" id="reset">Restablecer</button>
  <button class="btn" id="print">Imprimir / PDF</button>
  <div class="sxbar"><span class="n" id="sx-n"></span><button class="btn" id="sx-exp" title="Descarga los DDH marcados como conformes con sustento">Exportar sustentos</button>
  <button class="btn" id="sx-imp" title="Carga un CSV de sustentos exportado anteriormente">Importar sustentos</button><input type="file" id="sx-file" accept=".csv,.txt" style="display:none"></div>
</div>
<nav class="tabs">
  <button data-tab="res" class="on">Centro de control</button>
  <button data-tab="p2">Ejecutado vs Programado</button>
  <button data-tab="p1" id="tb-p1">Ejecutado vs Certificados</button>
  <button data-tab="len">Longitud</button>
  <button data-tab="v3d">Vista 3D</button>
  <button data-tab="int">Integridad de datos</button>
  <button data-tab="log">Registro</button>
  <span id="focus"></span>
</nav>
<main>
<!-- ======================= CENTRO DE CONTROL ======================= -->
<section class="tab on" id="tab-res">
  <div class="sect">CENTRO DE CONTROL</div>
  <div class="hero">
    <div class="card globe-box"><canvas id="g-hero"></canvas>
      <div class="tag tl">◢ MINERA CHINALCO PERÚ · MINA TOROMOCHO</div><div class="tag br">MOTOR EN LÍNEA ◣</div><div class="tag bl" id="geo-read"></div></div>
    <div class="card pipe">
      <div class="steps">
        <div class="step"><b>1</b>Entradas</div><div class="step"><b>2</b>Lectura</div><div class="step"><b>3</b>Cruce Ejecutado · Programa</div>
        <div class="step"><b>4</b>Validaciones</div><div class="step"><b>5</b>Entregables</div>
      </div>
      <div class="status" id="ex-status"></div>
      <div class="kpis" id="ex-kpis" style="margin:0"></div>
    </div>
  </div>
  <div class="grid2">
    <div class="card"><h3>Hallazgos clave</h3><ul class="bul" id="ex-find"></ul></div>
    <div class="card"><h3>Acciones recomendadas</h3><ul class="bul" id="ex-act"></ul></div>
  </div>
  <div class="grid3">
    <div class="card"><h3>Dictamen por sondaje</h3><div class="sub">Programa con DDHID + collares fuera de programa</div><div id="ex-dic" style="height:290px"></div></div>
    <div class="card"><h3>Origen de las desviaciones</h3><div class="sub">Sondajes fuera de tolerancia según el eje</div><div id="ex-cause" style="height:290px"></div></div>
    <div class="card"><h3>Mayores desviaciones vs. programa</h3><div class="sub">|Δ| por eje (m) · línea = tolerancia</div><div id="ex-top" style="height:290px"></div></div>
  </div>
  <div class="card"><h3>Sondajes que requieren atención</h3>
    <div class="sub">Ordenados por prioridad y magnitud · clic en una fila para ir al detalle</div>
    <div class="tw"><table id="tx"></table></div>
    <div class="foot" id="ex-foot"></div>
  </div>
</section>
<!-- ======================= EJECUTADO VS PROGRAMADO ======================= -->
<section class="tab" id="tab-p2">
  <div class="sect">EJECUTADO (COLLAR MASTER) VS PROGRAMADO (PLAN DDH)</div>
  <div class="kpis" id="kpi-2"></div>
  <div class="card"><h3>Δ Este (ejecutado − programado)</h3><div class="sub">Líneas punteadas = ± tolerancia · clic en una barra para seleccionar el sondaje</div><div id="b2e" style="height:270px"></div></div>
  <div class="card"><h3>Δ Norte</h3><div id="b2n" style="height:270px"></div></div>
  <div class="card"><h3>Δ Elevación (RL − ELEV)</h3><div id="b2z" style="height:270px"></div></div>
  <div class="grid2">
    <div class="card"><h3>Desviación horizontal 2D (ordenada)</h3><div id="e2" style="height:420px"></div></div>
    <div class="card"><h3>Dispersión ΔE vs ΔN</h3><div class="sub">Cuadro = ± tolerancia en E y N · círculo = radio igual a la tolerancia</div><div id="s2" style="height:420px"></div></div>
  </div>
  <div class="card"><h3>Mapa en planta: programado (◇) → ejecutado (●) · plataformas pendientes (□)</h3><div class="tbar" style="padding:2px 4px 0"><span class="sub" style="margin:0">Las líneas unen cada collar programado con su posición ejecutada</span><span class="cnt" id="topo-info"></span><label class="topochk" id="topo-lb"><input type="checkbox" id="topoChk" checked> Topografía DXF</label></div><div id="m2" style="height:700px"></div></div>
  <div class="card"><h3>Detalle por sondaje</h3>
    <div class="tbar"><input id="q2" placeholder="Buscar sondaje o plataforma…"><select id="f2"><option value="">Todos los dictámenes</option><option>CONFORME</option><option>OBSERVADO</option><option>NO CONFORME</option><option>CONFORME C/ SUSTENTO</option><option>PENDIENTE</option><option>SIN PROGRAMA</option></select><button class="btn" id="x2">Exportar CSV</button><span class="cnt" id="c2"></span></div>
    <div class="tw"><table id="t2"></table></div></div>
</section>
<!-- ======================= LONGITUD ======================= -->
<section class="tab" id="tab-len">
  <div class="sect">LONGITUD PERFORADA (DEPTH) VS PROGRAMADA (LENGTH)</div>
  <div class="kpis" id="kpi-l"></div>
  <div class="card"><h3>Longitud programada vs ejecutada</h3><div id="bl1" style="height:330px"></div></div>
  <div class="card"><h3>Δ longitud (%)</h3><div class="sub">Líneas punteadas = ± tolerancia de longitud</div><div id="bl2" style="height:290px"></div></div>
  <div class="card"><h3>Detalle de longitud</h3>
    <div class="tbar"><input id="q4" placeholder="Buscar sondaje…"><select id="f4"><option value="">Todos</option><option>OK</option><option>FUERA DE TOLERANCIA</option><option>CONFORME C/ SUSTENTO</option><option>SIN DATO</option></select><button class="btn" id="x4">Exportar CSV</button><span class="cnt" id="c4"></span></div>
    <div class="tw"><table id="t4"></table></div></div>
</section>
<!-- ======================= 3D ======================= -->
<section class="tab" id="tab-v3d">
  <div class="sect">VISTA 3D · COLLARES Y TRAZAS NOMINALES</div>
  <div class="card"><div class="tbar" style="padding:0 4px"><h3 style="margin:0">Collares programados y ejecutados</h3><label class="topochk" id="topo-lb3" style="margin-left:auto"><input type="checkbox" id="topoChk3" checked> Topografía DXF</label></div><div class="sub">Trazas nominales con DIP/AZIMUTH del programa · programado = gris · ejecutado = color de dictamen · topografía DXF si se cargó · rotar con el mouse</div><div id="v3" style="height:720px"></div></div>
</section>
<!-- ======================= INTEGRIDAD ======================= -->
<section class="tab" id="tab-int">
  <div class="sect">INTEGRIDAD DE DATOS</div>
  <div class="kpis" id="kpi-i"></div>
  <div class="card"><h3>Hallazgos de integridad</h3>
    <div class="tbar"><input id="q5" placeholder="Buscar sondaje, control o detalle…"><select id="f5"><option value="">Todas las severidades</option><option>Alta</option><option>Media</option><option>Info</option></select><button class="btn" id="x5">Exportar CSV</button><span class="cnt" id="c5"></span></div>
    <div class="tw"><table id="t5"></table></div></div>
</section>
<!-- ======================= CERTIFICADOS ======================= -->
<section class="tab" id="tab-p1">
  <div class="sect">EJECUTADO (COLLAR MASTER) VS CERTIFICADOS · CONTROL DE COPIADO</div>
  <div class="card" id="p1-empty" style="display:none"><h3>Sin certificados cargados</h3><div class="sub" style="font-size:14.5px;line-height:1.55">Esta validación compara cada collar del collar master contra su certificado topográfico (PDF, Excel o CSV) para confirmar que las coordenadas se copiaron correctamente. Activa <b>VALIDAR_CERTIFICADOS</b> en la celda 2 de Colab, elige el formato y el modo de carga (masiva o individual), selecciona los archivos en el paso «03 · CERTIFICADOS» y vuelve a ejecutar.</div></div>
  <div id="p1-body">
  <div class="kpis" id="kpi-1"></div>
  <div class="grid2">
    <div class="card"><h3>Resultado del control de copiado</h3><div class="sub">Collares del collar master según su certificado</div><div id="d1" style="height:300px"></div></div>
    <div class="card"><h3>Tipo de diferencia detectada</h3><div class="sub">Diagnóstico automático de los registros fuera de tolerancia</div><div id="d1t" style="height:300px"></div></div>
  </div>
  <div class="card"><h3>Δ Este (certificado − collar master)</h3><div class="sub">Líneas punteadas = ± tolerancia de copiado</div><div id="b1e" style="height:260px"></div></div>
  <div class="card"><h3>Δ Norte</h3><div id="b1n" style="height:260px"></div></div>
  <div class="card"><h3>Δ Cota (certificado − RL)</h3><div id="b1z" style="height:260px"></div></div>
  <div class="grid2">
    <div class="card"><h3>Error horizontal 2D</h3><div id="e1" style="height:360px"></div></div>
    <div class="card"><h3>Dispersión ΔE vs ΔN</h3><div id="s1" style="height:360px"></div></div>
  </div>
  <div class="card"><h3>Detalle collar vs certificado</h3>
    <div class="tbar"><input id="q1" placeholder="Buscar sondaje o archivo…"><select id="f1"><option value="">Todos</option><option>OK</option><option>FUERA DE RANGO</option><option>CONFORME C/ SUSTENTO</option><option>NO ENCONTRADO</option></select><button class="btn" id="x1">Exportar CSV</button><span class="cnt" id="c1"></span></div>
    <div class="tw"><table id="t1"></table></div></div>
  <div class="card"><h3>Lectura de certificados</h3>
    <div class="tbar"><input id="q3" placeholder="Buscar archivo o sondaje…"><select id="f3"><option value="">Todos</option><option>OK</option><option>NO ENCONTRADO</option></select><span class="cnt" id="c3"></span></div>
    <div class="tw"><table id="t3"></table></div></div>
  </div>
</section>
<!-- ======================= REGISTRO ======================= -->
<section class="tab" id="tab-log">
  <div class="sect">REGISTRO DE OPERACIONES</div>
  <div class="grid2">
    <div class="card"><h3>Consola del motor</h3><div class="console" id="console"></div></div>
    <div class="card"><h3>Entregables</h3><div id="deliv" style="padding-top:6px"></div><div class="foot" id="inputs"></div></div>
  </div>
</section>
</main>
<footer><span>COLLAR·3D v2.0 · Motor de validación · Programa · Collar master · Certificados</span><span id="ft-r">Geología de Recursos · Uso interno</span></footer>

<script>
const D=__DATA__;
const $=id=>document.getElementById(id);
const C={ok:'#2ee59d',bad:'#ff4d6d',warn:'#ffb020',info:'#8b7bff',cy:'#22d3ee',cy2:'#38bdf8',org:'#ff7a1a',ink:'#d8ecff',mute:'#7f9cbf',grid:'rgba(56,189,248,.10)',zero:'rgba(127,156,191,.45)'};
const SUSL='CONFORME C/ SUSTENTO';
const GOOD=new Set(['OK','DENTRO DE PLAN','CONFORME',SUSL]);
const BAD=new Set(['FUERA DE RANGO','DESVIADO DEL PLAN','NO CONFORME','SIN PROGRAMA','FUERA DE TOLERANCIA','Alta']);
const INFO=new Set(['PENDIENTE','Info']);
const cls=s=>s===SUSL?'sus':GOOD.has(s)?'good':(BAD.has(s)?'bad':(INFO.has(s)?'info':'warn'));
const colOf=s=>({good:C.ok,sus:'#2dd4bf',bad:C.bad,warn:C.warn,info:C.info})[cls(s)];
const EPS=1e-9;
const S={showTopo:true,tab:'res',tol1:D.params.tol1,tol2:D.params.tol2,tolL:D.params.tolL,dec:D.params.dec,focus:null,r1:[],r2:[],r3:[],
 t1:{q:'',f:'',k:'ddh',d:1},t2:{q:'',f:'',k:'ddh',d:1},t3:{q:'',f:'',k:'file',d:1},t4:{q:'',f:'',k:'ddh',d:1},t5:{q:'',f:'',k:'_o',d:1}};
const rnd=(v,d)=>v==null?null:Number(v.toFixed(d));
const dif=(a,b,d)=>(a==null||b==null)?null:Number((rnd(a,d)-rnd(b,d)).toFixed(d));
const fmt=(v,d)=>v==null?'—':Number(v).toFixed(d);
const sg=(v,d)=>(v>0?'+':(v<0?'−':''))+Math.abs(v).toFixed(d);
const nat=(a,b)=>String(a).localeCompare(String(b),undefined,{numeric:true});
const CFG={responsive:true,displaylogo:false,toImageButtonOptions:{format:'png',scale:2}};
const esc=s=>s==null?'':String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;');
const IDRE=/^[A-Z]{2,4}\d{5}-\d{2}$/;

/* ================= GLOBO TERRÁQUEO ANIMADO ================= */
const LAND=(function(){const s=atob(D.land),pts=[];for(let i=0;i<s.length;i++){const b=s.charCodeAt(i);
  for(let k=0;k<8;k++){if((b>>(7-k))&1){const idx=i*8+k,r=Math.floor(idx/180),c=idx%180;
    const la=(89-2*r)*Math.PI/180,lo=(-179+2*c)*Math.PI/180;pts.push([Math.cos(la)*Math.cos(lo),Math.sin(la),-Math.cos(la)*Math.sin(lo)]);}}}return pts;})();
const GRAT=(function(){const p=[];for(let la=-60;la<=60;la+=30)for(let lo=0;lo<360;lo+=3){const a=la*Math.PI/180,o=lo*Math.PI/180;p.push([Math.cos(a)*Math.cos(o),Math.sin(a),-Math.cos(a)*Math.sin(o)]);}
  for(let lo=0;lo<360;lo+=30)for(let la=-87;la<=87;la+=3){const a=la*Math.PI/180,o=lo*Math.PI/180;p.push([Math.cos(a)*Math.cos(o),Math.sin(a),-Math.cos(a)*Math.sin(o)]);}return p;})();
/* Mina Toromocho (Morococha, Yauli, Junín) · 11°36′S 76°08′W */
const SITE=(function(){const a=-11.60*Math.PI/180,o=-76.13*Math.PI/180;return [Math.cos(a)*Math.cos(o),Math.sin(a),-Math.cos(a)*Math.sin(o)];})();
const LOCK=Math.atan2(SITE[0],SITE[2]);   /* giro que pone a Toromocho de frente */
const REDUCED=window.matchMedia&&window.matchMedia('(prefers-reduced-motion: reduce)').matches;
function Globe(cv,o){
  o=Object.assign({hud:true,rings:true,label:false,speed:0.0032,fps:30},o||{});let last=0;
  const ctx=cv.getContext('2d');let W=0,H=0,dpr=1,rot=1.5,t0=performance.now();
  function size(){dpr=window.devicePixelRatio||1;const r=cv.getBoundingClientRect();W=Math.max(60,r.width);H=Math.max(60,r.height);cv.width=W*dpr;cv.height=H*dpr;ctx.setTransform(dpr,0,0,dpr,0,0);}
  size();window.addEventListener('resize',size);
  const tilt=-0.38,ct=Math.cos(tilt),st=Math.sin(tilt);
  const P=(v,ca,sa)=>{const x=v[0]*ca-v[2]*sa,z=v[0]*sa+v[2]*ca;return [x,v[1]*ct-z*st,v[1]*st+z*ct];};
  function ring(cx,cy,R,rx,ry,ang,ph,front,col,sat){
    ctx.save();ctx.translate(cx,cy);ctx.rotate(ang);ctx.strokeStyle=col;ctx.lineWidth=1.1;ctx.beginPath();
    for(let k=0;k<=120;k++){const th=Math.PI*(front?k/120:1+k/120);const x=rx*Math.cos(th),y=ry*Math.sin(th);k?ctx.lineTo(x,y):ctx.moveTo(x,y);}ctx.stroke();
    if(sat){const th=ph%(2*Math.PI),isF=Math.sin(th)>=0;if(isF===front){const x=rx*Math.cos(th),y=ry*Math.sin(th);
      const g=ctx.createRadialGradient(x,y,0,x,y,7);g.addColorStop(0,'#fff');g.addColorStop(.35,col);g.addColorStop(1,'transparent');ctx.fillStyle=g;ctx.beginPath();ctx.arc(x,y,7,0,7);ctx.fill();}}
    ctx.restore();}
  function frame(now){
    if(window.C3D_PAUSE||document.hidden||now-last<1000/o.fps){if(!REDUCED)requestAnimationFrame(frame);return;}last=now;
    const t=Math.max(0,(now-t0)/1000);if(o.lock){rot=LOCK+(REDUCED?0:0.95*Math.sin(t*0.22));}else rot+=REDUCED?0:o.speed;ctx.clearRect(0,0,W,H);
    const cx=W*(o.cx||.5),cy=H/2,R=Math.min(W,H)*(o.hud?0.30:0.40),ca=Math.cos(rot),sa=Math.sin(rot);
    /* halo */
    let g=ctx.createRadialGradient(cx,cy,R*.6,cx,cy,R*1.9);g.addColorStop(0,'rgba(255,122,26,.30)');g.addColorStop(.45,'rgba(34,211,238,.10)');g.addColorStop(1,'transparent');
    ctx.fillStyle=g;ctx.fillRect(0,0,W,H);
    if(o.rings){ring(cx,cy,R,R*1.55,R*.42,-.42,t*.9,false,'rgba(34,211,238,.35)',true);ring(cx,cy,R,R*1.32,R*.30,.55,t*1.3+2,false,'rgba(255,122,26,.40)',true);}
    /* esfera */
    g=ctx.createRadialGradient(cx-R*.35,cy-R*.35,R*.1,cx,cy,R);g.addColorStop(0,'#0b2c52');g.addColorStop(.75,'#04142a');g.addColorStop(1,'#020a18');
    ctx.fillStyle=g;ctx.beginPath();ctx.arc(cx,cy,R,0,7);ctx.fill();
    ctx.strokeStyle='rgba(34,211,238,.55)';ctx.lineWidth=1.2;ctx.shadowColor='#22d3ee';ctx.shadowBlur=14;ctx.beginPath();ctx.arc(cx,cy,R,0,7);ctx.stroke();ctx.shadowBlur=0;
    /* retícula */
    ctx.fillStyle='rgba(56,189,248,.22)';
    for(const v of GRAT){const p=P(v,ca,sa);if(p[2]>0)ctx.fillRect(cx+R*p[0],cy-R*p[1],.9,.9);}
    /* continentes */
    const ds=Math.max(1,R/85);
    for(const v of LAND){const p=P(v,ca,sa);if(p[2]>-.05){const a=.25+.75*Math.max(0,p[2]);ctx.fillStyle=`rgba(94,234,212,${a.toFixed(2)})`;ctx.fillRect(cx+R*p[0]-ds/2,cy-R*p[1]-ds/2,ds,ds);}}
    /* terminador / brillo */
    g=ctx.createRadialGradient(cx+R*.5,cy+R*.4,R*.2,cx,cy,R*1.05);g.addColorStop(0,'rgba(255,122,26,.0)');g.addColorStop(.85,'rgba(255,122,26,.10)');g.addColorStop(1,'rgba(255,122,26,.35)');
    ctx.fillStyle=g;ctx.beginPath();ctx.arc(cx,cy,R,0,7);ctx.fill();
    /* sitio: mina Toromocho */
    const s=P(SITE,ca,sa);
    if(s[2]>0){const x=cx+R*s[0],y=cy-R*s[1],pu=(t*1.2)%1;
      ctx.strokeStyle=`rgba(255,122,26,${(1-pu).toFixed(2)})`;ctx.lineWidth=1.5;ctx.beginPath();ctx.arc(x,y,3+pu*R*.22,0,7);ctx.stroke();
      ctx.fillStyle='#ffb36b';ctx.shadowColor='#ff7a1a';ctx.shadowBlur=12;ctx.beginPath();ctx.arc(x,y,Math.max(2,R*.03),0,7);ctx.fill();ctx.shadowBlur=0;
      if(o.label){ctx.strokeStyle='rgba(255,122,26,.7)';ctx.lineWidth=1;ctx.beginPath();ctx.moveTo(x,y);ctx.lineTo(x-R*.55,y+R*.55);ctx.lineTo(x-R*.95,y+R*.55);ctx.stroke();
        ctx.fillStyle='#ffb36b';ctx.font='600 10px JetBrains Mono,monospace';ctx.fillText('MINA TOROMOCHO',x-R*.95,y+R*.55-18);ctx.fillStyle='rgba(255,179,107,.75)';ctx.font='500 9px JetBrains Mono,monospace';ctx.fillText('11°36′S · 76°08′W',x-R*.95,y+R*.55-6);}}
    if(o.rings){ring(cx,cy,R,R*1.55,R*.42,-.42,t*.9,true,'rgba(34,211,238,.75)',true);ring(cx,cy,R,R*1.32,R*.30,.55,t*1.3+2,true,'rgba(255,122,26,.85)',true);}
    /* HUD */
    if(o.hud){ctx.save();ctx.translate(cx,cy);
      ctx.rotate(t*.15);ctx.strokeStyle='rgba(34,211,238,.35)';ctx.lineWidth=1;
      for(let k=0;k<72;k++){const a=k*Math.PI/36,r1=R*1.78,r2=r1+(k%6?4:10);ctx.beginPath();ctx.moveTo(r1*Math.cos(a),r1*Math.sin(a));ctx.lineTo(r2*Math.cos(a),r2*Math.sin(a));ctx.stroke();}
      ctx.rotate(-t*.4);ctx.strokeStyle='rgba(34,211,238,.6)';ctx.lineWidth=2;
      [[0,.7],[1.6,2.1],[3.4,4.3],[5.0,5.5]].forEach(a=>{ctx.beginPath();ctx.arc(0,0,R*1.95,a[0],a[1]);ctx.stroke();});
      ctx.strokeStyle='rgba(255,122,26,.55)';ctx.lineWidth=1.5;ctx.rotate(t*.7);
      [[0.3,1.1],[2.6,3.0],[4.4,5.6]].forEach(a=>{ctx.beginPath();ctx.arc(0,0,R*1.68,a[0],a[1]);ctx.stroke();});
      ctx.restore();}
    if(!REDUCED)requestAnimationFrame(frame);
  }
  requestAnimationFrame(frame);
}

/* ================= CÁLCULO ================= */
function exceed(dE,dN,dZ,tol,nm){const o=[];
  if(Math.abs(dE)>tol+EPS)o.push(nm[0]+' '+sg(dE,S.dec)+' m');if(Math.abs(dN)>tol+EPS)o.push(nm[1]+' '+sg(dN,S.dec)+' m');if(Math.abs(dZ)>tol+EPS)o.push(nm[2]+' '+sg(dZ,S.dec)+' m');return o.join(' · ');}
const mx=(a,b,c)=>Math.max(Math.abs(a),Math.abs(b),Math.abs(c));
const hasX=r=>r.e_ex!=null&&r.n_ex!=null&&r.z_ex!=null;
const hasL=r=>r.e_pl!=null&&r.n_pl!=null&&r.z_pl!=null;
const hasC=r=>r.e_col!=null&&r.n_col!=null&&r.z_col!=null;
const hasP=r=>r.e_pdf!=null&&r.n_pdf!=null&&r.z_pdf!=null;
/* ================= CONFORMIDAD CON SUSTENTO (por DDH) ================= */
const SXKEY='collar3d_sustentos_'+(D.meta.proyecto||'')+'_'+(D.meta.key||'');
let SUST={};(D.sust||[]).forEach(x=>{if(x.ddh)SUST[x.ddh]={txt:x.txt||'',date:x.date||'',user:x.user||'',src:'archivo'};});
try{const ls=JSON.parse(localStorage.getItem(SXKEY)||'null');if(ls&&typeof ls==='object')SUST=Object.assign(SUST,ls);}catch(e){}
const sxSave=()=>{try{localStorage.setItem(SXKEY,JSON.stringify(SUST));}catch(e){}};
const hasSx=id=>!!SUST[id];
const today=()=>{const d=new Date();return d.toLocaleDateString('es-PE',{timeZone:'America/Lima'});};
function calc2(){return D.plan.map(r=>{
  const dE=dif(r.e_ex,r.e_pl,S.dec),dN=dif(r.n_ex,r.n_pl,S.dec),dZ=dif(r.z_ex,r.z_pl,S.dec);
  const ok3=dE!=null&&dN!=null&&dZ!=null;let st,why='',cause='';
  if(!ok3){st='NO ENCONTRADO';why=(!hasX(r)&&hasL(r))?'Programado sin collar ejecutado en el collar master':((hasX(r)&&!hasL(r))?'Collar ejecutado que no figura en el programa':'Sin datos');}
  else if(Math.abs(dE)<=S.tol2+EPS&&Math.abs(dN)<=S.tol2+EPS&&Math.abs(dZ)<=S.tol2+EPS)st='DENTRO DE PLAN';
  else{st='DESVIADO DEL PLAN';why=exceed(dE,dN,dZ,S.tol2,['ΔE','ΔN','ΔZ']);
    const h=Math.abs(dE)>S.tol2+EPS||Math.abs(dN)>S.tol2+EPS,z=Math.abs(dZ)>S.tol2+EPS;cause=h&&z?'HZ':(h?'H':'Z');}
  const dL=(r.l_ex!=null&&r.l_pl!=null)?Number((r.l_ex-r.l_pl).toFixed(2)):null;
  const dLp=(dL!=null&&r.l_pl)?100*dL/r.l_pl:null;
  const stL=dLp==null?'SIN DATO':(Math.abs(dLp)<=S.tolL+EPS?'OK':'FUERA DE TOLERANCIA');
  const fl=[];
  if(r.fix)fl.push('ID corregido por similitud ('+r.fix+')');
  if(r.idp&&!IDRE.test(String(r.idp).toUpperCase()))fl.push('ID del programa con formato no estándar: '+r.idp);
  if(hasX(r)&&r.near&&r.plat&&r.near!==r.plat&&r.asg_d!=null&&r.near_d+1<r.asg_d&&r.asg_d>S.tol2)fl.push('Más cercano a la plataforma '+r.near+' ('+fmt(r.near_d,1)+' m) que a '+r.plat+' ('+fmt(r.asg_d,1)+' m)');
  if(hasX(r)&&r.l_ex==null)fl.push('Sin DEPTH (en perforación o no cargado)');
  if(stL==='FUERA DE TOLERANCIA')fl.push('Longitud '+sg(dL,1)+' m ('+sg(dLp,1)+' %)');
  let dic;
  if(st==='NO ENCONTRADO')dic=(!hasX(r)&&hasL(r))?'PENDIENTE':'SIN PROGRAMA';
  else if(st==='DESVIADO DEL PLAN')dic='NO CONFORME';
  else dic=fl.length?'OBSERVADO':'CONFORME';
  const dic0=dic;if(dic!=='CONFORME'&&hasSx(r.ddh))dic=SUSL;
  return Object.assign({},r,{dE,dN,dZ,e2:(dE==null||dN==null)?null:Math.hypot(dE,dN),e3:ok3?Math.hypot(dE,dN,dZ):null,st,why,cause,mag:ok3?mx(dE,dN,dZ):null,
    dL,dLp,stL,flags:fl,obs:fl.join(' · '),dic,dic0,sxt:(SUST[r.ddh]||{}).txt||''});});}
/* diagnóstico de error de copiado */
function digitDiag(a,b,d){const sa=a.toFixed(d),sb=b.toFixed(d);if(sa===sb)return '';if(sa.length!==sb.length)return 'dígito faltante o sobrante';
  const df=[];for(let i=0;i<sa.length;i++)if(sa[i]!==sb[i])df.push(i);
  if(df.length===1)return 'un dígito distinto (tipeo)';
  if(df.length===2&&df[1]===df[0]+1&&sa[df[0]]===sb[df[1]]&&sa[df[1]]===sb[df[0]])return 'dígitos transpuestos';
  if(Math.round(a)===Math.round(b))return 'diferencia en decimales';return '';}
const COLLARS=(()=>{const m={};D.pdf.forEach(r=>{if(r.e_col!=null&&r.n_col!=null&&!m[r.ddh])m[r.ddh]=[r.e_col,r.n_col];});return Object.entries(m);})();
function copyDiag(r,dE,dN,dZ){
  if(Math.abs(r.e_pdf-r.n_col)<1&&Math.abs(r.n_pdf-r.e_col)<1)return 'Este y Norte intercambiados';
  const lim=Math.max(5*S.tol1,.5);const o=COLLARS.find(c=>c[0]!==r.ddh&&Math.hypot(c[1][0]-r.e_pdf,c[1][1]-r.n_pdf)<=lim);
  if(o)return 'Coordenadas del collar '+o[0]+' (ID cruzado)';
  const p=[];[['E',r.e_pdf,r.e_col,dE],['N',r.n_pdf,r.n_col,dN],['Z',r.z_pdf,r.z_col,dZ]].forEach(a=>{if(Math.abs(a[3])>S.tol1+EPS){const t=digitDiag(a[1],a[2],S.dec);p.push(a[0]+': '+(t||sg(a[3],S.dec)+' m'));}});
  return p.join(' · ');}
const diagType=s=>!s?'':(s.includes('intercambiados')?'E/N intercambiados':(s.includes('ID cruzado')?'ID cruzado':(s.includes('transpuestos')?'Dígitos transpuestos':(s.includes('un dígito')?'Un dígito distinto':(s.includes('faltante')?'Dígito faltante/sobrante':(s.includes('decimales')?'Decimales':'Diferencia numérica'))))));
function calc1(){return D.pdf.map(r=>{
  const dE=dif(r.e_pdf,r.e_col,S.dec),dN=dif(r.n_pdf,r.n_col,S.dec),dZ=dif(r.z_pdf,r.z_col,S.dec);
  const ok3=dE!=null&&dN!=null&&dZ!=null;let st,why='';
  let diag='';
  if(!ok3){st='NO ENCONTRADO';why=!hasP(r)?(r.file?'Certificado ilegible o sin coordenadas':'Collar sin certificado'):'Certificado sin collar en el collar master';}
  else if(Math.abs(dE)<=S.tol1+EPS&&Math.abs(dN)<=S.tol1+EPS&&Math.abs(dZ)<=S.tol1+EPS)st='OK';
  else{st='FUERA DE RANGO';why=exceed(dE,dN,dZ,S.tol1,['ΔE','ΔN','ΔCota']);diag=copyDiag(r,dE,dN,dZ);}
  const st0=st;if(st!=='OK'&&hasSx(r.ddh))st=SUSL;
  return Object.assign({},r,{dE,dN,dZ,e2:(dE==null||dN==null)?null:Math.hypot(dE,dN),st,st0,why,diag,dtype:diagType(diag),mag:ok3?mx(dE,dN,dZ):null,dic0:st0,sxt:(SUST[r.ddh]||{}).txt||''});});}
function calc3(){return D.lect.map(r=>Object.assign({},r,{st:String(r.lect||'').startsWith('OK')?'OK':'NO ENCONTRADO'}));}
const SEVO={Alta:0,Media:1,Info:2};
const INTEG=D.integ.map((r,i)=>({_o:SEVO[r.Severidad]*1e4+i,sev:r.Severidad,st:r.Severidad,ctrl:r.Control,ddh:r.Sondaje,det:r.Detalle}));
const vals=(rows,k)=>rows.map(r=>r[k]).filter(v=>v!=null);
const maxAbs=a=>a.length?Math.max.apply(null,a.map(Math.abs)):null;
const mean=a=>a.length?a.reduce((x,y)=>x+y,0)/a.length:null;
const pc=(a,b)=>b>0?100*a/b:null;
const fp=v=>v==null?'N/D':v.toFixed(1)+'%';
const sem=p=>p==null?'na':(p>=95?'good':(p>=80?'warn':'bad'));
const SEMTXT={good:'CONFORME',warn:'CON OBSERVACIONES',bad:'CRÍTICO',na:'SIN DATOS'};
const SEMCOL={good:C.ok,warn:C.warn,bad:C.bad,na:C.mute};
const lst=(a,n)=>a.slice(0,n).join(', ')+(a.length>n?' y '+(a.length-n)+' más':'');
const kpi=(l,v,s,k,p)=>`<div class="kpi ${k||''}"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s||''}</div>${p!=null?`<div class="bar"><i style="width:${Math.min(100,Math.max(0,p))}%;background:currentColor"></i></div>`:''}</div>`;

/* ================= GRÁFICOS (tema oscuro) ================= */
const TT=t=>(typeof t==='string')?{text:t,font:{color:'#9fbfe0',size:11}}:t;
const AX=o=>{o=Object.assign({},o||{});if(o.title!=null)o.title=TT(o.title);return Object.assign({gridcolor:C.grid,zerolinecolor:C.zero,linecolor:'rgba(56,189,248,.25)',tickfont:{size:10,color:'#9fbfe0',family:'JetBrains Mono'}},o);};
const lay=o=>{const b={margin:{l:58,r:22,t:24,b:80},paper_bgcolor:'rgba(0,0,0,0)',plot_bgcolor:'rgba(2,10,24,.55)',
  font:{family:'Rajdhani,Segoe UI,sans-serif',size:13,color:C.ink},showlegend:false,hoverlabel:{bgcolor:'#06142a',bordercolor:C.cy,font:{family:'JetBrains Mono',size:11,color:'#eaf6ff'}},
  legend:{font:{color:'#cfe6ff',size:12}},xaxis:AX({tickangle:-60}),yaxis:AX()};
  o=o||{};if(o.xaxis)o.xaxis=AX(o.xaxis);if(o.yaxis)o.yaxis=AX(o.yaxis);return Object.assign(b,o);};
function draw(id,data,layout,click){const gd=$(id);Plotly.react(gd,data,layout,id.indexOf('ex-')===0?Object.assign({},CFG,{displayModeBar:false}):CFG);
  if(gd.removeAllListeners)gd.removeAllListeners('plotly_click');if(click&&gd.on)gd.on('plotly_click',click);}
const clickFocus=e=>{const p=e.points[0];if(p.data&&p.data.legendgroup==='topo')return;const id=p.customdata||p.x;S.focus=(S.focus===id)?null:id;update();};
const hline=(y,dash,col)=>({type:'line',xref:'paper',x0:0,x1:1,y0:y,y1:y,line:{color:col||C.bad,width:1.5,dash:dash||'dot'}});
function emptyChart(id,msg){draw(id,[],{margin:{l:10,r:10,t:10,b:10},paper_bgcolor:'rgba(0,0,0,0)',plot_bgcolor:'rgba(0,0,0,0)',xaxis:{visible:false},yaxis:{visible:false},
  annotations:[{text:msg,showarrow:false,font:{size:15,color:C.mute,family:'Rajdhani'},xref:'paper',yref:'paper',x:.5,y:.5}]});}
/* errores gruesos (> 1 000 m, p. ej. E/N intercambiados) no deben aplastar la escala: se recortan y se rotulan */
const GROSS=1000;
const robMax=a=>{const ok=a.filter(v=>Math.abs(v)<GROSS);return ok.length?maxAbs(ok):(a.length?Math.min(maxAbs(a),GROSS):0);};
const clipNotes=(rr,key,R,xk)=>rr.filter(r=>Math.abs(r[key])>R).map(r=>({x:r[xk||'ddh'],y:Math.sign(r[key])*R,yshift:Math.sign(r[key])*-12,showarrow:false,
  text:(r[key]>0?'▲ ':'▼ ')+sg(r[key],1),font:{color:'#fff',size:10,family:'JetBrains Mono'},bgcolor:'rgba(255,77,109,.85)',borderpad:2}));
function barChart(id,rows,key,unit,tol,stk){
  const rr=rows.filter(r=>r[key]!=null);if(!rr.length){emptyChart(id,'Sin datos');return;}
  const R=Math.max(tol*1.3,(robMax(rr.map(r=>r[key]))||0)*1.15)||1;stk=stk||'st';
  draw(id,[{type:'bar',x:rr.map(r=>r.ddh),y:rr.map(r=>r[key]),customdata:rr.map(r=>r.ddh),
    marker:{color:rr.map(r=>colOf(r[stk])),opacity:.9,line:{width:rr.map(r=>S.focus===r.ddh?2.5:0),color:'#fff'}},hovertemplate:'<b>%{x}</b><br>%{y} '+unit+'<extra></extra>'}],
    lay({xaxis:{type:'category',tickangle:-60,tickfont:{size:9}},yaxis:{title:unit,range:[-R,R]},shapes:[hline(tol),hline(-tol)],
      annotations:[{xref:'paper',x:1,y:tol,text:'+'+tol,showarrow:false,xanchor:'right',yshift:10,font:{color:C.bad,size:11}},{xref:'paper',x:1,y:-tol,text:'−'+tol,showarrow:false,xanchor:'right',yshift:-10,font:{color:C.bad,size:11}}].concat(clipNotes(rr,key,R))}),clickFocus);}
function errChart(id,rows,lines,yt,stk){
  const rr=rows.filter(r=>r.e2!=null).sort((a,b)=>b.e2-a.e2);if(!rr.length){emptyChart(id,'Sin datos');return;}stk=stk||'st';
  const Ry=Math.max((robMax(rr.map(r=>r.e2))||0)*1.15,Math.max.apply(null,lines.map(l=>l.y*1.3)),0.01);
  draw(id,[{type:'bar',x:rr.map(r=>r.ddh),y:rr.map(r=>r.e2),customdata:rr.map(r=>r.ddh),marker:{color:rr.map(r=>colOf(r[stk])),line:{width:rr.map(r=>S.focus===r.ddh?2.5:0),color:'#fff'}},
    hovertemplate:'<b>%{x}</b><br>%{y:.2f} m<extra></extra>'}],
    lay({xaxis:{type:'category',tickangle:-60,tickfont:{size:9}},yaxis:{title:yt,range:[0,Ry]},shapes:lines.map(l=>hline(l.y,l.dash)),
      annotations:lines.map(l=>({xref:'paper',x:1,y:l.y,text:l.t,showarrow:false,xanchor:'right',yshift:10,font:{color:C.bad,size:11}})).concat(clipNotes(rr,'e2',Ry))}),clickFocus);}
function scatter2D(id,rows,tol){
  const rr=rows.filter(r=>r.dE!=null&&r.dN!=null);if(!rr.length){emptyChart(id,'Sin datos');return;}const data=[];
  [['good','Conformes',C.ok],['bad','Fuera de tolerancia',C.bad]].forEach(g=>{const s=rr.filter(r=>cls(r.st)===g[0]);
    data.push({type:'scatter',mode:'markers',name:g[1],x:s.map(r=>r.dE),y:s.map(r=>r.dN),customdata:s.map(r=>r.ddh),
      text:s.map(r=>`<b>${r.ddh}</b>${r.plat!==undefined?' · '+(r.plat||'—'):''}<br>ΔE ${fmt(r.dE,S.dec)} · ΔN ${fmt(r.dN,S.dec)} · ΔZ ${fmt(r.dZ,S.dec)}<br>2D ${fmt(r.e2,2)} m`),
      hovertemplate:'%{text}<extra></extra>',marker:{size:10,color:g[2],line:{width:1,color:'#020a16'}}});});
  const f=rr.find(r=>r.ddh===S.focus);if(f)data.push({type:'scatter',mode:'markers',x:[f.dE],y:[f.dN],hoverinfo:'skip',showlegend:false,marker:{size:24,symbol:'circle-open',color:'#fff',line:{width:2.5}}});
  const ext=Math.max(tol*1.3,(robMax(rr.map(r=>r.dE).concat(rr.map(r=>r.dN)))||0)*1.15)||1;const nOut=rr.filter(r=>Math.abs(r.dE)>ext||Math.abs(r.dN)>ext).length;
  draw(id,data,lay({showlegend:true,legend:{orientation:'h',y:-0.15,font:{color:'#cfe6ff'}},margin:{l:58,r:22,t:16,b:70},
    xaxis:{title:'Δ Este (m)',range:[-ext,ext],tickangle:0,tickfont:{size:10}},yaxis:{title:'Δ Norte (m)',range:[-ext,ext],scaleanchor:'x',scaleratio:1},
    annotations:nOut?[{xref:'paper',yref:'paper',x:.01,y:.99,xanchor:'left',showarrow:false,text:nOut+' punto(s) fuera de escala (error grueso) · ver tabla',font:{color:C.bad,size:11}}]:[],shapes:[{type:'rect',x0:-tol,x1:tol,y0:-tol,y1:tol,line:{color:C.bad,dash:'dot',width:1.8}},{type:'circle',x0:-tol,x1:tol,y0:-tol,y1:tol,line:{color:C.org,dash:'dash',width:1.4}}]}),clickFocus);}
/* ---------- topografía DXF ---------- */
const TOPO_STOPS=[[0,[11,61,145]],[.25,[21,101,192]],[.5,[34,211,238]],[.7,[94,234,212]],[.85,[255,209,102]],[1,[255,122,26]]];
function topoRGB(t){t=Math.max(0,Math.min(1,t));for(let i=1;i<TOPO_STOPS.length;i++){const a=TOPO_STOPS[i-1],b=TOPO_STOPS[i];if(t<=b[0]){const f=(t-a[0])/(b[0]-a[0]||1);
  return a[1].map((v,k)=>Math.round(v+(b[1][k]-v)*f));}}return TOPO_STOPS[TOPO_STOPS.length-1][1];}
function topoTraces(is3d){const T=D.topo;if(!T||!S.showTopo)return [];const nb=12,span=(T.zmax-T.zmin)||1,out=[];
  const mk=()=>Array.from({length:nb},()=>({x:[],y:[],z:[]}));const mi=mk(),mj=mk();
  T.lines.forEach(l=>{const b=Math.min(nb-1,Math.max(0,Math.floor((l.z-T.zmin)/span*nb)));const B=(l.mj?mj:mi)[b];
    for(let i=0;i<l.x.length;i++){B.x.push(l.x[i]);B.y.push(l.y[i]);B.z.push(l.zs?l.zs[i]:l.z);}B.x.push(null);B.y.push(null);B.z.push(null);});
  let first=true;
  [[mi,is3d?.35:.42,is3d?1.5:.7],[mj,is3d?.7:.85,is3d?2.5:1.5]].forEach(([bins,al,w])=>bins.forEach((B,i)=>{if(!B.x.length)return;
    const c=topoRGB((i+.5)/nb),col=`rgba(${c[0]},${c[1]},${c[2]},${al})`;
    const tr={mode:'lines',x:B.x,y:B.y,line:{color:col,width:w},legendgroup:'topo',name:'Topografía (DXF)',showlegend:first,
      customdata:B.z,hovertemplate:'Topografía · cota %{customdata:.0f} m<extra></extra>'};
    if(is3d){tr.type='scatter3d';tr.z=B.z;tr.hovertemplate='Topografía · cota %{z:.0f} m<extra></extra>';delete tr.customdata;}else tr.type='scatter';
    out.push(tr);first=false;}));
  if(!is3d){const l0=T.lines[0];out.push({type:'scatter',mode:'markers',x:[l0.x[0]],y:[l0.y[0]],hoverinfo:'skip',showlegend:false,legendgroup:'topo',
    marker:{size:1,opacity:0,color:[T.zmin,T.zmax],cmin:T.zmin,cmax:T.zmax,colorscale:TOPO_STOPS.map(s=>[s[0],`rgb(${s[1].join(',')})`]),showscale:true,
      colorbar:{title:{text:'Cota (m)',font:{color:'#9fbfe0',size:11}},tickfont:{color:'#9fbfe0',size:10,family:'JetBrains Mono'},thickness:10,len:.6,x:1.01,outlinewidth:0}}});}
  return out;}
function XR(rows,k){const v=[];rows.forEach(r=>{if(r[k+'_ex']!=null)v.push(r[k+'_ex']);if(r[k+'_pl']!=null)v.push(r[k+'_pl']);});
  D.pend.forEach(p=>{if(p[k]!=null)v.push(p[k]);});if(!v.length)return undefined;const a=Math.min.apply(null,v),b=Math.max.apply(null,v),m=Math.max(60,(b-a)*.06);return [a-m,b+m];}
function mapChart(id,rows){
  const rr=rows.filter(r=>r.e_ex!=null&&r.e_pl!=null&&r.n_ex!=null&&r.n_pl!=null);const data=topoTraces(false);
  [['good',C.ok,1],['bad',C.bad,2],['warn',C.warn,1.2]].forEach(g=>{const s=rr.filter(r=>cls(r.dic)===g[0]);const x=[],y=[];
    s.forEach(r=>{x.push(r.e_pl,r.e_ex,null);y.push(r.n_pl,r.n_ex,null);});data.push({type:'scatter',mode:'lines',x,y,hoverinfo:'skip',showlegend:false,line:{color:g[1],width:g[2]}});});
  if(D.pend.length)data.push({type:'scatter',mode:'markers',name:'Plataforma pendiente',x:D.pend.map(p=>p.e),y:D.pend.map(p=>p.n),
    text:D.pend.map(p=>`<b>${p.plat||'—'}</b> (sin DDHID)<br>E ${fmt(p.e,0)} · N ${fmt(p.n,0)} · Z ${fmt(p.z,0)}<br>${fmt(p.l,1)} m programados`),hovertemplate:'%{text}<extra></extra>',
    marker:{symbol:'square-open',size:9,color:C.info,line:{width:1.5}}});
  const pl=rows.filter(r=>r.e_pl!=null&&r.n_pl!=null);
  data.push({type:'scatter',mode:'markers',name:'Programado',x:pl.map(r=>r.e_pl),y:pl.map(r=>r.n_pl),customdata:pl.map(r=>r.ddh),
    text:pl.map(r=>`<b>${r.ddh}</b> (programado)<br>Plataforma ${r.plat||'—'}<br>E ${fmt(r.e_pl,1)} · N ${fmt(r.n_pl,1)} · Z ${fmt(r.z_pl,1)}`),hovertemplate:'%{text}<extra></extra>',
    marker:{symbol:'diamond-open',size:9,color:'#9fbfe0',line:{width:1.4}}});
  const ex=rows.filter(r=>r.e_ex!=null&&r.n_ex!=null);
  data.push({type:'scatter',mode:'markers+text',name:'Ejecutado',x:ex.map(r=>r.e_ex),y:ex.map(r=>r.n_ex),customdata:ex.map(r=>r.ddh),
    text:ex.map(r=>(cls(r.dic)==='bad'||S.focus===r.ddh)?r.ddh:''),textposition:'top center',textfont:{size:10,color:'#eaf6ff',family:'JetBrains Mono'},
    hovertext:ex.map(r=>`<b>${r.ddh}</b> · ${r.dic}<br>Plataforma ${r.plat||'—'}<br>ΔE ${fmt(r.dE,S.dec)} · ΔN ${fmt(r.dN,S.dec)} · ΔZ ${fmt(r.dZ,S.dec)}<br>2D ${fmt(r.e2,2)} m`),hovertemplate:'%{hovertext}<extra></extra>',
    marker:{size:ex.map(r=>S.focus===r.ddh?16:9),color:ex.map(r=>colOf(r.dic)),line:{width:ex.map(r=>S.focus===r.ddh?2.5:.8),color:ex.map(r=>S.focus===r.ddh?'#fff':'#020a16')}}});
  draw(id,data,lay({showlegend:true,legend:{orientation:'h',y:-0.08},margin:{l:78,r:20,t:16,b:60},
    xaxis:{title:'Este (m)',tickangle:0,tickformat:'d',range:XR(rows,'e')},yaxis:{title:'Norte (m)',scaleanchor:'x',scaleratio:1,tickformat:'d',range:XR(rows,'n')},hovermode:'closest'}),clickFocus);}
function donut(id,labels,values,colors,center){
  if(values.reduce((a,b)=>a+b,0)===0){emptyChart(id,'Sin datos');return;}
  draw(id,[{type:'pie',hole:.64,sort:false,values,labels,marker:{colors,line:{color:'#020a16',width:2}},textinfo:'value',textfont:{size:13,color:'#020a16',family:'JetBrains Mono'},hovertemplate:'%{label}: %{value}<extra></extra>'}],
    {margin:{l:6,r:6,t:6,b:6},paper_bgcolor:'rgba(0,0,0,0)',showlegend:true,legend:{orientation:'h',y:-0.05,font:{size:11.5,color:'#cfe6ff'}},
     annotations:[{text:center,showarrow:false,font:{size:15,color:'#eaf6ff',family:'Orbitron'}}]});}
function view3D(id,rows){
  const data=topoTraces(true);const tr=(e,n,z,L,dip,az)=>{dip=(dip==null?-90:dip)*Math.PI/180;az=(az||0)*Math.PI/180;const h=Math.cos(dip);
    return [e+L*h*Math.sin(az),n+L*h*Math.cos(az),z+L*Math.sin(dip)];};
  const px=[],py=[],pz=[];rows.filter(hasL).forEach(r=>{const L=r.l_pl||0;const p=tr(r.e_pl,r.n_pl,r.z_pl,L,r.dip,r.az);px.push(r.e_pl,p[0],null);py.push(r.n_pl,p[1],null);pz.push(r.z_pl,p[2],null);});
  data.push({type:'scatter3d',mode:'lines',name:'Traza programada',x:px,y:py,z:pz,line:{color:'rgba(159,191,224,.45)',width:3,dash:'dash'},hoverinfo:'skip'});
  [['good',C.ok,'Ejec. conforme'],['warn',C.warn,'Ejec. observado'],['bad',C.bad,'Ejec. no conforme / sin programa']].forEach(g=>{
    const s=rows.filter(r=>hasX(r)&&cls(r.dic)===g[0]);const x=[],y=[],z=[];
    s.forEach(r=>{const L=r.l_ex||0;const p=tr(r.e_ex,r.n_ex,r.z_ex,L,r.dip,r.az);x.push(r.e_ex,p[0],null);y.push(r.n_ex,p[1],null);z.push(r.z_ex,p[2],null);});
    data.push({type:'scatter3d',mode:'lines',name:g[2]+' (traza)',x,y,z,line:{color:g[1],width:5},hoverinfo:'skip',showlegend:false});
    data.push({type:'scatter3d',mode:'markers',name:g[2],x:s.map(r=>r.e_ex),y:s.map(r=>r.n_ex),z:s.map(r=>r.z_ex),
      text:s.map(r=>`<b>${r.ddh}</b> · ${r.dic}<br>${r.plat||'—'} · DEPTH ${fmt(r.l_ex,1)} m<br>Δ2D ${fmt(r.e2,2)} m · ΔZ ${fmt(r.dZ,2)} m`),hovertemplate:'%{text}<extra></extra>',
      marker:{size:4.5,color:g[1],line:{width:0}}});});
  const pl=rows.filter(hasL);
  data.push({type:'scatter3d',mode:'markers',name:'Collar programado',x:pl.map(r=>r.e_pl),y:pl.map(r=>r.n_pl),z:pl.map(r=>r.z_pl),text:pl.map(r=>`<b>${r.ddh}</b> (programado) · ${r.plat}`),hovertemplate:'%{text}<extra></extra>',
    marker:{size:3.5,symbol:'diamond',color:'#9fbfe0'}});
  if(D.pend.length)data.push({type:'scatter3d',mode:'markers',name:'Plataforma pendiente',x:D.pend.map(p=>p.e),y:D.pend.map(p=>p.n),z:D.pend.map(p=>p.z),
    text:D.pend.map(p=>`<b>${p.plat}</b> (sin DDHID)`),hovertemplate:'%{text}<extra></extra>',marker:{size:4,symbol:'square-open',color:C.info}});
  const ax=t=>({title:TT(t),backgroundcolor:'rgba(2,10,24,.6)',gridcolor:'rgba(56,189,248,.14)',zerolinecolor:'rgba(56,189,248,.2)',showbackground:true,color:'#9fbfe0',tickfont:{size:9,family:'JetBrains Mono'}});
  draw(id,data,{margin:{l:0,r:0,t:0,b:0},paper_bgcolor:'rgba(0,0,0,0)',font:{family:'Rajdhani',color:C.ink},legend:{orientation:'h',y:0.02,font:{color:'#cfe6ff'}},
    hoverlabel:{bgcolor:'#06142a',bordercolor:C.cy,font:{family:'JetBrains Mono',size:11,color:'#eaf6ff'}},
    scene:{xaxis:ax('Este'),yaxis:ax('Norte'),zaxis:ax('Elevación'),aspectmode:'data',camera:{eye:{x:1.5,y:-1.5,z:.9}}}});}

/* ================= TABLAS ================= */
const COLS={
 t2:()=>[{k:'_sx',l:'✔ Sust.',t:'chk'},{k:'ddh',l:'DDH_ID',t:'s'},{k:'plat',l:'PLAT',t:'s'},{k:'e_ex',l:'EAST ejec',t:'c'},{k:'e_pl',l:'ESTE prog',t:'c'},{k:'dE',l:'ΔE',t:'d'},
  {k:'n_ex',l:'NORTH ejec',t:'c'},{k:'n_pl',l:'NORTE prog',t:'c'},{k:'dN',l:'ΔN',t:'d'},{k:'z_ex',l:'RL ejec',t:'c'},{k:'z_pl',l:'ELEV prog',t:'c'},{k:'dZ',l:'ΔZ',t:'d'},
  {k:'e2',l:'Δ2D',t:'e'},{k:'e3',l:'Δ3D',t:'e'},{k:'st',l:'Coordenadas',t:'st'},{k:'dic',l:'Dictamen',t:'st'},{k:'_ob',l:'Motivo / observaciones',t:'w'},{k:'sxt',l:'Sustento',t:'sxt'}],
 t4:()=>[{k:'_sx',l:'✔ Sust.',t:'chk'},{k:'ddh',l:'DDH_ID',t:'s'},{k:'plat',l:'PLAT',t:'s'},{k:'l_pl',l:'LENGTH prog (m)',t:'m'},{k:'l_ex',l:'DEPTH ejec (m)',t:'m'},{k:'dL',l:'ΔL (m)',t:'m'},{k:'dLp',l:'ΔL (%)',t:'p'},{k:'stL',l:'Estado',t:'st'},{k:'sxt',l:'Sustento',t:'sxt'}],
 t1:()=>[{k:'_sx',l:'✔ Sust.',t:'chk'},{k:'ddh',l:'DDH_ID',t:'s'},{k:'file',l:'Archivo',t:'s'},{k:'datum',l:'DATUM',t:'s'},{k:'zona',l:'ZONA',t:'s'},{k:'e_pdf',l:'ESTE cert.',t:'c'},{k:'e_col',l:'EAST collar',t:'c'},{k:'dE',l:'ΔE',t:'d'},
  {k:'n_pdf',l:'NORTE cert.',t:'c'},{k:'n_col',l:'NORTH collar',t:'c'},{k:'dN',l:'ΔN',t:'d'},{k:'z_pdf',l:'COTA cert.',t:'c'},{k:'z_col',l:'RL collar',t:'c'},{k:'dZ',l:'ΔZ',t:'d'},
  {k:'e2',l:'Error 2D',t:'e'},{k:'st',l:'Estado',t:'st'},{k:'why',l:'Motivo',t:'w'},{k:'diag',l:'Diagnóstico de copiado',t:'w'},{k:'sxt',l:'Sustento',t:'sxt'}],
 t3:()=>[{k:'file',l:'Archivo',t:'s'},{k:'ddh',l:'Sondaje',t:'s'},{k:'lect',l:'Lectura',t:'s'},{k:'st',l:'Estado',t:'st'}],
 t5:()=>[{k:'sev',l:'Severidad',t:'st'},{k:'ctrl',l:'Control',t:'s'},{k:'ddh',l:'Sondaje / plataforma',t:'s'},{k:'det',l:'Detalle',t:'w'}]};
const TB={t2:{rows:()=>S.r2,tol:()=>S.tol2,name:'Ejecutado_vs_Programado',fk:'dic',rk:'dic'},t4:{rows:()=>S.r2.filter(r=>r.l_pl!=null||r.l_ex!=null).map(r=>Object.assign({},r,{stL:(r.stL!=='OK'&&hasSx(r.ddh))?SUSL:r.stL,dic0:r.stL})),tol:()=>S.tolL,name:'Longitud',fk:'stL',rk:'stL'},
  t1:{rows:()=>S.r1,tol:()=>S.tol1,name:'Ejecutado_vs_Certificados',fk:'st',rk:'st'},t3:{rows:()=>S.r3,tol:()=>0,name:'Lectura',fk:'st',rk:'st'},t5:{rows:()=>INTEG,tol:()=>0,name:'Integridad',fk:'sev',rk:'sev'}};
const sxOk=r=>['CONFORME','OK','DENTRO DE PLAN'].includes(r.dic0)&&!hasSx(r.ddh);
const sxChk=r=>`<td class="sxc"><input type="checkbox" class="sx-chk" data-id="${esc(r.ddh)}" ${hasSx(r.ddh)?'checked':''} ${sxOk(r)?'disabled title="Ya conforme"':'title="Marcar conforme con sustento"'}></td>`;
const sxTxt=r=>hasSx(r.ddh)?`<td class="sxt"><input type="text" class="sx-txt ${(SUST[r.ddh].txt||'').trim()?'':'empty'}" data-id="${esc(r.ddh)}" value="${esc(SUST[r.ddh].txt||'').replace(/"/g,'&quot;')}" placeholder="Detalle el sustento (memo, correo, informe…)"></td>`:'<td class="s" style="color:#4f6f93">—</td>';
function cell(c,r,tol){const v=r[c.k];
  if(c.t==='chk')return sxChk(r);
  if(c.t==='sxt')return sxTxt(r);
  if(c.t==='s')return `<td class="s">${esc(v)}</td>`;
  if(c.t==='w')return `<td class="s wrap">${esc(v)}</td>`;
  if(c.t==='c')return `<td>${fmt(v,S.dec)}</td>`;
  if(c.t==='m')return `<td>${fmt(v,2)}</td>`;
  if(c.t==='p')return `<td class="${v!=null&&Math.abs(v)>tol+EPS?'x':''}">${v==null?'—':sg(v,1)}</td>`;
  if(c.t==='d')return `<td class="${v!=null&&Math.abs(v)>tol+EPS?'x':''}">${fmt(v,S.dec)}</td>`;
  if(c.t==='e')return `<td>${fmt(v,2)}</td>`;
  return `<td class="s">${v==null?'':`<span class="badge ${cls(v)}">${esc(v)}</span>`}</td>`;}
function renderTbl(id){const T=TB[id],st=S[id],cols=COLS[id](),tol=T.tol();
  let rows=T.rows().map(r=>Object.assign({},r,{_ob:[r.why,r.obs].filter(Boolean).join(' · ')}));const q=st.q.toLowerCase();
  if(q)rows=rows.filter(r=>[r.ddh,r.file,r.plat,r.ctrl,r.det,r.idp].join(' ').toLowerCase().includes(q));
  if(st.f)rows=rows.filter(r=>r[T.fk]===st.f);
  rows.sort((a,b)=>{const x=a[st.k],y=b[st.k];if(x==null&&y==null)return 0;if(x==null)return 1;if(y==null)return -1;return (typeof x==='number'&&typeof y==='number'?x-y:nat(x,y))*st.d;});
  const head='<thead><tr>'+cols.map(c=>`<th class="${['s','st','w','chk','sxt'].includes(c.t)?'s':''}" data-k="${c.k}">${c.l}${st.k===c.k?(st.d>0?' ▲':' ▼'):''}</th>`).join('')+'</tr></thead>';
  const body='<tbody>'+rows.map(r=>`<tr class="row ${cls(r[T.rk])} ${S.focus===r.ddh?'sel':''}" data-id="${esc(r.ddh)}">${cols.map(c=>cell(c,r,tol)).join('')}</tr>`).join('')+'</tbody>';
  $(id).innerHTML=head+body;$('c'+id.slice(1)).textContent=rows.length+' de '+T.rows().length+' registros';T.view=rows;}
function exportCsv(id){const cols=COLS[id](),T=TB[id];if(!T.view)renderTbl(id);
  const q=v=>{v=v==null?'':String(v);return /[",\n;]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v;};
  const lines=[cols.map(c=>c.l).join(',')].concat(T.view.map(r=>cols.map(c=>{const v=c.t==='chk'?(hasSx(r.ddh)?'SI':''):r[c.k];return q((c.t==='c'||c.t==='d')?fmt(v,S.dec).replace('—',''):(['e','m','p'].includes(c.t)?fmt(v,2).replace('—',''):v));}).join(',')));
  const blob=new Blob(['\ufeff'+lines.join('\n')],{type:'text/csv;charset=utf-8'});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=T.name+'.csv';a.click();}

/* ================= CENTRO DE CONTROL ================= */
function model(){
  const r2=S.r2,r1=S.r1;const by=k=>r2.filter(r=>r.dic===k);
  const prog=r2.filter(hasL),exec=r2.filter(hasX),comp=r2.filter(r=>hasL(r)&&hasX(r));
  const sus=by(SUSL),conf=by('CONFORME'),obs=by('OBSERVADO'),nc=by('NO CONFORME'),pend=by('PENDIENTE'),sinp=by('SIN PROGRAMA');
  const inPlan=comp.filter(r=>r.st==='DENTRO DE PLAN').length;
  const lenEv=comp.filter(r=>r.stL!=='SIN DATO'),lenOk=lenEv.filter(r=>r.stL==='OK'),lenBad=lenEv.filter(r=>r.stL!=='OK');
  const noDepth=exec.filter(r=>r.l_ex==null);
  const cause={H:0,Z:0,HZ:0};nc.forEach(r=>{cause[r.cause]++;});
  const plt=comp.filter(r=>r.flags.some(f=>f.startsWith('Más cercano')));
  const fixed=r2.filter(r=>r.fix);
  const iA=INTEG.filter(r=>r.sev==='Alta'),iM=INTEG.filter(r=>r.sev==='Media');
  const M={r2,prog,exec,comp,conf,sus,obs,nc,pend,sinp,inPlan,lenEv,lenOk,lenBad,noDepth,cause,plt,fixed,iA,iM,
    pPlan:pc(inPlan,comp.length),pLen:pc(lenOk.length,lenEv.length),pCov:pc(comp.length,prog.length),pConf:pc(conf.length,comp.length)};
  if(D.meta.has_cert){const cc=r1.filter(hasC),wc=cc.filter(hasP),c1g=r1.filter(r=>r.st==='OK'||r.st===SUSL).length,c1b=r1.filter(r=>r.st==='FUERA DE RANGO');
    Object.assign(M,{cert:{cc,wc,good:c1g,bad:c1b,cov:pc(wc.length,cc.length),conf:pc(c1g,c1g+c1b.length)}});}
  return M;}
const axisOf=r=>{const a=[['ΔE',Math.abs(r.dE)],['ΔN',Math.abs(r.dN)],['ΔZ',Math.abs(r.dZ)]];a.sort((x,y)=>y[1]-x[1]);return a[0][0];};
function findings(M){const L=[];
  const nsx=Object.keys(SUST).length;if(nsx)L.push(`<b>${nsx}</b> DDH aceptado(s) como <b>conforme con sustento</b>`+(Object.values(SUST).some(x=>!(x.txt||'').trim())?' — hay marcas sin detalle del sustento.':'.'));
  L.push(`El programa tiene <b>${M.prog.length}</b> sondajes con DDHID y <b>${D.pend.length}</b> plataformas sin DDHID; el collar master registra <b>${M.exec.length}</b> sondajes ejecutados (cobertura del programa ${fp(M.pCov)}).`);
  if(M.comp.length)L.push(`Coordenadas: <b>${M.inPlan}</b> de <b>${M.comp.length}</b> collares (${fp(M.pPlan)}) dentro de ±${S.tol2} m del programa; <b>${M.nc.length}</b> desviados`+(M.nc.length?` (${M.cause.H} solo E/N, ${M.cause.Z} solo cota, ${M.cause.HZ} ambos).`:'.'));
  if(M.nc.length){const t=M.nc.slice().sort((a,b)=>b.mag-a.mag)[0];L.push(`Mayor desvío: <b>${t.ddh}</b> (${t.plat||'—'}) con ${t.mag.toFixed(1)} m en ${axisOf(t)}.`);}
  if(M.lenEv.length)L.push(`Longitud: <b>${M.lenOk.length}</b> de <b>${M.lenEv.length}</b> sondajes dentro de ±${S.tolL}% de lo programado`+(M.lenBad.length?`; fuera: ${lst(M.lenBad.map(r=>r.ddh+' ('+sg(r.dLp,0)+'%)'),5)}.`:'.'));
  if(M.noDepth.length)L.push(`<b>${M.noDepth.length}</b> collar(es) sin DEPTH (${lst(M.noDepth.map(r=>r.ddh),5)}): en perforación o profundidad final sin cargar.`);
  if(M.plt.length)L.push(`<b>${M.plt.length}</b> collar(es) quedaron más cerca de otra plataforma programada que de la asignada (${lst(M.plt.map(r=>r.ddh),5)}).`);
  if(M.fixed.length)L.push(`ID corregido por similitud: ${M.fixed.map(r=>r.fix).join(', ')}.`);
  if(M.sinp.length)L.push(`<b>${M.sinp.length}</b> collar(es) ejecutados no figuran en el programa (${lst(M.sinp.map(r=>r.ddh),6)}).`);
  if(M.pend.length)L.push(`<b>${M.pend.length}</b> sondaje(s) con DDHID en el programa sin collar en la base (${lst(M.pend.map(r=>r.ddh),6)}).`);
  if(M.cert)L.push(`Control de copiado: <b>${M.cert.good}</b> de <b>${M.cert.good+M.cert.bad.length}</b> collares coinciden con su certificado (±${S.tol1} m); <b>${M.cert.bad.length}</b> con diferencias`+(M.cert.bad.length?` (${lst(M.cert.bad.map(r=>r.ddh+(r.dtype?' · '+r.dtype:'')),4)})`:'')+`; ${M.cert.cc.length-M.cert.wc.length} collar(es) sin certificado.`);
  return L;}
function actions(M){const A=[];
  if(M.cause.Z+M.cause.HZ)A.push(`Verificar la cota programada en <b>${M.cause.Z+M.cause.HZ}</b> sondajes con |ΔZ| &gt; ${S.tol2} m y actualizar el programa con la superficie topográfica vigente.`);
  if(M.cause.H+M.cause.HZ)A.push(`Formalizar el replanteo de <b>${M.cause.H+M.cause.HZ}</b> sondajes desplazados en E/N (acceso, talud, ambiental) y retroalimentar el programa.`);
  if(M.lenBad.length)A.push(`Sustentar la profundidad final de <b>${M.lenBad.length}</b> sondajes fuera de ±${S.tolL}% (extensión o corte anticipado) y actualizar LENGTH del programa.`);
  if(M.noDepth.length)A.push(`Cargar DEPTH final en el collar master para <b>${M.noDepth.length}</b> sondaje(s) al cierre de la perforación.`);
  if(M.fixed.length||M.iA.length)A.push(`Corregir IDs y duplicados en la fuente (${M.fixed.length} ID con error de digitación, ${M.iA.length} hallazgos de severidad alta en integridad).`);
  if(M.sinp.length)A.push(`Incorporar al programa (o corregir el ID) los <b>${M.sinp.length}</b> collares que no figuran en él.`);
  if(M.pend.length||D.pend.length)A.push(`Confirmar el estado de ${M.pend.length} sondajes programados sin collar y ${D.pend.length} plataformas sin DDHID (pendientes o fuera de alcance).`);
  if(M.cert&&M.cert.bad.length)A.push(`Corregir en el collar master los <b>${M.cert.bad.length}</b> collares que no coinciden con su certificado (revisar tipeo, E/N intercambiados o ID cruzado) antes de cargar a la BD.`);
  if(M.cert&&M.cert.cc.length>M.cert.wc.length)A.push(`Solicitar a Topografía los <b>${M.cert.cc.length-M.cert.wc.length}</b> certificados faltantes para cerrar el control de copiado.`);
  if(!A.length)A.push('Sin acciones pendientes: todos los controles están dentro de la meta.');return A;}
function renderExec(){
  const M=model();const g=[sem(M.pPlan),sem(M.pLen)];if(M.cert){g.push(sem(M.cert.conf));}
  const worst=g.includes('bad')?'bad':(g.includes('warn')?'warn':(g.every(x=>x==='na')?'na':'good'));
  $('ex-status').innerHTML=`<div class="dot" style="color:${SEMCOL[worst]}"></div><div><div class="big" style="color:${SEMCOL[worst]}">ESTADO GENERAL · ${SEMTXT[worst]}</div>
    <div class="s">${M.r2.length} sondajes evaluados · ${M.nc.length} no conformes · ${M.obs.length} observados · ${M.sus.length} conformes con sustento · ${INTEG.length} hallazgos de integridad · meta ≥ 95 % · observación 80–95 % · crítico &lt; 80 %</div></div>`;
  $('pill').style.color=SEMCOL[worst];$('pill-t').textContent='VALIDACIÓN COMPLETADA · '+SEMTXT[worst];
  const e2=vals(M.comp,'e2'),dl=vals(M.lenEv,'dLp');
  $('ex-kpis').innerHTML=
    kpi('Sondajes programados',M.prog.length,`+ ${D.pend.length} plataformas sin DDHID`,'cy')+
    kpi('Ejecutados (collar)',M.exec.length,`cobertura del programa ${fp(M.pCov)}`,'cy',M.pCov)+
    kpi('Conformes',M.conf.length+M.sus.length,M.sus.length?`${M.conf.length} en tolerancia · ${M.sus.length} con sustento`:'dentro de tolerancia','good',pc(M.conf.length+M.sus.length,M.comp.length))+
    kpi('Observados',M.obs.length,'longitud / plataforma / ID','warn')+
    kpi('No conformes',M.nc.length,`fuera de ±${S.tol2} m`,'bad')+
    kpi('Pendientes',M.pend.length+D.pend.length,`${M.pend.length} sin collar · ${D.pend.length} sin DDHID`,'info')+
    kpi('Cumplimiento coordenadas',fp(M.pPlan),`${M.inPlan} de ${M.comp.length} · máx 2D ${e2.length?Math.max.apply(null,e2).toFixed(1):'—'} m`,sem(M.pPlan)==='na'?'':sem(M.pPlan),M.pPlan)+
    kpi('Cumplimiento longitud',fp(M.pLen),`${M.lenOk.length} de ${M.lenEv.length} · máx |ΔL| ${dl.length?maxAbs(dl).toFixed(0):'—'} %`,sem(M.pLen)==='na'?'':sem(M.pLen),M.pLen)+
    (M.cert?kpi('Copiado vs certificados',fp(M.cert.conf),`${M.cert.good} de ${M.cert.good+M.cert.bad.length} · cobertura ${fp(M.cert.cov)}`,sem(M.cert.conf)==='na'?'':sem(M.cert.conf),M.cert.conf):'');
  $('ex-find').innerHTML=findings(M).map(t=>`<li>${t}</li>`).join('');
  $('ex-act').innerHTML=actions(M).map(t=>`<li>${t}</li>`).join('');
  donut('ex-dic',['Conforme','Conforme c/ sustento','Observado','No conforme','Pendiente','Sin programa'],[M.conf.length,M.sus.length,M.obs.length,M.nc.length,M.pend.length,M.sinp.length],[C.ok,'#2dd4bf',C.warn,C.bad,C.info,'#ff8fa3'],'<b>'+M.r2.length+'</b><br>SONDAJES');
  const cv=[M.cause.H,M.cause.Z,M.cause.HZ];
  if(cv.reduce((a,b)=>a+b,0)===0)emptyChart('ex-cause','Sin desviaciones fuera de tolerancia ✔');
  else donut('ex-cause',['Solo horizontal (E/N)','Solo cota (Z)','Horizontal y cota'],cv,[C.cy2,C.org,C.bad],'<b>'+M.nc.length+'</b><br>DESVIADOS');
  const top=M.nc.slice().sort((a,b)=>b.mag-a.mag).slice(0,10);
  if(!top.length)emptyChart('ex-top','Sin desviaciones fuera de tolerancia ✔');
  else{const ax=(nm,k,col)=>({type:'bar',orientation:'h',name:nm,y:top.map(r=>r.ddh),x:top.map(r=>Math.abs(r[k])),marker:{color:col},hovertemplate:'<b>%{y}</b><br>'+nm+': %{x:.2f} m<extra></extra>'});
    draw('ex-top',[ax('ΔE','dE',C.cy2),ax('ΔN','dN',C.info),ax('ΔZ','dZ',C.org)],lay({barmode:'group',showlegend:true,legend:{orientation:'h',y:-0.18},margin:{l:96,r:14,t:8,b:56},
      shapes:[{type:'line',yref:'paper',y0:0,y1:1,x0:S.tol2,x1:S.tol2,line:{color:C.bad,width:1.5,dash:'dot'}}],xaxis:{title:'m',tickangle:0},yaxis:{autorange:'reversed',tickfont:{size:10}}}),
      e=>{S.focus=e.points[0].y;setTab('p2');});}
  renderTx(M);}
function renderTx(M){const R=[];
  M.nc.forEach(r=>R.push({pri:'Alta',ddh:r.ddh,plat:r.plat||'—',ctrl:'Ejecutado vs Programa',hall:[r.why,r.obs].filter(Boolean).join(' · '),mag:r.mag,tab:'p2'}));
  M.sinp.forEach(r=>R.push({pri:'Alta',ddh:r.ddh,plat:'—',ctrl:'Fuera de programa',hall:r.why,mag:null,tab:'p2'}));
  if(M.cert)M.cert.bad.forEach(r=>R.push({pri:'Alta',ddh:r.ddh,plat:'—',ctrl:'Collar vs certificado',hall:[r.why,r.diag].filter(Boolean).join(' · '),mag:r.mag,tab:'p1'}));
  M.obs.forEach(r=>R.push({pri:'Media',ddh:r.ddh,plat:r.plat||'—',ctrl:'Observado',hall:r.obs,mag:r.mag,tab:r.stL==='FUERA DE TOLERANCIA'?'len':'p2'}));
  M.pend.forEach(r=>R.push({pri:'Media',ddh:r.ddh,plat:r.plat||'—',ctrl:'Pendiente',hall:r.why,mag:null,tab:'p2'}));
  M.sus.forEach(r=>R.push({pri:'Sustento',ddh:r.ddh,plat:r.plat||'—',ctrl:'Conforme c/ sustento',hall:'Dictamen original: '+r.dic0+(r.why?' · '+r.why:''),mag:r.mag,tab:'p2'}));
  if(M.cert)S.r1.filter(r=>r.st===SUSL&&!R.some(x=>x.ddh===r.ddh)).forEach(r=>R.push({pri:'Sustento',ddh:r.ddh,plat:'—',ctrl:'Conforme c/ sustento',hall:'Certificado: '+r.st0+(r.diag?' · '+r.diag:''),mag:r.mag,tab:'p1'}));
  const po={Alta:0,Media:1,Sustento:2};R.sort((a,b)=>(po[a.pri]-po[b.pri])||((b.mag||0)-(a.mag||0))||nat(a.ddh,b.ddh));
  const MAXR=60,show=R.slice(0,MAXR);const pc_={Alta:'bad',Media:'warn',Sustento:'sus'};
  $('tx').innerHTML='<thead><tr><th class="s">✔ Sust.</th><th class="s">Prioridad</th><th class="s">Sondaje</th><th class="s">Plataforma</th><th class="s">Control</th><th class="s">Hallazgo</th><th>Magnitud (m)</th><th class="s">Sustento</th></tr></thead><tbody>'+
    (show.length?show.map(r=>`<tr class="row ${pc_[r.pri]} xrow" data-tab="${r.tab}" data-id="${esc(r.ddh)}">${sxChk({ddh:r.ddh,dic0:'NO'})}<td class="s"><span class="badge ${pc_[r.pri]}">${r.pri}</span></td><td class="s"><b>${esc(r.ddh)}</b></td><td class="s">${esc(r.plat)}</td><td class="s">${r.ctrl}</td><td class="s wrap">${esc(r.hall)}</td><td>${r.mag==null?'—':r.mag.toFixed(2)}</td>${sxTxt({ddh:r.ddh})}</tr>`).join('')
     :'<tr><td colspan="8" class="s">Sin alertas ✔</td></tr>')+'</tbody>';
  $('ex-foot').textContent='Marque ✔ Sust. para aceptar un DDH como conforme cuando exista sustento (memo, correo, informe) y detalle el sustento; queda guardado en este navegador y se puede exportar. '+(R.length>MAXR?` Se muestran ${MAXR} de ${R.length}.`:'');}
function renderP2(){const M=model(),e2=vals(M.comp,'e2'),dz=vals(M.comp,'dZ');
  $('kpi-2').innerHTML=kpi('Comparados',M.comp.length,'programa ∩ collar','cy')+kpi('Dentro de programa',fp(M.pPlan),`${M.inPlan} de ${M.comp.length}`,sem(M.pPlan),M.pPlan)+
    kpi('Desviados',M.nc.length,`fuera de ±${S.tol2} m`,M.nc.length?'bad':'good')+kpi('Sin par',M.pend.length+M.sinp.length,`${M.pend.length} sin collar · ${M.sinp.length} sin programa`,'info')+
    kpi('Δ2D máx (m)',e2.length?Math.max.apply(null,e2).toFixed(2):'—',`media ${e2.length?mean(e2).toFixed(2):'—'} m`,'cy')+kpi('|ΔZ| máx (m)',dz.length?maxAbs(dz).toFixed(2):'—',`media ΔZ ${dz.length?sg(mean(dz),2):'—'} m`,'cy');
  barChart('b2e',S.r2,'dE','m',S.tol2);barChart('b2n',S.r2,'dN','m',S.tol2);barChart('b2z',S.r2,'dZ','m',S.tol2);
  errChart('e2',S.r2,[{y:S.tol2,t:'tol = '+S.tol2,dash:'dot'},{y:S.tol2*Math.SQRT2,t:'√2·tol',dash:'dash'}],'Desviación 2D (m)');
  scatter2D('s2',S.r2,S.tol2);mapChart('m2',S.r2);renderTbl('t2');}
function renderLen(){const M=model(),rr=S.r2.filter(r=>r.l_pl!=null||r.l_ex!=null),dl=vals(M.lenEv,'dL');
  const sp=M.comp.reduce((a,r)=>a+(r.l_pl||0),0),se=M.comp.reduce((a,r)=>a+(r.l_ex||0),0);
  $('kpi-l').innerHTML=kpi('Evaluados',M.lenEv.length,'con LENGTH y DEPTH','cy')+kpi('Dentro de ±'+S.tolL+'%',fp(M.pLen),`${M.lenOk.length} de ${M.lenEv.length}`,sem(M.pLen),M.pLen)+
    kpi('Fuera de tolerancia',M.lenBad.length,lst(M.lenBad.map(r=>r.ddh),3)||'—',M.lenBad.length?'bad':'good')+kpi('Sin DEPTH',M.noDepth.length,lst(M.noDepth.map(r=>r.ddh),3)||'—',M.noDepth.length?'warn':'good')+
    kpi('Metros programados',sp.toLocaleString('es-PE',{maximumFractionDigits:1}),'sondajes comparados','cy')+kpi('Metros perforados',se.toLocaleString('es-PE',{maximumFractionDigits:1}),`balance ${sg(se-sp,1)} m`,'cy');
  const r=rr.filter(r=>r.l_pl!=null||r.l_ex!=null);
  draw('bl1',[{type:'bar',name:'LENGTH programado',x:r.map(x=>x.ddh),y:r.map(x=>x.l_pl),customdata:r.map(x=>x.ddh),marker:{color:'rgba(159,191,224,.45)'},hovertemplate:'<b>%{x}</b><br>Programado %{y:.1f} m<extra></extra>'},
    {type:'bar',name:'DEPTH ejecutado',x:r.map(x=>x.ddh),y:r.map(x=>x.l_ex),customdata:r.map(x=>x.ddh),marker:{color:r.map(x=>colOf(x.stL==='SIN DATO'?'OBSERVADO':x.stL))},hovertemplate:'<b>%{x}</b><br>Ejecutado %{y:.1f} m<extra></extra>'}],
    lay({barmode:'group',showlegend:true,legend:{orientation:'h',y:1.12},xaxis:{type:'category',tickangle:-60,tickfont:{size:9}},yaxis:{title:'m'}}),clickFocus);
  barChart('bl2',r.filter(x=>x.dLp!=null),'dLp','%',S.tolL,'stL');renderTbl('t4');}
function renderP1(){
  $('p1-empty').style.display=D.meta.has_cert?'none':'block';$('p1-body').style.display=D.meta.has_cert?'block':'none';if(!D.meta.has_cert)return;
  const M=model(),c=M.cert,e2=vals(S.r1,'e2');const fileOnly=S.r1.filter(r=>hasP(r)&&!hasC(r));
  $('kpi-1').innerHTML=kpi('Certificados leídos',D.meta.n_pdf,`${D.meta.fmt_cert||''} · ${D.meta.n_err} con error / sin datos`,D.meta.n_err?'warn':'cy')+
    kpi('Collares con certificado',fp(c.cov),`${c.wc.length} de ${c.cc.length} del collar master`,sem(c.cov),c.cov)+
    kpi('Copiados correctamente',c.good,`${fp(c.conf)} dentro de ±${S.tol1} m`,sem(c.conf),c.conf)+
    kpi('Con diferencias',c.bad.length,c.bad.length?lst(c.bad.map(r=>r.ddh),3):'sin errores de copiado',c.bad.length?'bad':'good')+
    kpi('Collares sin certificado',c.cc.length-c.wc.length,'pendiente de respaldo',(c.cc.length-c.wc.length)?'warn':'good')+
    kpi('Certificados sin collar',fileOnly.length,fileOnly.length?lst(fileOnly.map(r=>r.ddh),3):'—',fileOnly.length?'warn':'good')+
    (()=>{const g=e2.filter(v=>v>=GROSS),f=e2.filter(v=>v<GROSS);return kpi('Error 2D máx (m)',f.length?Math.max.apply(null,f).toFixed(3):'—',g.length?`+ ${g.length} error(es) grueso(s) > ${GROSS} m`:`medio ${f.length?mean(f).toFixed(3):'—'} m`,g.length?'bad':'cy');})();
  donut('d1',['Copiado correcto','Con diferencias','Collar sin certificado','Certificado sin collar'],[c.good,c.bad.length,c.cc.length-c.wc.length,fileOnly.length],[C.ok,C.bad,C.warn,C.info],'<b>'+S.r1.length+'</b><br>REGISTROS');
  const T={};c.bad.forEach(r=>{const k=r.dtype||'Diferencia numérica';T[k]=(T[k]||0)+1;});const tk=Object.keys(T).sort((a,b)=>T[b]-T[a]);
  if(!tk.length)emptyChart('d1t','Sin errores de copiado ✔');
  else draw('d1t',[{type:'bar',orientation:'h',y:tk,x:tk.map(k=>T[k]),marker:{color:tk.map((k,i)=>[C.bad,C.org,C.warn,C.info,C.cy2,'#ff8fa3','#9fbfe0'][i%7])},text:tk.map(k=>T[k]),textposition:'outside',
    textfont:{color:'#eaf6ff',family:'JetBrains Mono'},hovertemplate:'%{y}: %{x}<extra></extra>'}],lay({margin:{l:170,r:30,t:10,b:40},xaxis:{title:'collares',tickangle:0,dtick:1},yaxis:{autorange:'reversed',tickfont:{size:12}}}));
  barChart('b1e',S.r1,'dE','m',S.tol1);barChart('b1n',S.r1,'dN','m',S.tol1);barChart('b1z',S.r1,'dZ','m',S.tol1);
  errChart('e1',S.r1,[{y:S.tol1*Math.SQRT2,t:'√2·tol',dash:'dot'}],'Error 2D (m)');scatter2D('s1',S.r1,S.tol1);renderTbl('t1');renderTbl('t3');}
function renderInt(){const c={Alta:0,Media:0,Info:0};INTEG.forEach(r=>c[r.sev]++);
  const byC={};INTEG.forEach(r=>{byC[r.ctrl]=(byC[r.ctrl]||0)+1;});
  $('kpi-i').innerHTML=kpi('Hallazgos',INTEG.length,'total','cy')+kpi('Severidad alta',c.Alta,'corregir antes de cargar a la BD',c.Alta?'bad':'good')+kpi('Severidad media',c.Media,'revisar',c.Media?'warn':'good')+kpi('Informativos',c.Info,'plataformas pendientes / gemelos','info')+
    Object.entries(byC).sort((a,b)=>b[1]-a[1]).slice(0,4).map(e=>kpi(e[0],e[1],'','cy')).join('');renderTbl('t5');}
function renderLog(){
  $('console').innerHTML=(D.meta.log||[]).map(l=>{const m=l.match(/^\[(.*?)\]\s?(.*)$/);const t=m?m[1]:'',x=m?m[2]:l;
    const k=/ERROR|SIN DATOS|SIN TEXTO/.test(x)?'er':(/Aviso|AVISO|Omitido|emparejado/.test(x)?'wa':(/^---|generad|Terminado|cargad/i.test(x)?'ok':''));return `<div><span class="t">${t}</span> <span class="${k}">${esc(x)}</span></div>`;}).join('');
  $('deliv').innerHTML=(D.meta.deliv||[]).map(d=>`<div class="deliv"><div class="ic" style="color:${d[2]}">${d[0]}</div><div><div class="n">${esc(d[1])}</div><div class="d">${esc(d[3])}</div></div></div>`).join('');
  $('inputs').innerHTML=(D.meta.inputs||[]).map(x=>'▸ '+esc(x)).join('<br>');}
function update(){S.r2=calc2();S.r1=calc1();S.r3=calc3();sxCount();
  const f=$('focus');if(S.focus){f.style.display='inline-block';f.textContent='◉ '+S.focus+'  ✕';}else f.style.display='none';
  ({res:renderExec,p2:renderP2,len:renderLen,v3d:()=>view3D('v3',S.r2),int:renderInt,p1:renderP1,log:renderLog})[S.tab]();}
function setTab(t){S.tab=t;document.querySelectorAll('nav.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.tab===t));
  document.querySelectorAll('section.tab').forEach(s=>s.classList.toggle('on',s.id==='tab-'+t));update();window.scrollTo(0,0);}

/* ================= EVENTOS ================= */
document.querySelectorAll('nav.tabs button').forEach(b=>b.addEventListener('click',()=>setTab(b.dataset.tab)));
$('focus').addEventListener('click',()=>{S.focus=null;update();});
document.addEventListener('click',e=>{
  if(e.target.closest('td.sxc,td.sxt'))return;
  const xr=e.target.closest('tr.xrow');if(xr){S.focus=xr.dataset.id;setTab(xr.dataset.tab);return;}
  const tr=e.target.closest('tr.row');if(tr){const id=tr.dataset.id;S.focus=(S.focus===id)?null:id;update();return;}
  const th=e.target.closest('th[data-k]');if(th){const tid=th.closest('table').id,st=S[tid];if(!st)return;if(st.k===th.dataset.k)st.d*=-1;else{st.k=th.dataset.k;st.d=1;}renderTbl(tid);}});
['1','2','3','4','5'].forEach(n=>{const q=$('q'+n),f=$('f'+n);if(q)q.addEventListener('input',e=>{S['t'+n].q=e.target.value;renderTbl('t'+n);});
  if(f)f.addEventListener('change',e=>{S['t'+n].f=e.target.value;renderTbl('t'+n);});const x=$('x'+n);if(x)x.addEventListener('click',()=>exportCsv('t'+n));});
/* eventos de sustento */
function sxCount(){const n=Object.keys(SUST).length,v=Object.values(SUST).filter(x=>!(x.txt||'').trim()).length;$('sx-n').textContent=n?`✔ ${n} con sustento`+(v?` · ${v} sin detalle`:''):'';}
document.addEventListener('change',e=>{const t=e.target;
  if(t.classList.contains('sx-chk')){const id=t.dataset.id;if(t.checked)SUST[id]=Object.assign({txt:'',date:today(),user:''},SUST[id]||{});else delete SUST[id];
    sxSave();update();if(t.checked)setTimeout(()=>{const i=document.querySelector(`section.tab.on input.sx-txt[data-id="${CSS.escape(id)}"]`);if(i)i.focus();},50);}
  else if(t.classList.contains('sx-txt')){const id=t.dataset.id;if(SUST[id]){SUST[id].txt=t.value.trim();SUST[id].date=today();sxSave();update();}}});
document.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.classList.contains('sx-txt'))e.target.blur();});
$('sx-exp').addEventListener('click',()=>{const q=v=>{v=v==null?'':String(v);return /[",\n;]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v;};
  const dic={};const add=(k,v)=>{dic[k]=dic[k]?dic[k]+' · '+v:v;};
  S.r2.forEach(r=>{if(r.dic0&&r.dic0!=='CONFORME')add(r.ddh,'Programa/longitud: '+r.dic0);});S.r1.forEach(r=>{if(r.st0&&r.st0!=='OK')add(r.ddh,'Certificado: '+r.st0+(r.dtype?' ('+r.dtype+')':''));});
  const L=['DDH_ID,Conforme_con_sustento,Sustento,Fecha,Dictamen_original'].concat(Object.keys(SUST).sort(nat).map(k=>[k,'SI',SUST[k].txt,SUST[k].date,dic[k]||''].map(q).join(',')));
  const blob=new Blob(['\ufeff'+L.join('\n')],{type:'text/csv;charset=utf-8'});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='Sustentos_COLLAR3D.csv';a.click();});
$('sx-imp').addEventListener('click',()=>$('sx-file').click());
$('sx-file').addEventListener('change',e=>{const f=e.target.files[0];if(!f)return;const rd=new FileReader();rd.onload=()=>{
  const rows=parseCSV(String(rd.result).replace(/^\ufeff/,''));if(!rows.length)return;const h=rows[0].map(x=>x.trim().toUpperCase());
  const iD=h.findIndex(x=>['DDH_ID','DDHID','HOLEID','SONDAJE','DDH'].includes(x)),iS=h.findIndex(x=>x.startsWith('SUSTENTO')),iF=h.findIndex(x=>x==='FECHA'),iC=h.findIndex(x=>x.startsWith('CONFORME'));
  let n=0;rows.slice(1).forEach(r=>{const id=(r[iD]||'').trim();if(!id)return;if(iC>=0&&!/^(SI|SÍ|S|X|1|TRUE|VERDADERO)$/i.test((r[iC]||'').trim()))return;
    SUST[id]={txt:iS>=0?(r[iS]||'').trim():'',date:iF>=0?(r[iF]||'').trim():today(),user:''};n++;});
  sxSave();update();e.target.value='';$('sx-n').textContent=`✔ ${n} sustento(s) importado(s)`;setTimeout(sxCount,2500);};rd.readAsText(f,'utf-8');});
function parseCSV(t){const out=[];let row=[],f='',q=false;const sep=(t.split('\n')[0].split(';').length>t.split('\n')[0].split(',').length)?';':',';
  for(let i=0;i<t.length;i++){const c=t[i];if(q){if(c==='"'){if(t[i+1]==='"'){f+='"';i++;}else q=false;}else f+=c;}
    else if(c==='"')q=true;else if(c===sep){row.push(f);f='';}else if(c==='\n'||c==='\r'){if(c==='\r'&&t[i+1]==='\n')i++;row.push(f);f='';if(row.some(x=>x!==''))out.push(row);row=[];}else f+=c;}
  row.push(f);if(row.some(x=>x!==''))out.push(row);return out;}
function readCtrl(){const a=parseFloat($('tol1').value),b=parseFloat($('tol2').value),c=parseFloat($('tolL').value);
  if(!isNaN(a)&&a>=0)S.tol1=a;if(!isNaN(b)&&b>=0)S.tol2=b;if(!isNaN(c)&&c>=0)S.tolL=c;S.dec=parseInt($('dec').value);update();}
['tol1','tol2','tolL'].forEach(i=>$(i).addEventListener('input',readCtrl));$('dec').addEventListener('change',readCtrl);
function initCtrl(){$('tol1').value=S.tol1;$('tol2').value=S.tol2;$('tolL').value=S.tolL;$('dec').value=S.dec;}
$('reset').addEventListener('click',()=>{S.tol1=D.params.tol1;S.tol2=D.params.tol2;S.tolL=D.params.tolL;S.dec=D.params.dec;initCtrl();update();});
$('print').addEventListener('click',()=>{if(S.tab!=='res')setTab('res');setTimeout(()=>window.print(),600);});
(function init(){const m=D.meta;
  if(!m.has_cert){$('lb-tol1').style.display='none';}
  if(!D.topo){$('topo-lb').style.display='none';$('topo-lb3').style.display='none';}else{$('topo-info').textContent='Topografía: '+D.topo.file+' · '+D.topo.lines.length+' curvas · cotas '+Math.round(D.topo.zmin)+'–'+Math.round(D.topo.zmax)+' m'+(D.topo.step?' · equidistancia ≈ '+D.topo.step+' m':'');
    ['topoChk','topoChk3'].forEach(id=>$(id).addEventListener('change',e=>{S.showTopo=e.target.checked;$('topoChk').checked=$('topoChk3').checked=S.showTopo;update();}));}
  if(m.cliente)$('cliente').textContent=m.cliente;if(m.area)$('area').textContent=m.area.toUpperCase();
  if(m.logo)$('logo').innerHTML='<img alt="logo" src="'+m.logo+'">';
  $('ft-r').textContent=(m.proyecto?'Proyecto '+m.proyecto+' · ':'')+(m.autor?m.autor+' · ':'')+'Reporte al '+m.fecha;
  $('geo-read').textContent='◉ MOROCOCHA · YAULI · JUNÍN';
  document.title='COLLAR·3D · '+(m.proyecto||'Auditoría de collares');
  const tick=()=>{const d=new Date();try{$('clk').textContent=d.toLocaleTimeString('es-PE',{timeZone:'America/Lima',hour12:false});
    $('clkd').textContent='LIMA · '+d.toLocaleDateString('es-PE',{timeZone:'America/Lima',day:'2-digit',month:'short',year:'numeric'}).toUpperCase();}catch(e){$('clk').textContent=d.toTimeString().slice(0,8);}};
  tick();setInterval(tick,1000);
  Globe($('g-mini'),{fps:12,hud:false,rings:true,speed:.006});Globe($('g-hero'),{hud:true,rings:true,label:true,lock:true});})();
initCtrl();update();
</script></body></html>
"""


def build_dashboard(path, raw1, raw2, df_lect, df_pend, df_integ, meta, tol1, tol2, tol_len, dec, inline_plotly=True, info=None, topo=None):
    info = info or {}
    datums = [d for d in raw1["datum"] if d] if len(raw1) else []
    pend = [{"plat": r["PLATAFORMA"], "e": _clean(r["ESTE"]), "n": _clean(r["NORTE"]), "z": _clean(r["COTA"]), "l": _clean(r["LENGTH"])}
            for _, r in df_pend.iterrows()]
    lect = pd.DataFrame({"file": df_lect["Archivo_PDF"], "ddh": df_lect["Sondaje"], "lect": df_lect["Lectura"]}) if len(df_lect) else pd.DataFrame(columns=["file", "ddh", "lect"])
    m = dict(meta)
    m.update({"datum": Counter(datums).most_common(1)[0][0] if datums else "", "generated": f"{datetime.now():%d/%m/%Y %H:%M}",
              "proyecto": info.get("proyecto", ""), "autor": info.get("autor", ""), "cliente": info.get("cliente", ""),
              "area": info.get("area", ""), "fecha": info.get("fecha", "") or f"{datetime.now():%d/%m/%Y}",
              "logo": _logo_data_uri(info.get("logo", ""))})
    data = {"params": {"tol1": float(tol1), "tol2": float(tol2), "tolL": float(tol_len), "dec": int(dec)}, "meta": m,
            "plan": _records(raw2), "pdf": _records(raw1) if len(raw1) else [], "lect": _records(lect), "pend": pend,
            "integ": _records(df_integ), "land": LAND_B64, "sust": m.pop("sust", []),
            "topo": {k: topo[k] for k in ("lines", "zmin", "zmax", "step", "file")} if topo else None}
    payload = json.dumps(data, ensure_ascii=False, allow_nan=False).replace("</", "<\\/")
    if inline_plotly:
        from plotly.offline import get_plotlyjs
        tag = "<script>" + get_plotlyjs() + "</script>"
    else:
        tag = '<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>'
    html_doc = HTML_TEMPLATE.replace("__PLOTLY__", tag).replace("__DATA__", payload)
    with open(path, "w", encoding="utf-8") as f:
        f.write(html_doc)
    cdn_tag = '<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>'
    return html_doc, HTML_TEMPLATE.replace("__PLOTLY__", cdn_tag).replace("__DATA__", payload)


# Logo Chinalco (suministrado por el usuario), incrustado como PNG 128x128
LOGO_B64 = (
"""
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
/H87PPcnhWPLwAAAAABJRU5ErkJggg==
""").replace("\n", "")


def default_logo_path():
    """Escribe el logo incrustado en una carpeta temporal y devuelve su ruta."""
    import tempfile, base64
    p = os.path.join(tempfile.gettempdir(), "logo_chinalco_auditoria.png")
    try:
        if not os.path.isfile(p):
            with open(p, "wb") as f:
                f.write(base64.b64decode(LOGO_B64))
        return p
    except Exception:
        return ""


def _logo_data_uri(path):
    """Logo opcional (png/jpg/svg) incrustado como data-URI para que el HTML siga siendo un solo archivo."""
    if not path or not os.path.isfile(path):
        path = default_logo_path()
        if not path:
            return ""
    import base64
    ext = os.path.splitext(path)[1].lower()
    if ext == ".ico":                                  # .ico -> PNG (mayor tamano contenido)
        try:
            from PIL import Image as _Img
            im = _Img.open(path)
            try:
                im.size = sorted(im.ico.sizes())[-1]
            except Exception:
                pass
            buf = io.BytesIO()
            im.convert("RGBA").save(buf, format="PNG")
            return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
        except Exception:
            return ""
    mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
            ".svg": "image/svg+xml", ".gif": "image/gif"}.get(ext)
    if not mime:
        return ""
    with open(path, "rb") as f:
        data = f.read()
    if len(data) > 600_000 and ext != ".svg":      # logos muy pesados: se reducen
        try:
            from PIL import Image as _Img
            im = _Img.open(io.BytesIO(data))
            im.thumbnail((600, 600))
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            data, mime = buf.getvalue(), "image/png"
        except Exception:
            pass
    return f"data:{mime};base64,{base64.b64encode(data).decode()}"


# ------------------------------------------------------------- informes gerenciales (Word + PowerPoint)
OUT_DOCX = "Informe_Gerencial_Validacion_Collares.docx"
OUT_PPTX = "Presentacion_Gerencial_Validacion_Collares.pptx"

_C_OK, _C_WARN, _C_BAD, _C_NA = "#1F9D63", "#E8A200", "#D93A3A", "#8A97AB"
_C_NAVY, _C_BLUE, _C_ORANGE = "#14305A", "#2F6FED", "#F08A00"


def _rep_sem(p):
    return "na" if p is None else ("good" if p >= 95 else ("warn" if p >= 80 else "bad"))


def _rep_model(df1, df2, tol1, tol2, n_collar, n_plan, n_pdf=None, n_err=0, has_cert=True, tol_len=10.0, n_pend_plat=0, n_integ=0):
    """Cifras y textos interpretativos del informe (todo calculado a partir de los datos)."""
    M = {"tol1": tol1, "tol2": tol2}
    pct = lambda a, b: (100.0 * a / b) if b else None
    d1 = df1[df1["ESTE_PDF"].notna() & df1["NORTE_PDF"].notna() & df1["COTA_PDF"].notna()]
    g1 = int(df1.Estado.isin(["OK", "CONFORME C/ SUSTENTO"]).sum())
    b1 = int((df1.Estado == "FUERA DE RANGO").sum())
    n_cert = len(d1)
    comp = df2[df2.Estado.isin(["DENTRO DE PLAN", "DESVIADO DEL PLAN"])]
    g2 = int((comp.Estado == "DENTRO DE PLAN").sum())
    b2 = int((comp.Estado == "DESVIADO DEL PLAN").sum())
    pend = df2[(df2.Estado == "NO ENCONTRADO") & df2["EAST_Ejecutado"].isna() & df2["ESTE_Programado"].notna()]
    n_comp = len(comp)
    n_coord = int((df1["EAST_Collar"].notna() & df1["NORTH_Collar"].notna() & df1["ELEV_Collar"].notna()).sum())
    n_collar = n_coord or n_collar
    M.update(n_collar=n_collar or n_comp, n_plan=n_plan, n_cert=n_cert, g1=g1, b1=b1, g2=g2, b2=b2, n_comp=n_comp,
             n_pend=len(pend), pend_ids=list(pend["DDH_ID"]), n_pdf=n_pdf if n_pdf is not None else n_cert, n_err=n_err)
    M["cov"] = pct(n_cert, M["n_collar"]) if has_cert else None
    M["conf"] = pct(g1, g1 + b1) if has_cert else None
    M["has_cert"], M["tolL"], M["n_pend_plat"], M["n_integ"] = has_cert, tol_len, n_pend_plat, n_integ
    lev = df2[df2["Estado_Longitud"].isin(["OK", "FUERA DE TOLERANCIA"]) & df2["Estado"].isin(["DENTRO DE PLAN", "DESVIADO DEL PLAN"])]
    lbad = lev[lev["Estado_Longitud"] == "FUERA DE TOLERANCIA"]
    M["n_len_ev"], M["n_len_bad"] = len(lev), len(lbad)
    M["len_bad"] = [f"{r.DDH_ID} ({r.Delta_L_pct:+.0f} %)" for r in lbad.itertuples()]
    M["plen"] = pct(len(lev) - len(lbad), len(lev))
    M["n_nodepth"] = int((df2["EAST_Ejecutado"].notna() & df2["DEPTH_Ejecutado"].isna()).sum())
    M["dic"] = df2["Dictamen"].value_counts().to_dict()
    M["n_sust"] = int((df2["Dictamen"] == "CONFORME C/ SUSTENTO").sum())
    M["sust_ids"] = list(df2.loc[df2["Dictamen"] == "CONFORME C/ SUSTENTO", "DDH_ID"])
    M["plan"] = pct(g2, g2 + b2)
    M["err2d_max"] = float(d1["Error_2D"].max()) if n_cert and "Error_2D" in d1 else None
    sems = [_rep_sem(M["cov"]), _rep_sem(M["conf"]), _rep_sem(M["plan"]), _rep_sem(M["plen"])]
    M["overall"] = "bad" if "bad" in sems else ("warn" if "warn" in sems else ("good" if "good" in sems else "na"))
    M["overall_txt"] = {"good": "CONFORME", "warn": "CON OBSERVACIONES", "bad": "CRÍTICO", "na": "SIN DATOS"}[M["overall"]]

    bad = df2[df2.Estado == "DESVIADO DEL PLAN"].copy()
    M["bad"] = bad
    if len(bad):
        h = (bad["Delta_E"].abs() > tol2 + 1e-9) | (bad["Delta_N"].abs() > tol2 + 1e-9)
        z = bad["Delta_Z"].abs() > tol2 + 1e-9
        M["c_h"], M["c_z"], M["c_hz"] = int((h & ~z).sum()), int((~h & z).sum()), int((h & z).sum())
        bad["_mag"] = bad[["Delta_E", "Delta_N", "Delta_Z"]].abs().max(axis=1)
        top = bad.sort_values("_mag", ascending=False).iloc[0]
        ax = ["Delta_E", "Delta_N", "Delta_Z"][int(np.argmax([abs(top.Delta_E), abs(top.Delta_N), abs(top.Delta_Z)]))]
        M["top"] = (top.DDH_ID, str(top.get("PLATAFORMA", "")), {"Delta_E": "ΔE", "Delta_N": "ΔN", "Delta_Z": "ΔZ"}[ax], float(top[ax]))
        M["n_zneg"] = int((bad.loc[z, "Delta_Z"] < 0).sum()) if z.any() else 0
        M["n_z"] = int(z.sum())
        M["n_h"] = int(h.sum())
        M["z_ids_big"] = list(bad.loc[z & (bad["Delta_Z"].abs() > 2 * tol2), "DDH_ID"])
    else:
        M.update(c_h=0, c_z=0, c_hz=0, top=None, n_zneg=0, n_z=0, n_h=0, z_ids_big=[])
    if n_comp:
        M["d2_med"] = float(comp["Desviacion_2D"].median())
        M["d2_p90"] = float(comp["Desviacion_2D"].quantile(0.9))
        M["d2_max"] = float(comp["Desviacion_2D"].max())
        M["mE"], M["mN"], M["mZ"] = (float(comp[c].mean()) for c in ("Delta_E", "Delta_N", "Delta_Z"))
        M["sE"], M["sN"], M["sZ"] = (float(comp[c].std(ddof=0)) for c in ("Delta_E", "Delta_N", "Delta_Z"))
        M["zmed"] = float(comp["Delta_Z"].median())
        M["elev_med"] = float(comp["ELEV_Ejecutado"].median())
        M["nzneg_all"] = int((comp["Delta_Z"] < -tol2).sum())
        M["nzpos_all"] = int((comp["Delta_Z"] > tol2).sum())
    return M


def _rep_text(M):
    """Textos: conclusion, lectura tecnica de las diferencias, implicancias y recomendaciones."""
    f = lambda v, d=1: f"{v:,.{d}f}"
    t1, t2 = M["tol1"], M["tol2"]
    out = {}
    cov_t = f"{f(M['cov'])} %" if M["cov"] is not None else "s/d"
    if M["has_cert"]:
        cert_t = (f"Control de copiado: {M['n_cert']} certificado(s) leído(s) ({cov_t} de cobertura); {M['g1']} de {M['g1'] + M['b1']} "
                  f"coinciden con el collar master dentro de ±{t1:g} m"
                  + (f" (error 2D máximo {M['err2d_max']:.2f} m)" if M["err2d_max"] is not None else "") + ". ")
    else:
        cert_t = ""
    out["conclusion"] = (
        f"Se auditaron {M['n_collar']} collares ejecutados del collar master frente a {M['n_plan']} sondajes programados "
        f"(más {M['n_pend_plat']} plataformas sin DDHID). "
        f"Coordenadas: {M['g2']} de {M['n_comp']} collares ({f(M['plan']) if M['plan'] is not None else 's/d'} %) "
        f"están dentro de ±{t2:g} m y {M['b2']} se desvían; {M['n_pend']} sondaje(s) programado(s) aún no tienen collar. "
        f"Longitud: {M['n_len_ev'] - M['n_len_bad']} de {M['n_len_ev']} dentro de ±{M['tolL']:g} % de lo programado"
        + (f" ({M['n_nodepth']} sin DEPTH)" if M["n_nodepth"] else "") + ". "
        + cert_t
        + (f"{M['n_sust']} DDH fueron aceptados como conformes con sustento documentado ({', '.join(M['sust_ids'][:6])}{'…' if M['n_sust'] > 6 else ''}). " if M["n_sust"] else "")
        + f"Estado general: {M['overall_txt']}."
    )

    causes = []
    if M["b2"]:
        sesgo_h = (abs(M["mE"]) < 0.5 * max(M["sE"], 1e-9)) and (abs(M["mN"]) < 0.5 * max(M["sN"], 1e-9))
        s = (f"Horizontal (E/N): {M['c_h'] + M['c_hz']} sondajes exceden ±{t2:g} m. Desviación 2D mediana {M['d2_med']:.1f} m, "
             f"P90 {M['d2_p90']:.1f} m y máxima {M['d2_max']:.1f} m. La media vectorial (ΔE {M['mE']:+.1f} m, ΔN {M['mN']:+.1f} m) frente a una "
             f"dispersión de ±{M['sE']:.0f} / ±{M['sN']:.0f} m ")
        s += ("indica ausencia de sesgo direccional: el patrón es aleatorio y compatible con reubicaciones locales de plataforma "
              "(accesos, estabilidad de talud, restricciones ambientales o sociales) que no se retroalimentaron al programa, y no con un error "
              "de datum o transformación (que produciría un desplazamiento constante).") if sesgo_h else (
              "muestra un desplazamiento sistemático; antes de atribuirlo a replanteos, debe descartarse un problema de datum/transformación "
              "entre el programa y el levantamiento.")
        causes.append(s)
        if M["n_z"]:
            neg = M["n_zneg"]
            s = (f"Cota (Z): {M['n_z']} sondajes exceden ±{t2:g} m; {neg} de ellos con ΔZ negativo (ejecutado por debajo de lo programado)"
                 f" y {M['n_z'] - neg} positivo. ")
            if neg >= 0.7 * M["n_z"]:
                s += ("El predominio negativo es coherente con plataformas construidas en corte respecto a la superficie usada para programar "
                      f"(laderas de alta pendiente a ≈{M['elev_med']:,.0f} m s.n.m.), o con una cota de diseño tomada de una topografía desactualizada.")
            else:
                s += "La mezcla de signos descarta un sesgo único de cota y apunta a diferencias caso por caso entre la superficie de diseño y la plataforma construida."
            if M["top"] and M["top"][2] == "ΔZ":
                s += f" El caso extremo es {M['top'][0]} ({M['top'][3]:+.1f} m), que excede lo atribuible a corte de plataforma: verificar cota programada o reubicación ladera abajo."
            causes.append(s)
        causes.append(f"Combinados: {M['c_hz']} sondajes se desvían simultáneamente en horizontal y cota, típico de una plataforma reubicada y no reprogramada; "
                      f"{M['c_h']} solo en horizontal y {M['c_z']} solo en cota (estos últimos apuntan a cota de diseño, no a posición).")
    else:
        causes.append("No se detectan desviaciones fuera de tolerancia frente al programa.")
    if M["n_len_bad"]:
        causes.append(f"Longitud: {M['n_len_bad']} sondaje(s) difieren más de ±{M['tolL']:g} % de la longitud programada "
                      f"({', '.join(M['len_bad'][:6])}); corresponden a extensiones por continuidad de mineralización o cortes anticipados por condiciones de perforación, a sustentar con el registro de perforación.")
    if M["n_pend"]:
        causes.append(f"Sin collar ejecutado: {M['n_pend']} sondaje(s) programado(s) ({', '.join(M['pend_ids'][:6])}) no figuran en la base de collares; "
                      "corresponden a pendientes de perforación/levantamiento o de carga a la base de datos.")
    out["causes"] = causes

    out["implica"] = [
        "Las coordenadas que alimentan la base de datos son las ejecutadas; las desviaciones frente al programa no invalidan la base, pero sí la "
        "comparabilidad entre malla de diseño y malla real (espaciamiento efectivo), relevante para la clasificación de recursos y para el seguimiento de objetivos.",
        (f"La longitud perforada difiere del programa en {M['n_len_bad']} sondaje(s): el metraje real cambia el soporte de información en profundidad "
         "y el balance de metros del presupuesto; debe reflejarse en el programa actualizado.") if M["n_len_bad"] else
        "La longitud perforada es consistente con el programa; no se esperan cambios en el soporte de información en profundidad.",
    ]
    if M["has_cert"] and M["cov"] is not None and M["cov"] < 95:
        out["implica"].append(
            f"Cobertura de respaldo en certificados: {M['n_collar'] - M['n_cert']} collares ({f(100 - M['cov'])} %) no tienen respaldo topográfico en esta auditoría; "
            f"con {M['n_cert']} certificados la concordancia observada ({M['g1']}/{M['g1'] + M['b1']}) no permite inferir la calidad del conjunto.")
    acts = []
    if M["has_cert"] and M["n_collar"] - M["n_cert"] > 0:
        acts.append(f"Solicitar a Topografía los {M['n_collar'] - M['n_cert']} certificados faltantes y cerrar la brecha hasta ≥ 95 % antes de la próxima actualización del modelo.")
    if M["c_z"] + M["c_hz"]:
        acts.append(f"Confirmar la fuente de la cota programada en los {M['n_z']} sondajes con |ΔZ| > {t2:g} m y actualizar el programa con la superficie topográfica vigente.")
    if M["c_h"] + M["c_hz"]:
        acts.append(f"Formalizar el replanteo de los {M['c_h'] + M['c_hz']} sondajes desplazados horizontalmente (registro de causa: acceso, talud, ambiental) y actualizar el programa.")
    if M["n_len_bad"]:
        acts.append(f"Sustentar la profundidad final de los {M['n_len_bad']} sondajes fuera de ±{M['tolL']:g} % y actualizar LENGTH en el programa.")
    if M["n_nodepth"]:
        acts.append(f"Cargar el DEPTH final en el collar master de {M['n_nodepth']} sondaje(s) al cierre de la perforación.")
    if M["n_pend"] or M["n_pend_plat"]:
        acts.append(f"Confirmar el estado de {M['n_pend']} sondajes programados sin collar y {M['n_pend_plat']} plataformas sin DDHID.")
    if M["n_integ"]:
        acts.append(f"Depurar los {M['n_integ']} hallazgos de integridad de datos (IDs, duplicados, vacíos) antes de la carga a la base de datos.")
    acts.append("Mantener la auditoría como control de calidad previo a cada carga a la base de datos (tolerancias editables: "
                + (f"±{t1:g} m certificado–collar; " if M["has_cert"] else "") + f"±{t2:g} m ejecutado–programa; ±{M['tolL']:g} % longitud).")
    out["acts"] = acts
    out["limit"] = (f"Alcance y límites: ΔE, ΔN, ΔZ = ejecutado − programado. La interpretación de causas es una lectura técnica a partir de los patrones "
                    f"de los datos; debe confirmarse con el registro de campo de cada plataforma."
                    + ((f" Certificados leídos: {M['n_pdf']}" + (f" ({M['n_err']} con error o sin datos)" if M["n_err"] else "") + ".") if M["has_cert"] else ""))
    return out


# ---- graficos (matplotlib) ------------------------------------------------------------------------
def _rep_figs(df2, tol2, outdir, topo=None):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    from matplotlib.patches import Circle, Rectangle
    plt.rcParams.update({"font.family": "DejaVu Sans", "axes.edgecolor": "#B8C2D2", "axes.linewidth": .8})
    c = df2[df2.Estado.isin(["DENTRO DE PLAN", "DESVIADO DEL PLAN"])].copy()
    ok = c.Estado == "DENTRO DE PLAN"
    paths = {}
    if c.empty:
        return paths

    # 1) dispersion dE vs dN
    fig, ax = plt.subplots(figsize=(5.2, 4.5), dpi=200)
    lim = max(float(c[["Delta_E", "Delta_N"]].abs().max().max()) * 1.15, tol2 * 1.4)
    ax.axhline(0, color="#7A8AA3", lw=.8); ax.axvline(0, color="#7A8AA3", lw=.8)
    ax.add_patch(Rectangle((-tol2, -tol2), 2 * tol2, 2 * tol2, fill=False, ec=_C_BAD, lw=1.6, ls=(0, (1, 1.6))))
    ax.add_patch(Circle((0, 0), tol2, fill=False, ec=_C_ORANGE, lw=1.2, ls=(0, (5, 3))))
    ax.scatter(c.loc[ok, "Delta_E"], c.loc[ok, "Delta_N"], s=34, c=_C_OK, ec="white", lw=.7, zorder=3, label="Conformes")
    ax.scatter(c.loc[~ok, "Delta_E"], c.loc[~ok, "Delta_N"], s=34, c=_C_BAD, ec="white", lw=.7, zorder=3, label="Fuera de tolerancia")
    ax.set_xlim(-lim, lim); ax.set_ylim(-lim, lim); ax.set_aspect("equal")
    ax.grid(color="#E6EBF3", lw=.6); ax.set_axisbelow(True)
    ax.tick_params(labelsize=7, colors="#44546A")
    ax.set_xlabel("ΔE ejecutado − programado (m)", fontsize=7.5, color="#44546A")
    ax.set_ylabel("ΔN (m)", fontsize=7.5, color="#44546A")
    ax.set_title("Dispersión ΔE vs ΔN", loc="left", fontsize=10, fontweight="bold", color="#14305A")
    h = [Line2D([], [], marker="o", ls="", c=_C_OK, ms=6, label="Conformes"),
         Line2D([], [], marker="o", ls="", c=_C_BAD, ms=6, label="Fuera de tolerancia"),
         Line2D([], [], c=_C_BAD, ls=":", lw=1.6, label=f"± {tol2:g} m (E y N)"),
         Line2D([], [], c=_C_ORANGE, ls="--", lw=1.2, label=f"Radio {tol2:g} m")]
    ax.legend(handles=h, fontsize=6.5, ncol=2, loc="upper center", bbox_to_anchor=(.5, -.13), frameon=False)
    fig.tight_layout(); p = os.path.join(outdir, "_fig_dispersion.png"); fig.savefig(p); plt.close(fig); paths["disp"] = p

    # 2) mapa planta programado -> ejecutado
    fig, ax = plt.subplots(figsize=(5.2, 4.5), dpi=200)
    for _, r in c.iterrows():
        ax.plot([r.ESTE_Programado, r.EAST_Ejecutado], [r.NORTE_Programado, r.NORTH_Ejecutado], color="#9AA7BA", lw=.7, zorder=1)
    ax.scatter(c.ESTE_Programado, c.NORTE_Programado, marker="D", s=26, facecolors="none", edgecolors="#5B6B84", lw=.9, zorder=2)
    ax.scatter(c.loc[ok, "EAST_Ejecutado"], c.loc[ok, "NORTH_Ejecutado"], s=22, c=_C_OK, ec="white", lw=.5, zorder=3)
    ax.scatter(c.loc[~ok, "EAST_Ejecutado"], c.loc[~ok, "NORTH_Ejecutado"], s=22, c=_C_BAD, ec="white", lw=.5, zorder=3)
    for _, r in c[~ok].assign(_m=lambda d: d["Desviacion_2D"]).sort_values("_m", ascending=False).head(8).iterrows():
        ax.annotate(str(r.DDH_ID).replace("-11", ""), (r.EAST_Ejecutado, r.NORTH_Ejecutado), fontsize=5.5, xytext=(3, 3), textcoords="offset points", color="#14305A")
    if topo:
        xs = pd.concat([c.ESTE_Programado, c.EAST_Ejecutado]); ys = pd.concat([c.NORTE_Programado, c.NORTH_Ejecutado])
        mg = max(60.0, 0.06 * max(xs.max() - xs.min(), ys.max() - ys.min()))
        for l in topo["lines"]:
            ax.plot(l["x"], l["y"], color="#8E9CB2" if l["mj"] else "#C3CCD9", lw=.55 if l["mj"] else .3, zorder=0)
        ax.set_xlim(xs.min() - mg, xs.max() + mg); ax.set_ylim(ys.min() - mg, ys.max() + mg)
    ax.set_aspect("equal", adjustable="datalim"); ax.grid(color="#E6EBF3", lw=.6); ax.set_axisbelow(True)
    ax.tick_params(labelsize=6.5, colors="#44546A"); ax.ticklabel_format(style="plain", useOffset=False)
    plt.setp(ax.get_xticklabels(), rotation=30, ha="right")
    ax.set_title("Mapa en planta: programado (◇) → ejecutado (●)" + (" · topografía" if topo else ""), loc="left", fontsize=10, fontweight="bold", color="#14305A")
    h = [Line2D([], [], marker="D", ls="", mfc="none", mec="#5B6B84", ms=6, label="Programado"),
         Line2D([], [], marker="o", ls="", c=_C_OK, ms=6, label="Ejecutado conforme"),
         Line2D([], [], marker="o", ls="", c=_C_BAD, ms=6, label="Ejecutado fuera de tol.")]
    ax.legend(handles=h, fontsize=6.5, ncol=3, loc="upper center", bbox_to_anchor=(.5, -.2), frameon=False)
    fig.tight_layout(); p = os.path.join(outdir, "_fig_mapa.png"); fig.savefig(p); plt.close(fig); paths["map"] = p

    # 3) barras de delta por eje
    c = c.sort_values("DDH_ID")
    fig, axs = plt.subplots(3, 1, figsize=(10.5, 4.9), dpi=200, sharex=True)
    for a, (col, ttl) in zip(axs, (("Delta_E", "Δ Este"), ("Delta_N", "Δ Norte"), ("Delta_Z", "Δ Elevación"))):
        v = c[col].values
        a.bar(range(len(c)), v, color=[_C_BAD if abs(x) > tol2 + 1e-9 else _C_OK for x in v], width=.78, zorder=2)
        for y in (tol2, -tol2):
            a.axhline(y, color=_C_BAD, lw=1, ls=(0, (1, 1.6)), zorder=3)
        a.axhline(0, color="#7A8AA3", lw=.7)
        a.set_ylabel(ttl + " (m)", fontsize=7, color="#44546A")
        a.tick_params(labelsize=6, colors="#44546A"); a.grid(axis="y", color="#E6EBF3", lw=.5); a.set_axisbelow(True)
        for s in ("top", "right"):
            a.spines[s].set_visible(False)
        yl = max(abs(v).max() * 1.12, tol2 * 1.4); a.set_ylim(-yl, yl)
    axs[-1].set_xticks(range(len(c)))
    axs[-1].set_xticklabels([str(x).replace("-11", "") for x in c.DDH_ID], rotation=90, fontsize=4.8)
    axs[-1].set_xlim(-.8, len(c) - .2)
    axs[0].set_title(f"Diferencia ejecutado − programado por sondaje (líneas rojas = ± {tol2:g} m)", loc="left", fontsize=9.5, fontweight="bold", color="#14305A")
    fig.tight_layout(h_pad=.5); p = os.path.join(outdir, "_fig_deltas.png"); fig.savefig(p); plt.close(fig); paths["delta"] = p
    return paths


# ---- Word ------------------------------------------------------------------------------------------
def _rgb(hexs):
    h = hexs.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def build_word(path, M, T, figs, info):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.7)
    sec.top_margin, sec.bottom_margin = Cm(1.3), Cm(1.2)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = "Calibri", Pt(9.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    st.paragraph_format.space_after, st.paragraph_format.space_before = Pt(2), Pt(0)
    st.paragraph_format.line_spacing = 1.03

    def shade(cell, hexs):
        tcPr = cell._tc.get_or_add_tcPr()
        for e in tcPr.findall(qn("w:shd")):
            tcPr.remove(e)
        sh = OxmlElement("w:shd"); sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hexs.lstrip("#"))
        tcPr.append(sh)

    def borders(tbl, color="D5DCE8", sz=4):
        tblPr = tbl._tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for n in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{n}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(sz)); e.set(qn("w:color"), color); b.append(e)
        tblPr.append(b)

    def fixw(tbl, widths):
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        for i, w in enumerate(widths):
            tbl.columns[i].width = w
            for r in tbl.rows:
                r.cells[i].width = w

    def margins(cell, t=40, b=40, l=80, r=80):
        tcPr = cell._tc.get_or_add_tcPr()
        m = OxmlElement("w:tcMar")
        for k, v in (("top", t), ("bottom", b), ("start", l), ("end", r)):
            e = OxmlElement(f"w:{k}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); m.append(e)
        tcPr.append(m)

    def run(p, text, bold=False, size=None, color=None, italic=False):
        r = p.add_run(text); r.bold, r.italic = bold, italic
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor(*_rgb(color))
        return r

    def heading(text):
        p = doc.add_paragraph(); p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(6), Pt(2)
        run(p, text.upper(), True, 9.5, _C_NAVY)
        pPr = p._p.get_or_add_pPr(); bd = OxmlElement("w:pBdr"); e = OxmlElement("w:bottom")
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "6"); e.set(qn("w:color"), "2F6FED"); e.set(qn("w:space"), "1"); bd.append(e); pPr.append(bd)
        return p

    def bullet(text, lead=None, size=9):
        p = doc.add_paragraph(); pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent, pf.space_after = Cm(.45), Cm(-.35), Pt(2)
        run(p, "▪ ", False, size, _C_BLUE)
        if lead:
            run(p, lead + " ", True, size)
        run(p, text, False, size)
        return p

    # --- banner
    t = doc.add_table(rows=1, cols=2); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    wl, wr = Cm(3.0), Cm(14.6)
    c0, c1 = t.rows[0].cells
    c0.width, c1.width = wl, wr
    fixw(t, [wl, wr])
    shade(c0, "FFFFFF"); shade(c1, _C_NAVY)
    for cc in (c0, c1):
        margins(cc, 90, 90, 140, 140); cc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    lp = info.get("logo") or default_logo_path()
    if lp and lp.lower().endswith(".ico"):
        try:
            from PIL import Image as _PI
            _im = _PI.open(lp); _im.size = sorted(_im.ico.sizes())[-1]
            lp = os.path.join(os.path.dirname(path) or ".", "_logo_tmp.png"); _im.convert("RGBA").save(lp)
        except Exception:
            lp = ""
    p = c0.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if lp and os.path.isfile(lp):
        p.add_run().add_picture(lp, width=Cm(2.1))
    p = c1.paragraphs[0]
    run(p, ("PROYECTO " + info["proyecto"].upper()) if info.get("proyecto") else "INFORME GERENCIAL", True, 8, "#BFD3F5")
    p2 = c1.add_paragraph(); run(p2, "Control de coordenadas de collares de sondajes", True, 15, "#FFFFFF")
    p3 = c1.add_paragraph()
    run(p3, "Collar master (ejecutado) vs programa de perforación · longitud · integridad" + (" · certificados" if M["has_cert"] else ""), False, 8.5, "#DCE6F7")
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(3)
    run(p, " · ".join(x for x in (f"Reporte al {info.get('fecha')}" if info.get("fecha") else "",
                                   f"Elaborado por: {info.get('autor')}" if info.get("autor") else "",
                                   "Cliente: " + info.get("cliente", "Chinalco")) if x), False, 8.5, "#5B6B84", True)

    # --- conclusion ejecutiva
    heading("Conclusión ejecutiva")
    tb = doc.add_table(rows=1, cols=2); tb.autofit = False; borders(tb)
    a, b = tb.rows[0].cells; a.width, b.width = Cm(3.0), Cm(14.6); fixw(tb, [Cm(3.0), Cm(14.6)])
    col = {"good": _C_OK, "warn": _C_WARN, "bad": _C_BAD, "na": _C_NA}[M["overall"]]
    shade(a, col); margins(a, 80, 80, 80, 80); margins(b, 80, 80, 120, 120)
    a.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pa = a.paragraphs[0]; pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(pa, "ESTADO GENERAL", True, 7, "#FFFFFF"); pb = a.add_paragraph(); pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(pb, M["overall_txt"], True, 11, "#FFFFFF")
    run(b.paragraphs[0], T["conclusion"], False, 9)

    # --- KPI
    heading("Indicadores de control")
    rows = [("Collares ejecutados (con coordenadas)", f"{M['n_collar']}", f"{M['n_plan']} programados · {M['n_pend_plat']} plataformas sin DDHID", "—", None),
            (f"Cumplimiento del programa (±{M['tol2']:g} m)", f"{M['plan']:.1f} %" if M["plan"] is not None else "s/d", f"{M['g2']} de {M['n_comp']} dentro · {M['b2']} desviados · {M['n_pend']} sin collar", "≥ 95 %", _rep_sem(M["plan"])),
            (f"Longitud perforada vs programada (±{M['tolL']:g} %)", f"{M['plen']:.1f} %" if M["plen"] is not None else "s/d", f"{M['n_len_ev'] - M['n_len_bad']} de {M['n_len_ev']} dentro · {M['n_nodepth']} sin DEPTH", "≥ 95 %", _rep_sem(M["plen"]))]
    if M["has_cert"]:
        rows += [("Cobertura de certificados", f"{M['cov']:.1f} %" if M["cov"] is not None else "s/d", f"{M['n_cert']} de {M['n_collar']} con certificado", "≥ 95 %", _rep_sem(M["cov"])),
                 (f"Conformidad certificado vs collar (±{M['tol1']:g} m)", f"{M['conf']:.1f} %" if M["conf"] is not None else "s/d", f"{M['g1']} de {M['g1'] + M['b1']} certificados conformes", "≥ 95 %", _rep_sem(M["conf"]))]
    k = doc.add_table(rows=1 + len(rows), cols=5); k.autofit = False; borders(k)
    wid = [Cm(6.3), Cm(2.0), Cm(6.2), Cm(1.5), Cm(1.6)]; fixw(k, wid)
    for j, h in enumerate(("Indicador", "Resultado", "Detalle", "Meta", "Semáforo")):
        cell = k.rows[0].cells[j]; cell.width = wid[j]; shade(cell, _C_NAVY); margins(cell, 30, 30)
        pp = cell.paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER; run(pp, h, True, 8, "#FFFFFF")
    for i, (a_, b_, c_, d_, s_) in enumerate(rows, start=1):
        for j, v in enumerate((a_, b_, c_, d_, "")):
            cell = k.rows[i].cells[j]; cell.width = wid[j]; margins(cell, 30, 30); cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            pp = cell.paragraphs[0]
            if j == 1:
                pp.alignment = WD_ALIGN_PARAGRAPH.CENTER; run(pp, v, True, 10.5, _C_NAVY)
            elif j in (3,):
                pp.alignment = WD_ALIGN_PARAGRAPH.CENTER; run(pp, v, False, 8.5)
            elif j == 4:
                if s_:
                    shade(cell, {"good": _C_OK, "warn": _C_WARN, "bad": _C_BAD, "na": _C_NA}[s_])
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run(pp, {"good": "Conforme", "warn": "Observ.", "bad": "Crítico", "na": "s/d"}[s_], True, 7.5, "#FFFFFF")
            else:
                run(pp, v, j == 0, 8.5 if j == 2 else 9)

    # --- reportes validados (franja de 3 cifras)
    heading("Reportes validados")
    vs = doc.add_table(rows=1, cols=3); fixw(vs, [Cm(5.85), Cm(5.85), Cm(5.9)]); borders(vs)
    items = [(f"{M['n_comp']}", "Collares validados vs programa (Plan DDH)",
              f"{M['g2']} dentro de ±{M['tol2']:g} m · {M['b2']} desviados"),
             (f"{M['n_len_ev']}", "Longitudes validadas (DEPTH vs LENGTH)",
              f"{M['n_len_ev'] - M['n_len_bad']} dentro de ±{M['tolL']:g} % · {M['n_len_bad']} fuera"),
             ((f"{M['n_cert']}", "Certificados validados vs collar",
               f"{M['g1']} conformes · {M['b1']} fuera de ±{M['tol1']:g} m" + (f" · {M['n_err']} sin lectura" if M["n_err"] else ""))
              if M["has_cert"] else
              (f"{M['n_pend'] + M['n_pend_plat']}", "Pendientes de perforar", f"{M['n_pend']} con DDHID sin collar · {M['n_pend_plat']} plataformas sin DDHID"))]
    for cell, (big, lab, sub) in zip(vs.rows[0].cells, items):
        shade(cell, "F4F7FC"); margins(cell, 50, 50, 110, 110)
        pp = cell.paragraphs[0]; run(pp, big, True, 20, _C_BLUE)
        pp = cell.add_paragraph(); run(pp, lab, True, 8.5, _C_NAVY)
        pp = cell.add_paragraph(); run(pp, sub, False, 8, "#5B6B84")

    # --- figuras 1 y 2
    heading("Resultados gráficos: ejecutado vs programa")
    if "disp" in figs:
        ft = doc.add_table(rows=1, cols=2); fixw(ft, [Cm(8.8), Cm(8.8)])
        for cell, key in zip(ft.rows[0].cells, ("disp", "map")):
            cell.width = Cm(8.8); margins(cell, 0, 0, 20, 20)
            pp = cell.paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pp.add_run().add_picture(figs[key], width=Cm(8.6))

    # --- pagina 2
    doc.add_page_break()
    if "delta" in figs:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(figs["delta"], width=Cm(17.4))
    heading("Lectura técnica: ¿por qué se diferencian los collares del programa?")
    for s in T["causes"]:
        lead, _, rest = s.partition(":")
        bullet(rest.strip(), lead + ":")
    heading("Implicancias para el modelo de recursos")
    for s in T["implica"]:
        bullet(s)
    heading("Recomendaciones")
    for i, s in enumerate(T["acts"], start=1):
        p = doc.add_paragraph(); pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent, pf.space_after = Cm(.55), Cm(-.45), Pt(2)
        run(p, f"{i}. ", True, 9, _C_BLUE); run(p, s, False, 9)
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(5)
    run(p, T["limit"], False, 7.5, "#5B6B84", True)
    p = doc.add_paragraph(); run(p, "Generado automáticamente por Auditoría de Collares DDH · " + (info.get("fecha") or ""), False, 7, "#8A97AB")
    doc.save(path)


# ---- PowerPoint -----------------------------------------------------------------------------------
def build_pptx(path, M, T, figs, info):
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    C = lambda h: RGBColor(*_rgb(h))
    lp = info.get("logo") or default_logo_path()
    if lp and lp.lower().endswith(".ico"):
        try:
            from PIL import Image as _PI
            _im = _PI.open(lp); _im.size = sorted(_im.ico.sizes())[-1]
            lp = os.path.join(os.path.dirname(path) or ".", "_logo_tmp.png"); _im.convert("RGBA").save(lp)
        except Exception:
            lp = ""
    state = {"n": 0}

    def rect(sl, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
        s = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        s.fill.solid(); s.fill.fore_color.rgb = C(fill)
        if line: s.line.color.rgb = C(line); s.line.width = Pt(.75)
        else: s.line.fill.background()
        s.shadow.inherit = False
        if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            s.adjustments[0] = radius
        return s

    def text(sl, x, y, w, h, runs, size=14, color="#1B2A41", bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=None):
        tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame
        tf.word_wrap = True; tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = Inches(.05); tf.margin_top = tf.margin_bottom = Inches(.03)
        paras = runs if isinstance(runs, list) else [runs]
        for i, ptxt in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
            if spacing: p.space_after = Pt(spacing)
            parts = ptxt if isinstance(ptxt, list) else [(ptxt, bold)]
            for tx, bd in parts:
                r = p.add_run(); r.text = tx; r.font.size = Pt(size); r.font.bold = bd; r.font.color.rgb = C(color); r.font.name = "Calibri"
        return tb

    def base(title, kicker=None):
        sl = prs.slides.add_slide(blank); state["n"] += 1
        rect(sl, 0, 0, 13.333, 7.5, "#F4F6FA")
        rect(sl, 0, 0, .18, 7.5, _C_BLUE)
        if kicker:
            text(sl, .55, .28, 9, .3, kicker.upper(), 10.5, _C_BLUE, True)
        text(sl, .55, .55, 11.2, 1.0, title, 25, _C_NAVY, True, anchor=MSO_ANCHOR.TOP)
        if lp and os.path.isfile(lp):
            rect(sl, 11.95, .3, .95, .95, "#FFFFFF", "#DFE5EE", MSO_SHAPE.ROUNDED_RECTANGLE, .12)
            sl.shapes.add_picture(lp, Inches(12.0), Inches(.35), width=Inches(.85))
        rect(sl, .55, 7.02, 12.2, .01, "#D5DCE8")
        text(sl, .55, 7.06, 9, .3, "Control de coordenadas de collares · " + (info.get("proyecto") or "") + (f" · {info.get('fecha')}" if info.get("fecha") else ""), 9, "#8A97AB")
        text(sl, 11.8, 7.06, 1, .3, str(state["n"]), 9, "#8A97AB", align=PP_ALIGN.RIGHT)
        return sl

    def kpi(sl, x, y, w, h, label, val, sub, sem):
        rect(sl, x, y, w, h, "#FFFFFF", "#DFE5EE", MSO_SHAPE.ROUNDED_RECTANGLE, .06)
        col = {"good": _C_OK, "warn": _C_WARN, "bad": _C_BAD, "na": _C_BLUE}[sem or "na"]
        rect(sl, x, y, w, .09, col)
        text(sl, x + .12, y + .18, w - .24, .3, label.upper(), 9.5, "#5B6B84", True)
        text(sl, x + .12, y + .5, w - .24, .75, val, 34, _C_NAVY, True)
        text(sl, x + .12, y + 1.25, w - .24, .6, sub, 11, "#5B6B84")

    pct_s = lambda v: f"{v:.1f} %" if v is not None else "s/d"

    # 1 portada
    sl = prs.slides.add_slide(blank); state["n"] += 1
    rect(sl, 0, 0, 13.333, 7.5, _C_NAVY); rect(sl, 0, 0, .35, 7.5, _C_BLUE)
    if lp and os.path.isfile(lp):
        rect(sl, .9, .8, 1.5, 1.5, "#FFFFFF", None, MSO_SHAPE.ROUNDED_RECTANGLE, .1)
        sl.shapes.add_picture(lp, Inches(.98), Inches(.88), width=Inches(1.34))
    text(sl, .9, 2.9, 11, .4, ("PROYECTO " + info["proyecto"].upper()) if info.get("proyecto") else "INFORME GERENCIAL", 14, "#8FB4FF", True)
    text(sl, .9, 3.3, 11.3, 1.6, "Control de coordenadas de collares de sondajes", 44, "#FFFFFF", True)
    text(sl, .9, 4.95, 11, .8, "Collar master (ejecutado) vs programa de perforación · longitud · integridad" + (" · certificados" if M["has_cert"] else ""), 18, "#C9D8F2")
    text(sl, .9, 6.5, 11, .4, " · ".join(x for x in (f"Reporte al {info.get('fecha')}" if info.get("fecha") else "", f"Elaborado por: {info.get('autor')}" if info.get("autor") else "", "Chinalco") if x), 13, "#9DB3D6")

    # 2 resumen ejecutivo
    sem = {"good": "positivo", "warn": "con observaciones", "bad": "crítico", "na": "sin datos"}[M["overall"]]
    if M["cov"] is not None and M["plan"] is not None:
        ttl = f"Los collares ejecutados cumplen el programa en {pct_s(M['plan'])}, pero solo {pct_s(M['cov'])} cuenta con certificado"
    elif M["plan"] is not None:
        ttl = f"Coordenadas dentro del programa en {pct_s(M['plan'])} de los collares; longitud conforme en {pct_s(M['plen'])}"
    else:
        ttl = "Resumen ejecutivo de la validación de collares"
    sl = base(ttl, "Resumen ejecutivo")
    colr = {"good": _C_OK, "warn": _C_WARN, "bad": _C_BAD, "na": _C_NA}[M["overall"]]
    rect(sl, .55, 1.75, 2.55, 2.05, colr, None, MSO_SHAPE.ROUNDED_RECTANGLE, .06)
    text(sl, .55, 1.95, 2.55, .3, "ESTADO GENERAL", 10.5, "#FFFFFF", True, PP_ALIGN.CENTER)
    text(sl, .55, 2.4, 2.55, .8, M["overall_txt"], 24, "#FFFFFF", True, PP_ALIGN.CENTER)
    text(sl, .6, 3.15, 2.45, .6, "Meta ≥ 95 % · observación 80–95 % · crítico < 80 %", 9, "#FFFFFF", False, PP_ALIGN.CENTER)
    kw = 2.2
    for i, (l_, v_, s_, sm) in enumerate((
            ("Collares ejecutados", str(M["n_collar"]), f"{M['n_plan']} sondajes programados", None),
            (("Control de copiado", pct_s(M["conf"]), f"{M['g1']} de {M['g1'] + M['b1']} dentro de ±{M['tol1']:g} m", _rep_sem(M["conf"])) if M["has_cert"] else
             ("Pendientes", str(M["n_pend"] + M["n_pend_plat"]), f"{M['n_pend']} sin collar · {M['n_pend_plat']} sin DDHID", None)),
            ("Cumplimiento de longitud", pct_s(M["plen"]), f"{M['n_len_ev'] - M['n_len_bad']} de {M['n_len_ev']} dentro de ±{M['tolL']:g} %", _rep_sem(M["plen"])),
            ("Cumplimiento del programa", pct_s(M["plan"]), f"{M['g2']} de {M['n_comp']} dentro de ±{M['tol2']:g} m", _rep_sem(M["plan"])))):
        kpi(sl, 3.3 + i * (kw + .12), 1.75, kw, 2.05, l_, v_, s_, sm)
    text(sl, .55, 4.1, 12.2, .35, "Mensajes clave", 14, _C_NAVY, True)
    msgs = [[("Control de copiado: ", True), (f"{M['g1']} de {M['g1'] + M['b1']} certificados leídos coinciden con el collar master (error 2D máx. {M['err2d_max']:.2f} m)." if M["err2d_max"] is not None else "Sin certificados leídos.", False)]
            if M["has_cert"] else
            [("Longitud: ", True), (f"{M['n_len_bad']} sondaje(s) fuera de ±{M['tolL']:g} % ({', '.join(M['len_bad'][:4])})" + (f"; {M['n_nodepth']} sin DEPTH." if M["n_nodepth"] else ".") if M["n_len_bad"] else f"todas las longitudes evaluadas dentro de ±{M['tolL']:g} %.", False)],
            [("Contra el programa: ", True), (f"{M['b2']} sondajes superan ±{M['tol2']:g} m ({M['c_h']} solo horizontal, {M['c_z']} solo cota, {M['c_hz']} ambos); mayor desvío {M['top'][0]} ({M['top'][2]} {M['top'][3]:+.1f} m)." if M["top"] else "Sin desviaciones fuera de tolerancia.", False)],
            [("Pendientes: ", True), (f"{M['n_pend']} sondajes programados sin collar ejecutado en la base de datos.", False)]]
    text(sl, .55, 4.5, 12.2, 2.3, msgs, 14.5, "#1B2A41", spacing=8)

    # 3 alcance
    sl = base("Alcance: controles independientes sobre los mismos collares", "Alcance de la validación")
    for x, ttl_, sub_, bars, big in (
            ((.55, "Etapa 1 · Certificados vs collar", f"Tolerancia ±{M['tol1']:g} m", [(M["g1"], _C_OK, "conformes"), (M["b1"], _C_BAD, "fuera de rango"), (max(M["n_collar"] - M["n_cert"], 0), "#C9D2E0", "sin certificado")], (M["n_cert"], "certificados validados"))
             if M["has_cert"] else
             (.55, "Longitud perforada vs programada", f"Tolerancia ±{M['tolL']:g} %", [(M["n_len_ev"] - M["n_len_bad"], _C_OK, "dentro"), (M["n_len_bad"], _C_BAD, "fuera de tolerancia"), (M["n_nodepth"], "#C9D2E0", "sin DEPTH")], (M["n_len_ev"], "longitudes validadas"))),
            (6.75, "Collar ejecutado vs programa", f"Tolerancia ±{M['tol2']:g} m", [(M["g2"], _C_OK, "dentro de plan"), (M["b2"], _C_BAD, "desviados"), (M["n_pend"], "#C9D2E0", "sin collar")], (M["n_comp"], "collares comparados"))):
        rect(sl, x, 1.75, 6.0, 4.9, "#FFFFFF", "#DFE5EE", MSO_SHAPE.ROUNDED_RECTANGLE, .03)
        text(sl, x + .25, 1.95, 5.5, .4, ttl_, 15, _C_NAVY, True)
        text(sl, x + .25, 2.35, 5.5, .3, sub_, 11, "#5B6B84")
        text(sl, x + .25, 2.8, 5.5, 1.0, [[(str(big[0]), True)]], 54, _C_BLUE, True)
        text(sl, x + .25, 3.85, 5.5, .35, big[1], 13, "#5B6B84")
        tot = max(sum(b[0] for b in bars), 1); bx = x + .25; bw = 5.5
        for n_, col_, lab_ in bars:
            w_ = bw * n_ / tot
            if w_ > 0:
                rect(sl, bx, 4.45, w_, .38, col_); bx += w_
        yy = 5.0
        for n_, col_, lab_ in bars:
            rect(sl, x + .25, yy + .07, .16, .16, col_)
            text(sl, x + .5, yy, 5.2, .3, [[(f"{n_}  ", True), (lab_, False)]], 13)
            yy += .38

    # 4-6 graficos
    if "disp" in figs:
        sl = base(f"Las desviaciones no tienen dirección preferente: {M['b2']} sondajes salen de ±{M['tol2']:g} m" if M["b2"] and abs(M["mE"]) < .5 * max(M["sE"], 1e-9) else "Dispersión de las diferencias ejecutado − programado", "Resultado · dispersión ΔE vs ΔN")
        sl.shapes.add_picture(figs["disp"], Inches(.55), Inches(1.65), height=Inches(5.25))
        text(sl, 6.6, 1.8, 6.1, 4.8, [
            [("Lectura. ", True), (f"Mediana de desviación 2D {M['d2_med']:.1f} m; P90 {M['d2_p90']:.1f} m; máxima {M['d2_max']:.1f} m.", False)],
            [("Sesgo. ", True), (f"Media ΔE {M['mE']:+.1f} m y ΔN {M['mN']:+.1f} m frente a dispersión ±{M['sE']:.0f}/±{M['sN']:.0f} m: " + ("sin deriva direccional; descarta error de datum." if abs(M["mE"]) < .5 * max(M["sE"], 1e-9) and abs(M["mN"]) < .5 * max(M["sN"], 1e-9) else "hay desplazamiento sistemático: revisar datum/transformación."), False)],
            [("Criterio. ", True), (f"Cuadro rojo = ±{M['tol2']:g} m en E y N; círculo naranja = radio {M['tol2']:g} m. Puntos rojos = fuera de tolerancia.", False)]],
            15, "#1B2A41", spacing=14)
    if "map" in figs:
        sl = base("Las reubicaciones son locales: cada collar se desplaza respecto de su plataforma programada", "Resultado · mapa en planta")
        sl.shapes.add_picture(figs["map"], Inches(.55), Inches(1.65), height=Inches(5.25))
        text(sl, 6.6, 1.8, 6.1, 4.8, [
            [("Lectura. ", True), ("Las líneas unen cada posición programada (◇) con la ejecutada (●); los collares rojos exceden la tolerancia.", False)],
            [("Patrón. ", True), ("Los desplazamientos largos se concentran en plataformas puntuales, no en toda la malla: señal de decisiones de campo por plataforma (acceso, talud, ambiental).", False)],
            [("Acción. ", True), ("Documentar la causa de cada reubicación y retroalimentar el programa.", False)]],
            15, "#1B2A41", spacing=14)
    if "delta" in figs:
        sl = base(f"Diferencias por sondaje y por eje: {M['n_z']} excedencias en cota y {M['n_h']} en horizontal", "Resultado · ΔE / ΔN / ΔZ")
        sl.shapes.add_picture(figs["delta"], Inches((13.333 - 4.4 * 10.5 / 4.9) / 2), Inches(1.6), height=Inches(4.4))
        zt = f"El caso extremo es {M['top'][0]} ({M['top'][2]} {M['top'][3]:+.1f} m)." if M["top"] else ""
        text(sl, .55, 6.1, 12.2, .8, f"Líneas rojas = ±{M['tol2']:g} m. {zt} ΔZ negativo = collar ejecutado por debajo de la cota programada ({M['nzneg_all']} casos < −{M['tol2']:g} m; {M['nzpos_all']} casos > +{M['tol2']:g} m).", 13, "#44546A")

    # 7 causas
    sl = base("¿Por qué se diferencian? Tres mecanismos distintos, con acciones distintas", "Lectura técnica")
    cards = [("Horizontal (E/N)", str(M["c_h"] + M["c_hz"]), "sondajes", T["causes"][0].partition(":")[2].strip() if M["b2"] else "Sin desviaciones."),
             ("Cota (Z)", str(M["n_z"]), "sondajes", (T["causes"][1].partition(":")[2].strip() if len(T["causes"]) > 1 and M["n_z"] else "Sin desviaciones de cota.")),
             (("Brechas de información", str(M["n_collar"] - M["n_cert"]), "collares sin certificado", f"{M['n_pend']} sondajes programados sin collar ejecutado y {M['n_collar'] - M['n_cert']} collares sin certificado: brecha de información, no de calidad medida.")
              if M["has_cert"] else
              ("Longitud y pendientes", str(M["n_len_bad"]), "fuera de longitud", (T["causes"][[c.startswith("Longitud") for c in T["causes"]].index(True)].partition(":")[2].strip() if any(c.startswith("Longitud") for c in T["causes"]) else "Longitudes dentro de tolerancia.")
               + f" Además, {M['n_pend']} sondajes con DDHID sin collar y {M['n_pend_plat']} plataformas sin DDHID."))]
    for i, (h_, n_, u_, body) in enumerate(cards):
        x = .55 + i * 4.12
        rect(sl, x, 1.75, 3.96, 4.95, "#FFFFFF", "#DFE5EE", MSO_SHAPE.ROUNDED_RECTANGLE, .03)
        rect(sl, x, 1.75, 3.96, .09, [_C_BLUE, _C_ORANGE, _C_NA][i])
        text(sl, x + .2, 1.95, 3.6, .4, h_, 15, _C_NAVY, True)
        text(sl, x + .2, 2.35, 3.6, .8, [[(n_ + " ", True), (u_, False)]], 24 if len(u_) > 9 else 30, _C_BLUE, True)
        text(sl, x + .2, 3.2, 3.6, 3.4, body, 13 if len(body) < 330 else (12 if len(body) < 620 else 11), "#1B2A41")

    # 8 implicancias y recomendaciones
    sl = base(("Siguiente paso: cerrar la brecha de respaldo en certificados y alinear el programa con la plataforma construida" if M["has_cert"] else
               "Siguiente paso: alinear el programa con la plataforma construida y la longitud real perforada"), "Implicancias y recomendaciones")
    rect(sl, .55, 1.75, 5.2, 4.7, "#FFFFFF", "#DFE5EE", MSO_SHAPE.ROUNDED_RECTANGLE, .03)
    text(sl, .8, 1.9, 4.7, .4, "Implicancias para el modelo de recursos", 14, _C_NAVY, True)
    text(sl, .8, 2.4, 4.75, 4.0, T["implica"], 12.5, "#1B2A41", spacing=10)
    rect(sl, 5.95, 1.75, 6.8, 4.7, "#FFFFFF", "#DFE5EE", MSO_SHAPE.ROUNDED_RECTANGLE, .03)
    text(sl, 6.2, 1.9, 6.3, .4, "Recomendaciones", 14, _C_NAVY, True)
    yy = 2.4
    for i, s in enumerate(T["acts"][:5], start=1):
        rect(sl, 6.2, yy + .03, .36, .36, _C_BLUE, None, MSO_SHAPE.OVAL)
        text(sl, 6.2, yy + .03, .36, .36, str(i), 11, "#FFFFFF", True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        text(sl, 6.7, yy - .02, 5.85, .85, s, 12.5, "#1B2A41")
        yy += .8
    text(sl, .55, 6.52, 12.2, .45, T["limit"], 9, "#7A889C")
    prs.save(path)


def build_reports(df1, df2, tol1, tol2, info, out_dir, n_collar=None, n_plan=0, n_pdf=None, n_err=0,
                  make_docx=True, make_pptx=True, log=None, topo=None, has_cert=True, tol_len=10.0, n_pend_plat=0, n_integ=0):
    """Genera Informe Word (1-2 hojas) y presentacion PPT. Devuelve (ruta_docx, ruta_pptx)."""
    log = log or (lambda m: None)
    info = dict(info or {})
    from datetime import timedelta
    info.setdefault("fecha", _now_lima().strftime("%d/%m/%Y"))
    M = _rep_model(df1, df2, tol1, tol2, n_collar, n_plan, n_pdf, n_err, has_cert, tol_len, n_pend_plat, n_integ)
    T = _rep_text(M)
    figs = _rep_figs(df2, tol2, out_dir, topo)
    pd_, pp_ = None, None
    try:
        if make_docx:
            pd_ = os.path.join(out_dir, OUT_DOCX); build_word(pd_, M, T, figs, info); log(f"Informe Word generado: {pd_}")
        if make_pptx:
            pp_ = os.path.join(out_dir, OUT_PPTX); build_pptx(pp_, M, T, figs, info); log(f"Presentación PPT generada: {pp_}")
    finally:
        for f in list(figs.values()) + [os.path.join(out_dir, "_logo_tmp.png")]:
            try:
                os.remove(f)
            except Exception:
                pass
    return pd_, pp_



# ======================================================================================
#  PIPELINE
# ======================================================================================
def _vc(s):
    return ", ".join(f"{k}: {int(v)}" for k, v in s.value_counts().items())


def run_audit(plan_path, collar_path, out_dir, tol_plan=15.0, tol_len=10.0, dec=2, fmt_collar="CSV",
              cert_src=None, fmt_cert="PDF", tol_pdf=0.10, tol_dup=2.0, pair_ids=True,
              inline_plotly=True, info=None, make_reports=True, log=None,
              topo_path=None, topo_interval=0.0, topo_layers="", topo_max_vertices=60000, sustentos_path=None):
    log = log or Logger()
    os.makedirs(out_dir, exist_ok=True)
    tol_plan, tol_len, tol_pdf, dec = float(tol_plan), float(tol_len), float(tol_pdf), int(dec)
    info = dict(info or {})
    info.setdefault("fecha", _now_lima().strftime("%d/%m/%Y"))
    log("◆ COLLAR·3D v2.0 · motor de validación listo")
    log(f"Parámetros: tol programa ±{tol_plan} m · tol longitud ±{tol_len} % · decimales {dec}"
        + (f" · tol copiado ±{tol_pdf} m" if cert_src else "") + f" · collares superpuestos < {tol_dup} m")

    log("--- [1/5] Entradas ---")
    log(f"Programa: {os.path.basename(plan_path)}")
    log(f"Collar master ({fmt_collar}): {os.path.basename(collar_path.rstrip('/'))}")
    if cert_src:
        log(f"Certificados ({fmt_cert}): {os.path.basename(cert_src.rstrip('/'))}")
    if topo_path:
        log(f"Topografía (DXF): {os.path.basename(topo_path)}")

    log("--- [2/5] Lectura ---")
    df_plan, df_pend, plan_dups, plan_all = load_plan(plan_path, log)
    df_collar, collar_dups = load_collar(collar_path, log, fmt_collar)
    topo = None
    if topo_path:
        try:
            topo = load_topography(topo_path, project_bbox(df_collar, plan_all), log, topo_interval, topo_layers, topo_max_vertices)
        except Exception as ex:
            log(f"[AVISO] No se pudo leer la topografía DXF: {ex}")

    log("--- [3/5] Cruce ejecutado · programado ---")
    pairs = pair_similar_ids(df_collar, df_plan, 3 * tol_plan, log) if pair_ids else {}
    raw2 = merge_collar_plan(df_collar, df_plan, plan_all, pairs, log)
    df2 = evaluate_plan(raw2, tol_plan, dec, tol_len)
    log(f"Coordenadas: {_vc(df2['Estado'])}")
    log(f"Longitud: {_vc(df2['Estado_Longitud'])}")
    log(f"Dictamen: {_vc(df2['Dictamen'])}")

    log("--- [4/5] Validaciones ---")
    has_cert = bool(cert_src)
    cert_cols = ["Archivo_PDF", "Sondaje", "ESTE_UTM", "NORTE_UTM", "COTA", "DATUM", "ZONA", "Lectura"]
    if has_cert:
        df_cert, n_pdf, n_err = load_certificates(cert_src, fmt_cert, log)
        log(f"Certificados procesados: {n_pdf} archivo(s) · {n_err} con error/sin datos")
        raw1 = merge_pdf_collar(df_cert, df_collar)
        df1 = evaluate_pdf(raw1, tol_pdf, dec)
        log(f"Collar vs certificados: {_vc(df1['Estado'])}")
        _nd = int((df1["Diagnostico"] != "").sum())
        if _nd:
            log(f"Aviso: {_nd} collar(es) con posible error de copiado: " + "; ".join(f"{a} ({b})" for a, b in df1.loc[df1.Diagnostico != "", ["DDH_ID", "Diagnostico"]].head(6).values))
    else:
        df_cert, n_pdf, n_err = pd.DataFrame(columns=cert_cols), 0, 0
        raw1 = pd.DataFrame(columns=["ddh", "file", "datum", "zona", "e_pdf", "e_col", "n_pdf", "n_col", "z_pdf", "z_col"])
        df1 = evaluate_pdf(raw1.astype({c: float for c in ("e_pdf", "e_col", "n_pdf", "n_col", "z_pdf", "z_col")}), tol_pdf, dec)
    sust = pd.DataFrame(columns=["DDH_ID", "Sustento", "Fecha"])
    if sustentos_path:
        try:
            sust = load_sustentos(sustentos_path, log)
            n_sx = apply_sustentos(df2, df1, sust)
            log(f"Dictamen con sustento aplicado: {n_sx} DDH pasan a {SUSL}")
        except Exception as ex:
            log(f"[AVISO] No se pudo leer el archivo de sustentos: {ex}")
    df_integ = integrity_checks(df_collar, collar_dups, df_plan, plan_dups, df_pend, raw2, pairs, tol_dup, log)

    log("--- [5/5] Entregables ---")
    xlsx = os.path.join(out_dir, OUT_XLSX)
    htmlp = os.path.join(out_dir, OUT_HTML)
    write_excel(xlsx, df2, df1, df_cert, df_pend, df_integ, has_cert)
    log(f"Excel de auditoría generado: {OUT_XLSX}")
    deliv = [("HTML", "Dashboard COLLAR·3D (HTML)", "#22d3ee", OUT_HTML + " · offline, interactivo"),
             ("XLSX", "Excel de auditoría", "#2ee59d", OUT_XLSX + " · resumen, detalle, pendientes, integridad")]
    if make_reports:
        deliv += [("DOCX", "Informe gerencial (Word)", "#38bdf8", OUT_DOCX), ("PPTX", "Presentación gerencial", "#ff7a1a", OUT_PPTX)]
    deliv.append(("LOG", "Registro de operaciones", "#8b7bff", OUT_LOG))
    inputs = [f"Programa: {os.path.basename(plan_path)}", f"Collar master ({fmt_collar}): {os.path.basename(collar_path.rstrip('/'))}"]
    if has_cert:
        inputs.append(f"Certificados ({fmt_cert}): {n_pdf} archivo(s)")
    if topo:
        inputs.append(f"Topografía DXF: {topo['file']} · {len(topo['lines'])} curvas · cotas {topo['zmin']:.0f}–{topo['zmax']:.0f} m")
    meta = {"n_pdf": int(n_pdf), "n_err": int(n_err), "n_collar": int(len(df_collar)), "n_plan": int(len(df_plan)),
            "n_pend_plat": int(len(df_pend)), "has_cert": has_cert, "fmt_collar": fmt_collar, "fmt_cert": fmt_cert if has_cert else "",
            "deliv": deliv, "inputs": inputs}
    log(f"Dashboard generado: {OUT_HTML}")
    meta["log"] = list(log.lines)
    meta["key"] = re.sub(r"[^A-Za-z0-9]", "", os.path.basename(collar_path.rstrip("/")) + os.path.basename(plan_path))[:60]
    meta["sust"] = [{"ddh": r.DDH_ID, "txt": r.Sustento, "date": r.Fecha} for r in sust.itertuples()]
    html_doc, html_cdn = build_dashboard(htmlp, raw1, raw2, df_cert, df_pend, df_integ, meta, tol_pdf, tol_plan, tol_len, dec,
                                         inline_plotly, info=info, topo=topo)
    reports = (None, None)
    if make_reports:
        try:
            reports = build_reports(df1, df2, tol_pdf, tol_plan, info, out_dir, len(df_collar), len(df_plan), n_pdf, n_err,
                                    log=log, has_cert=has_cert, tol_len=tol_len, topo=topo, n_pend_plat=len(df_pend), n_integ=int((df_integ["Severidad"] != "Info").sum()))
        except Exception as e:
            log(f"[AVISO] No se pudieron generar los informes Word/PPT: {e}")
    log("✓ Validación terminada · entregables listos")
    log.save(os.path.join(out_dir, OUT_LOG))
    return {"df_plan_vs_collar": df2, "df_cert_vs_collar": df1, "df_integridad": df_integ, "df_pendientes": df_pend,
            "xlsx": xlsx, "html": htmlp, "html_preview": html_cdn, "reports": reports, "log": log, "has_cert": has_cert,
            "out_dir": out_dir, "topo": topo, "sustentos": sust}

