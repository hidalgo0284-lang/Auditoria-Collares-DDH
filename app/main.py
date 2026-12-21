"""COLLAR·3D · aplicación de escritorio (Windows) para la validación de collares de sondajes.

Interfaz HTML (pywebview / WebView2) + motor Python (collar3d_engine.py, el mismo del notebook de Colab).

Uso:
    python app/main.py                      # abre la aplicación
    python app/main.py --cli PLAN COLLAR OUT [--cert RUTA --cert-fmt CSV] [--topo DXF] [--sust CSV]
                                            # ejecuta la validación sin interfaz (útil para probar el ejecutable)
"""
import argparse
import json
import os
import shutil
import sys
import tempfile
import threading
import traceback
import webbrowser
import zipfile
from collections import Counter

APP_NAME = "COLLAR·3D"

# Windows: la consola/salida usa cp1252 y no tiene caracteres como ◆ ✓ · → la validación no debe caerse por eso
for _s in ("stdout", "stderr"):
    _f = getattr(sys, _s, None)
    if _f is None:
        setattr(sys, _s, open(os.devnull, "w", encoding="utf-8"))
    else:
        try:
            _f.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
VERSION = "2.0.2"


def resource_path(*parts):
    """Ruta a recursos empaquetados (PyInstaller --onefile usa sys._MEIPASS)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *parts)


def config_path():
    root = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(root, "COLLAR3D")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "config.json")


def _setup_tesseract():
    """OCR opcional para PDF escaneados: usa Tesseract si está instalado en la PC."""
    try:
        import pytesseract
    except Exception:
        return
    for p in (r"C:\Program Files\Tesseract-OCR\tesseract.exe", r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe")):
        if p and os.path.isfile(p):
            pytesseract.pytesseract.tesseract_cmd = p
            return


EXTS = {"CSV": (".csv", ".txt", ".dat", ".prn", ".xyz", ".asc"), "Excel": (".xlsx", ".xls", ".xlsm"), "PDF": (".pdf",), "DXF": (".dxf",)}
ARCHIVES = (".zip", ".7z", ".rar")
KIND = {e: k for k, es in EXTS.items() if k != "DXF" for e in es}


def _long(p):
    """Rutas largas de Windows (> 260 caracteres)."""
    if sys.platform.startswith("win") and len(p) > 240 and not p.startswith("\\\\?\\"):
        return "\\\\?\\" + os.path.abspath(p)
    return p


def _kind(name):
    n = name.lower()
    if n.endswith(ARCHIVES):
        return "ARCHIVO"
    return KIND.get(os.path.splitext(n)[1], "")


def _extract_other(path, dest):
    """Extrae .7z / .rar con el tar.exe de Windows 10/11 (libarchive). Devuelve (ok, mensaje)."""
    import subprocess
    tar = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "tar.exe")
    tar = tar if os.path.isfile(tar) else shutil.which("bsdtar") or shutil.which("tar")
    if not tar:
        return False, "no hay extractor disponible"
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        r = subprocess.run([tar, "-xf", path, "-C", dest], capture_output=True, text=True, timeout=600, creationflags=flags)
        if r.returncode != 0:
            lines = [l for l in (r.stderr or r.stdout or "error al extraer").strip().splitlines() if l.strip()]
            return False, (lines[0] if lines else "error al extraer")[:160]
        return True, ""
    except Exception as e:
        return False, str(e)[:160]


def stage_inputs(items, dest, log=None):
    """Prepara la selección (archivos sueltos, carpetas con subcarpetas, .zip/.7z/.rar, incluso anidados):
    copia cada archivo soportado a dest/<CSV|Excel|PDF>. Devuelve (conteo por tipo, problemas)."""
    log = log or (lambda m: None)
    shutil.rmtree(dest, ignore_errors=True)
    for k in ("CSV", "Excel", "PDF"):
        os.makedirs(os.path.join(dest, k))
    count = Counter()
    issues = []
    otros = Counter()

    def put(name, data_path=None, data=None):
        base = os.path.basename(name.replace("\\", "/"))
        if not base or base.startswith("~$") or base.startswith("."):
            return
        k = _kind(base)
        if k in ("", "ARCHIVO"):
            ext = os.path.splitext(base)[1].lower() or "(sin extensión)"
            if base.lower() not in ("thumbs.db", "desktop.ini") and ext not in (".lnk", ".url", ".tmp", ".bak"):
                otros[ext] += 1
            return
        folder = os.path.join(dest, k)
        dst, n = os.path.join(folder, base), 1
        while os.path.exists(dst):
            stem, ext = os.path.splitext(base)
            dst, n = os.path.join(folder, f"{stem}_{n}{ext}"), n + 1
        try:
            if data_path:
                shutil.copyfile(_long(data_path), dst)
            else:
                with open(dst, "wb") as f:
                    f.write(data)
            count[k] += 1
        except Exception as e:
            issues.append(f"{base}: no se pudo copiar ({e})")

    def put_archive(path, depth=0):
        name = os.path.basename(path)
        if depth > 4:
            issues.append(f"{name}: demasiados comprimidos anidados")
            return
        if path.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(_long(path)) as z:
                    for info in z.infolist():
                        m = info.filename
                        if info.is_dir() or "__MACOSX" in m:
                            continue
                        try:
                            data = z.read(info)
                        except RuntimeError:
                            issues.append(f"{name} › {os.path.basename(m)}: protegido con contraseña")
                            continue
                        except NotImplementedError:
                            issues.append(f"{name}: método de compresión no soportado; vuelve a comprimirlo con Windows (Enviar a › Carpeta comprimida)")
                            return
                        if m.lower().endswith(ARCHIVES):
                            tmp = os.path.join(tempfile.mkdtemp(prefix="c3d_"), os.path.basename(m))
                            with open(tmp, "wb") as f:
                                f.write(data)
                            put_archive(tmp, depth + 1)
                        else:
                            put(m, data=data)
            except zipfile.BadZipFile:
                ok, msg = _try_other(path, depth)
                if not ok:
                    issues.append(f"{name}: ZIP dañado o no es un ZIP ({msg})")
        else:
            ok, msg = _try_other(path, depth)
            if not ok:
                issues.append(f"{name}: no se pudo extraer ({msg}). Extráelo manualmente o conviértelo a .zip")

    def _try_other(path, depth):
        tmp = tempfile.mkdtemp(prefix="c3d_x_")
        ok, msg = _extract_other(path, tmp)
        if ok:
            walk(tmp, depth + 1)
        return ok, msg

    def walk(folder, depth=0):
        errs = []
        for r, _, fs in os.walk(_long(folder), onerror=errs.append):
            for f in fs:
                p = os.path.join(r, f)
                put_archive(p, depth) if f.lower().endswith(ARCHIVES) else put(f, data_path=p)
        for e in errs:
            issues.append(f"No se pudo leer la carpeta {getattr(e, 'filename', '')}: {e.strerror if hasattr(e, 'strerror') else e}")

    for it in items:
        if os.path.isdir(_long(it)):
            walk(it)
        elif it.lower().endswith(ARCHIVES):
            put_archive(it)
        elif os.path.isfile(_long(it)):
            put(it, data_path=it)
        else:
            issues.append(f"No existe o no es accesible: {it}")
    for ext, n in otros.most_common(6):
        issues.append(f"{n} archivo(s) {ext} ignorados (formato no soportado)")
    return count, issues


def describe(count, issues):
    parts = [f"{count[k]} {k}" for k in ("CSV", "Excel", "PDF") if count.get(k)]
    return (" · ".join(parts) or "ningún archivo CSV, Excel o PDF"), issues


def prepare_certificates(items, fmt, work, log):
    """Carga masiva o individual → (carpeta o archivo a validar, formato efectivo)."""
    dest = os.path.join(work, "certificados")
    count, issues = stage_inputs(items, dest, log)
    txt, _ = describe(count, issues)
    log(f"Certificados encontrados: {txt}")
    for m in issues[:12]:
        log(f"Aviso: {m}")
    if count.get(fmt, 0) == 0:
        alt = max(("CSV", "Excel", "PDF"), key=lambda k: count.get(k, 0))
        if count.get(alt, 0) == 0:
            log(f"[AVISO] No se encontraron certificados en la selección ({fmt}, Excel ni PDF). Se omite el control de copiado.")
            return None, fmt
        log(f"Aviso: no hay archivos {fmt}; se validan los {count[alt]} archivo(s) {alt} encontrados.")
        fmt = alt
    return os.path.join(dest, fmt), fmt


def summarize(res):
    """Cifras para los indicadores de la interfaz."""
    d2, d1 = res["df_plan_vs_collar"], res["df_cert_vs_collar"]
    vc = d2["Dictamen"].value_counts().to_dict()
    comp = d2[d2["Estado"].isin(["DENTRO DE PLAN", "DESVIADO DEL PLAN"])]
    out = {"evaluados": int(len(d2)), "conformes": int(vc.get("CONFORME", 0)), "sustento": int(vc.get("CONFORME C/ SUSTENTO", 0)),
           "observados": int(vc.get("OBSERVADO", 0)), "no_conformes": int(vc.get("NO CONFORME", 0)) + int(vc.get("SIN PROGRAMA", 0)),
           "pendientes": int(vc.get("PENDIENTE", 0)) + int(len(res["df_pendientes"])),
           "desv2d_max": float(comp["Desviacion_2D"].max()) if len(comp) else None,
           "integridad": int((res["df_integridad"]["Severidad"] != "Info").sum()) if len(res["df_integridad"]) else 0,
           "has_cert": bool(res["has_cert"])}
    if res["has_cert"] and len(d1):
        out.update(cert_ok=int(d1["Estado"].isin(["OK", "CONFORME C/ SUSTENTO"]).sum()),
                   cert_bad=int((d1["Estado"] == "FUERA DE RANGO").sum()),
                   cert_sin=int((d1["Motivo"] == "Collar sin certificado").sum()),
                   cert_diag=int((d1["Diagnostico"] != "").sum()))
    files = [("HTML", "Dashboard COLLAR·3D (HTML)", res["html"]), ("XLSX", "Excel de auditoría (.xlsx)", res["xlsx"])]
    if res["reports"]:
        if res["reports"][0]:
            files.append(("DOCX", "Informe gerencial (Word)", res["reports"][0]))
        if res["reports"][1]:
            files.append(("PPTX", "Presentación gerencial (PPT)", res["reports"][1]))
    log_p = os.path.join(res["out_dir"], "Log_Auditoria_Collares.txt")
    if os.path.isfile(log_p):
        files.append(("LOG", "Registro de operaciones (.txt)", log_p))
    out["files"] = [{"tag": a, "name": b, "path": c} for a, b, c in files]
    out["out_dir"] = res["out_dir"]
    return out


def run_validation(p, log):
    """Ejecuta el motor con los parámetros de la interfaz."""
    import collar3d_engine as E
    work = os.path.join(tempfile.gettempdir(), "COLLAR3D_entrada")
    os.makedirs(work, exist_ok=True)
    # collar: un archivo (CSV/Excel) o PDF (archivos/carpeta/zip)
    collar = p["collar"][0] if p.get("collar") else ""
    if p["fmt_collar"] == "PDF":
        cnt, iss = stage_inputs(p["collar"], os.path.join(work, "collar"), log)
        collar = os.path.join(work, "collar", "PDF")
        log(f"Collar en PDF: {cnt.get('PDF', 0)} archivo(s) preparados")
    cert, fmt_cert = None, p["fmt_cert"]
    if p.get("validar_cert") and p.get("cert"):
        cert, fmt_cert = prepare_certificates(p["cert"], p["fmt_cert"], work, log)
    class _L(E.Logger):
        def __call__(self, msg):
            super().__call__(msg)
            log(self.lines[-1], raw=True)

    lg = _L()
    res = E.run_audit(p["plan"], collar, p["out"], float(p["tol_plan"]), float(p["tol_len"]), int(p["dec"]),
                      fmt_collar=p["fmt_collar"], cert_src=cert, fmt_cert=fmt_cert, tol_pdf=float(p["tol_cert"]),
                      tol_dup=float(p["tol_dup"]), pair_ids=bool(p["pair_ids"]), inline_plotly=bool(p["offline"]),
                      info={"proyecto": p.get("proyecto", ""), "autor": p.get("autor", ""), "cliente": p.get("cliente", ""),
                            "area": "Área de Geología"},
                      make_reports=bool(p["reports"]), log=lg,
                      topo_path=(p.get("topo") or None) if p.get("cargar_topo") else None,
                      topo_interval=float(p.get("topo_eq") or 0), topo_layers=p.get("topo_capas", ""),
                      topo_max_vertices=int(p.get("topo_max") or 60000),
                      sustentos_path=p.get("sust") or None)
    return res


class Api:
    def __init__(self):
        # IMPORTANTE: atributos privados (con "_"). pywebview expone a JavaScript todo atributo público del
        # objeto js_api y lo recorre recursivamente; si la ventana fuera pública recorrería los objetos nativos
        # de Windows y la interfaz quedaría "No responde".
        self._window = None
        self._busy = False

    # ------------------------------------------------------------------ diálogos
    def _dialog(self, kind, multiple=False, types=()):
        import webview
        FD = getattr(webview, "FileDialog", None)
        OPEN = FD.OPEN if FD else webview.OPEN_DIALOG
        FOLDER = FD.FOLDER if FD else webview.FOLDER_DIALOG
        ft = tuple(types) + ("Todos los archivos (*.*)",)
        try:
            if kind == "folder":
                r = self._window.create_file_dialog(FOLDER)
            else:
                r = self._window.create_file_dialog(OPEN, allow_multiple=multiple, file_types=ft)
        except Exception as e:
            self._js("log", f"[--:--:--] [ERROR] No se pudo abrir el selector de archivos: {e}")
            return []
        if not r:
            return []
        return [r] if isinstance(r, str) else list(r)

    def pick(self, what, fmt="", multiple=False):
        t = {"Excel": "Excel (*.xlsx;*.xls;*.xlsm)", "CSV": "CSV y texto (*.csv;*.txt;*.dat;*.prn;*.xyz;*.asc)", "PDF": "PDF (*.pdf)",
             "DXF": "DXF (*.dxf)", "SUST": "CSV o Excel (*.csv;*.xlsx;*.xls)"}
        if what == "folder":
            return self._dialog("folder")
        if what == "cert":     # certificados: todo lo soportado + comprimidos, para no ocultar nada
            types = ["Certificados y comprimidos (*.csv;*.txt;*.dat;*.prn;*.xyz;*.asc;*.xlsx;*.xls;*.xlsm;*.pdf;*.zip;*.7z;*.rar)",
                     t.get(fmt, t["CSV"]), "Comprimidos (*.zip;*.7z;*.rar)"]
        else:
            types = [t[fmt]] if fmt in t else []
            if multiple and fmt == "PDF":
                types = ["PDF o comprimidos (*.pdf;*.zip;*.7z;*.rar)"] + types
        return self._dialog("open", multiple, types)

    def scan(self, items):
        """Inventario rápido de la selección (lo que se validará) para mostrarlo en la interfaz."""
        try:
            work = tempfile.mkdtemp(prefix="c3d_scan_")
            count, issues = stage_inputs(items, os.path.join(work, "s"))
            shutil.rmtree(work, ignore_errors=True)
            txt, iss = describe(count, issues)
            return {"txt": txt, "issues": iss[:8], "count": dict(count)}
        except Exception as e:
            return {"txt": f"no se pudo revisar la selección: {e}", "issues": [], "count": {}}

    # ------------------------------------------------------------------ configuración
    def load_config(self):
        try:
            with open(config_path(), encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def save_config(self, cfg):
        try:
            with open(config_path(), "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        return True

    def info(self):
        return {"app": APP_NAME, "version": VERSION, "home": os.path.expanduser("~")}

    # ------------------------------------------------------------------ ejecución
    def _js_raw(self, code):
        try:
            self._window.evaluate_js(code)
        except Exception:
            pass

    def _js(self, fn, payload):
        try:
            self._window.evaluate_js(f"window.C3D && C3D.{fn}({json.dumps(payload, ensure_ascii=False)})")
        except Exception:
            pass

    def start(self, params):
        if self._busy:
            return {"ok": False, "msg": "Ya hay una validación en curso."}
        for k, nm in (("plan", "el programa (Plan DDH)"), ("collar", "el collar master"), ("out", "la carpeta de salida")):
            if not params.get(k):
                return {"ok": False, "msg": f"Falta seleccionar {nm}."}
        self.save_config(params)
        self._busy = True

        def log(msg, raw=False):
            self._js("log", msg if raw else f"[--:--:--] {msg}")

        def worker():
            self._js_raw("window.C3D_PAUSE=true")
            try:
                res = run_validation(params, log)
                self._js("done", summarize(res))
            except Exception as e:
                import logging
                logging.getLogger("COLLAR3D").error("Fallo en la validación", exc_info=True)
                self._js("fail", f"{type(e).__name__}: {e}\n{traceback.format_exc(limit=3)}")
            finally:
                self._busy = False
                self._js_raw("window.C3D_PAUSE=false")

        threading.Thread(target=worker, daemon=True).start()
        return {"ok": True}

    def open_path(self, path):
        if not path or not os.path.exists(path):
            return False
        if path.lower().endswith(".html"):
            webbrowser.open("file:///" + os.path.abspath(path).replace("\\", "/"))
        elif sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}" >/dev/null 2>&1 &')
        return True


def _setup_logging():
    """Registro de errores en %APPDATA%\\COLLAR3D\\app.log (útil para diagnosticar en otra PC)."""
    import logging
    logging.basicConfig(filename=os.path.join(os.path.dirname(config_path()), "app.log"), level=logging.WARNING,
                        format="%(asctime)s %(levelname)s %(name)s: %(message)s", encoding="utf-8")
    sys.excepthook = lambda t, v, tb: logging.getLogger("COLLAR3D").error("Error no controlado", exc_info=(t, v, tb))


def main_gui():
    import webview
    _setup_logging()
    _setup_tesseract()
    api = Api()
    win = webview.create_window(f"{APP_NAME} · Validación de Collares de Sondajes · Minera Chinalco Perú", resource_path("ui", "index.html"),
                                js_api=api, width=1560, height=960, min_size=(1100, 720), background_color="#030a16",
                                resizable=True, maximized=True, text_select=True)
    api._window = win
    gui = "edgechromium" if sys.platform.startswith("win") else None   # Windows: motor Edge WebView2 (nunca IE/mshtml)
    webview.start(gui=gui, debug=bool(os.environ.get("COLLAR3D_DEBUG")), private_mode=False)


def main_cli(argv):
    ap = argparse.ArgumentParser(description="COLLAR·3D sin interfaz")
    ap.add_argument("--cli", nargs=3, metavar=("PLAN", "COLLAR", "OUT"))
    ap.add_argument("--fmt-collar", default="CSV")
    ap.add_argument("--cert", nargs="*")
    ap.add_argument("--cert-fmt", default="CSV")
    ap.add_argument("--modo", default="Masiva")
    ap.add_argument("--topo")
    ap.add_argument("--sust")
    ap.add_argument("--no-reports", action="store_true")
    a = ap.parse_args(argv)
    plan, collar, out = a.cli
    p = {"plan": plan, "collar": [collar], "out": out, "fmt_collar": a.fmt_collar, "validar_cert": bool(a.cert), "cert": a.cert or [],
         "fmt_cert": a.cert_fmt, "modo_cert": a.modo, "tol_plan": 15, "tol_len": 10, "dec": 2, "tol_cert": 0.01, "tol_dup": 2,
         "pair_ids": True, "offline": True, "reports": not a.no_reports, "cargar_topo": bool(a.topo), "topo": a.topo, "sust": a.sust,
         "proyecto": "MREDP 2026", "autor": "Área de Geología", "cliente": "Minera Chinalco Perú S.A."}
    res = run_validation(p, lambda m, raw=False: None if raw else print(m, flush=True))
    print(json.dumps(summarize(res), ensure_ascii=False, indent=1))


if __name__ == "__main__":
    if "--cli" in sys.argv:
        main_cli(sys.argv[1:])
    else:
        main_gui()
