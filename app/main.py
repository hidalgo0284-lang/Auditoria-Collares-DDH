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

APP_NAME = "COLLAR·3D"
VERSION = "2.0.1"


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


EXTS = {"CSV": (".csv", ".txt"), "Excel": (".xlsx", ".xls", ".xlsm"), "PDF": (".pdf",), "DXF": (".dxf",)}


def stage_inputs(items, exts, dest):
    """Copia archivos / carpetas / .zip seleccionados a una carpeta de trabajo (carga masiva)."""
    shutil.rmtree(dest, ignore_errors=True)
    os.makedirs(dest)
    n = 0

    def put(name, data_path=None, data=None):
        nonlocal n
        base = os.path.basename(name)
        if not base or base.startswith("~$") or not base.lower().endswith(exts):
            return
        dst, k = os.path.join(dest, base), 1
        while os.path.exists(dst):
            stem, ext = os.path.splitext(base)
            dst, k = os.path.join(dest, f"{stem}_{k}{ext}"), k + 1
        if data_path:
            shutil.copy2(data_path, dst)
        else:
            with open(dst, "wb") as f:
                f.write(data)
        n += 1

    def put_zip(zp):
        with zipfile.ZipFile(zp) as z:
            for m in z.namelist():
                if "__MACOSX" in m or m.endswith("/"):
                    continue
                if m.lower().endswith(".zip"):
                    tmp = os.path.join(tempfile.mkdtemp(), os.path.basename(m))
                    with open(tmp, "wb") as f:
                        f.write(z.read(m))
                    put_zip(tmp)
                else:
                    put(m, data=z.read(m))

    for it in items:
        if os.path.isdir(it):
            for r, _, fs in os.walk(it):
                for f in fs:
                    p = os.path.join(r, f)
                    put_zip(p) if f.lower().endswith(".zip") else put(f, data_path=p)
        elif it.lower().endswith(".zip"):
            put_zip(it)
        elif os.path.isfile(it):
            put(it, data_path=it)
    return dest, n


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
        collar, n = stage_inputs(p["collar"], EXTS["PDF"], os.path.join(work, "collar_pdf"))
        log(f"Collar en PDF: {n} archivo(s) preparados")
    cert = None
    if p.get("validar_cert") and p.get("cert"):
        if p["modo_cert"] == "Individual" and len(p["cert"]) == 1 and os.path.isfile(p["cert"][0]) and not p["cert"][0].lower().endswith(".zip"):
            cert = p["cert"][0]
        else:
            cert, n = stage_inputs(p["cert"], EXTS[p["fmt_cert"]], os.path.join(work, "certificados"))
            log(f"Certificados ({p['modo_cert'].lower()}): {n} archivo(s) {p['fmt_cert']} preparados")
            if n == 0:
                log(f"[AVISO] No se encontraron archivos {p['fmt_cert']} en la selección de certificados.")
                cert = None
    class _L(E.Logger):
        def __call__(self, msg):
            super().__call__(msg)
            log(self.lines[-1], raw=True)

    lg = _L()
    res = E.run_audit(p["plan"], collar, p["out"], float(p["tol_plan"]), float(p["tol_len"]), int(p["dec"]),
                      fmt_collar=p["fmt_collar"], cert_src=cert, fmt_cert=p["fmt_cert"], tol_pdf=float(p["tol_cert"]),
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
        t = {"Excel": ("Excel (*.xlsx;*.xls;*.xlsm)",), "CSV": ("CSV (*.csv;*.txt)",), "PDF": ("PDF (*.pdf)",),
             "DXF": ("DXF (*.dxf)",), "ZIP": ("ZIP (*.zip)",), "SUST": ("CSV o Excel (*.csv;*.xlsx)",)}
        if what == "folder":
            return self._dialog("folder")
        types = list(t.get(fmt, ()))
        if multiple and fmt in ("CSV", "Excel", "PDF"):
            types = [f"{fmt} o ZIP ({t[fmt][0].split('(')[1][:-1]};*.zip)"] + types
        return self._dialog("open", multiple, types)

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
