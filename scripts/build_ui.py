"""Genera app/ui/index.html a partir de la plantilla (inserta el globo y la máscara de continentes).
Solo es necesario si se edita scripts/index.template.html o el globo del dashboard."""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
eng = open(os.path.join(ROOT, "app", "collar3d_engine.py"), encoding="utf-8").read()
land = eng.split('LAND_B64 = "', 1)[1].split('"', 1)[0]
tpl = eng.split('HTML_TEMPLATE = r"""', 1)[1]
globe = tpl[tpl.index("const LAND=(function()"):tpl.index("/* ================= CÁLCULO")]
html = open(os.path.join(ROOT, "scripts", "index.template.html"), encoding="utf-8").read()
html = html.replace("__LAND__", land).replace("__GLOBEJS__", globe)
open(os.path.join(ROOT, "app", "ui", "index.html"), "w", encoding="utf-8").write(html)
print("app/ui/index.html generado")
