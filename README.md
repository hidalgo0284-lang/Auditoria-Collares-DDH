# COLLAR·3D · Validación de collares de sondajes

**Minera Chinalco Perú S.A. · Mina Toromocho · Área de Geología**

Aplicación de escritorio (Windows) y notebook de Google Colab para el QA/QC de collares de sondajes diamantinos:

| Control | Qué compara |
|---|---|
| **Ejecutado vs Programado** | Collar master (`HOLEID, EAST, NORTH, RL, DEPTH`) vs Plan DDH (`DDHID, PLAT, ESTE, NORTE, ELEV, LENGTH, DIP, AZIMUTH`): ΔE, ΔN, ΔZ, Δ2D/3D, plataforma más cercana, IDs con error de digitación |
| **Longitud** | DEPTH perforado vs LENGTH programado (± %) |
| **Ejecutado vs Certificados** | Control de copiado: cada collar del collar master vs su certificado (PDF, Excel o CSV · carga masiva o individual). Diagnostica dígito distinto, dígitos transpuestos, E/N intercambiados e ID cruzado |
| **Integridad de datos** | Formato de IDs, duplicados, vacíos, collares superpuestos, plataformas pendientes |
| **Conformes con sustento** | Check por DDH en el dashboard para aceptar un sondaje como **CONFORME C/ SUSTENTO** (con detalle del sustento); se exporta a CSV y se recarga en la siguiente corrida |
| **Topografía DXF** (opcional) | Curvas de nivel o TIN en la vista en planta y 3D, con check para mostrar u ocultar |

Entregables: dashboard HTML (offline), Excel de auditoría, informe Word, presentación PPT y log.

---

## 1 · Compilar el .exe con GitHub (sin instalar nada en tu PC)

1. Crea un repositorio nuevo en GitHub (privado), p. ej. `COLLAR3D`.
2. Sube **todo el contenido de esta carpeta** (incluida la carpeta oculta `.github`). Desde la web: *Add file → Upload files* y arrastra las carpetas; o con Git:
   ```bash
   git init
   git add .
   git commit -m "COLLAR3D v2.0.2"
   git branch -M main
   git remote add origin https://github.com/<tu-usuario>/COLLAR3D.git
   git push -u origin main
   ```
3. Abre la pestaña **Actions**: el flujo **«Compilar COLLAR3D (Windows)»** se ejecuta solo (≈ 8–12 min).
4. Al terminar, entra a la ejecución → sección **Artifacts** → descarga **COLLAR3D-windows** (contiene `COLLAR3D.exe`).
5. Para publicar una versión descargable: crea una etiqueta `v2.0.2` (*Releases → Draft a new release → Choose a tag: v2.0.2*). El flujo adjunta `COLLAR3D-windows.zip` a la versión.

> Puedes relanzar la compilación cuando quieras desde *Actions → Compilar COLLAR3D (Windows) → Run workflow*.

## 2 · Usar la aplicación

1. Ejecuta `COLLAR3D.exe` (la primera apertura tarda unos segundos: el .exe se descomprime).
2. **01** Plan DDH (.xlsx) · **02** Collar master (CSV / Excel / PDF) · **03** Certificados (PDF / Excel / CSV · *Masiva*: varios archivos, .zip o carpeta · *Individual*: un archivo) · **04** Topografía DXF (opcional) · **05** Sustentos (opcional) · **06** Carpeta de salida · **07** Parámetros.
3. **INICIAR VALIDACIÓN** → avance por pasos, registro de operaciones e indicadores; los entregables se abren desde la lista.
4. En el dashboard HTML marca **✔ Sust.** en los DDH con sustento, detalla el sustento y usa **Exportar sustentos**; en la siguiente corrida cárgalo en el paso **05**.

La aplicación recuerda tus rutas y parámetros (`%APPDATA%\COLLAR3D\config.json`) y abre maximizada.

**Certificados (paso 03):** en carga *Masiva* puedes seleccionar varios archivos, carpetas completas (con subcarpetas) o comprimidos `.zip`, `.7z` o `.rar` (también comprimidos dentro de comprimidos); en *Individual*, un archivo o un comprimido. Al seleccionar, la app muestra qué encontró («Encontrados: 51 CSV…») y avisa de lo que no pudo leer (ZIP con contraseña, RAR dañado, formatos no soportados). Si eliges CSV y solo hay Excel o PDF, valida con el formato encontrado y lo indica. Los `.7z` y `.rar` se extraen con el `tar.exe` incluido en Windows 10/11.

**Si algo falla:** revisa `%APPDATA%\COLLAR3D\app.log` (registro de errores). Para ver la consola de desarrollo de la interfaz, ejecuta con la variable `COLLAR3D_DEBUG=1`.

**Requisitos de Windows:** Windows 10/11 con *Microsoft Edge WebView2 Runtime* (ya viene instalado en Windows 11 y en Windows 10 actualizado).
**PDF escaneados (opcional):** instala [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) en la ruta por defecto; la app lo detecta sola. Los PDF con texto no lo necesitan.

## 3 · Ejecutar desde el código (desarrollo)

```bash
python -m venv .venv && .venv\Scripts\activate
pip install -r requirements.txt
python app/main.py
```

Modo sin interfaz (pruebas):
```bash
python app/main.py --cli Plan_v5.xlsx Collar.csv salida --cert carpeta_certificados --cert-fmt CSV --topo topo.dxf --sust Sustentos_COLLAR3D.csv
```

## Estructura

```
app/main.py               ventana (pywebview) + API: selección de archivos, ejecución en segundo plano, apertura de entregables
                          (nota: los atributos internos de la clase Api deben empezar con "_": pywebview expone a JavaScript
                          todo atributo público y, si expone la ventana, la interfaz se congela en Windows)
app/collar3d_engine.py    motor de validación (el mismo de la celda 3 del notebook)
app/ui/index.html         interfaz futurista (generada desde scripts/index.template.html)
assets/collar3d.ico       ícono
collar3d.spec             configuración de PyInstaller (un solo .exe, sin consola)
.github/workflows/        compilación automática en GitHub Actions (windows-latest)
colab/                    notebook de Google Colab equivalente
scripts/build_ui.py       regenera app/ui/index.html si se edita la plantilla
```

Si actualizas el motor en Colab, copia la celda 3 a `app/collar3d_engine.py` (sin la línea `#@title` ni el `print` final).

`.gitignore` excluye CSV, Excel, PDF y DXF para no subir datos del proyecto al repositorio.
