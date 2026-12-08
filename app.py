"""
App Streamlit del pipeline de limpieza de datos de ventas.

Reutiliza la lógica de `inicio.py`: sube un Excel o un CSV (o usa el dataset
de ejemplo del repositorio), ejecuta la limpieza completa y ofrece los
resultados (archivo limpio, informe PDF y gráficos) para descarga.
"""

import io
import os
import tempfile
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

import matplotlib

matplotlib.use("Agg")  # backend sin pantalla, antes de importar pyplot

import pandas as pd
import streamlit as st

from inicio import (
    EXPLICACIONES_GRAFICOS,
    clean_transaction_data,
    generar_informe_pdf,
)

REPO_DIR = Path(__file__).resolve().parent
SAMPLE_FILE = REPO_DIR / "db_for_cleanning.xlsx"

GRAFICOS = [
    ("price_per_unit_hist.png", "Precios por unidad"),
    ("quantity_hist.png", "Cantidades"),
    ("payment_method_bar.png", "Métodos de pago"),
    ("boxplot_price_per_unit.png", "Boxplot de precios"),
    ("boxplot_quantity.png", "Boxplot de cantidades"),
    ("top_locations.png", "Ubicaciones principales"),
    ("transacciones_por_mes.png", "Transacciones por mes"),
]

COLUMNAS_ESPERADAS = (
    "Item, Quantity, Price Per Unit, Total Spent, Payment Method, "
    "Location, Transaction Date"
)

# Esquema que debe cumplir el archivo subido (nombres exactos, en inglés).
SCHEMA = [
    (
        "Item",
        "Texto",
        "impute",
        "Nombre del producto. Los vacíos quedan como Miscellaneous.",
    ),
    (
        "Quantity",
        "Número",
        "derive",
        "Cantidad por unidad. Si falta, se deriva de Total Spent ÷ Price Per Unit.",
    ),
    (
        "Price Per Unit",
        "Número",
        "impute",
        "Precio unitario (acepta coma o punto decimal). Si falta, se toma el valor más frecuente del mismo producto.",
    ),
    (
        "Total Spent",
        "Número",
        "recalc",
        "Total de la línea. Siempre se recalcula como Quantity × Price Per Unit.",
    ),
    (
        "Payment Method",
        "Texto",
        "impute",
        "Método de pago. Los vacíos quedan como Not Specified.",
    ),
    (
        "Location",
        "Texto",
        "impute",
        "Ubicación de la venta. Los vacíos quedan como Undefined.",
    ),
    (
        "Transaction Date",
        "Fecha",
        "report",
        "Fecha de la transacción (dd/mm/aa). Las vacías se completan con la fecha promedio.",
    ),
]

TAG_LABELS = {
    "impute": ("Se imputa", "p-tag-impute"),
    "derive": ("Se deriva", "p-tag-derive"),
    "recalc": ("Se recalcula", "p-tag-recalc"),
    "report": ("Se completa", "p-tag-report"),
}

REGLAS = [
    "Las 7 columnas deben llamarse exactamente igual (en inglés)",
    "Los valores ERROR y UNKNOWN se tratan como vacíos",
    "Se aceptan números con punto o coma decimal",
    "Precios válidos: 0,01 – 10.000 · Cantidades: 1 – 1.000",
    "Los duplicados se eliminan automáticamente",
]

CUSTOM_CSS = """
<style>
/* ---------- Hero ---------- */
.p-hero {
  background: linear-gradient(135deg, #0f172a 0%, #115e59 58%, #0f766e 100%);
  border-radius: 16px;
  padding: clamp(24px, 4vw, 40px);
  margin-top: 8px;
  color: #f8fafc;
}
.p-hero .p-eyebrow {
  font-size: 0.72rem;
  font-weight: 700;
  letter-spacing: 0.14em;
  text-transform: uppercase;
  color: #5eead4;
  margin-bottom: 10px;
}
.p-hero h1 {
  color: #ffffff;
  font-size: clamp(1.7rem, 3vw, 2.3rem);
  font-weight: 800;
  letter-spacing: -0.02em;
  line-height: 1.15;
  margin: 0;
}
.p-hero p {
  color: #cbd5e1;
  font-size: 0.98rem;
  max-width: 64ch;
  margin: 12px 0 0;
  line-height: 1.55;
}
.p-chips {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  margin-top: 18px;
}
.p-chips span {
  background: rgba(255, 255, 255, 0.12);
  border: 1px solid rgba(255, 255, 255, 0.22);
  color: #e2e8f0;
  border-radius: 999px;
  padding: 5px 12px;
  font-size: 0.76rem;
  font-weight: 600;
}

/* ---------- Encabezados ---------- */
.p-step {
  display: flex;
  align-items: center;
  gap: 10px;
  margin-top: 34px;
  margin-bottom: 2px;
}
.p-num {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 26px;
  height: 26px;
  border-radius: 50%;
  background: #0f766e;
  color: #ffffff;
  font-size: 0.8rem;
  font-weight: 700;
  flex: none;
}
.p-title {
  font-size: 1.05rem;
  font-weight: 800;
  color: #0f172a;
}
.p-hint {
  color: #64748b;
  font-size: 0.86rem;
  margin: 4px 0 0;
  line-height: 1.5;
}
.p-sub {
  font-size: 0.78rem;
  font-weight: 800;
  letter-spacing: 0.08em;
  text-transform: uppercase;
  color: #475569;
  margin-top: 26px;
  margin-bottom: 8px;
}

/* ---------- Esquema ---------- */
.p-schema {
  background: #f8fafc;
  border: 1px solid #e2e8f0;
  border-radius: 14px;
  padding: 4px 18px 12px;
  overflow-x: auto;
  margin-top: 8px;
}
.p-schema table {
  width: 100%;
  border-collapse: collapse;
  font-size: 0.86rem;
}
.p-schema th {
  text-align: left;
  color: #64748b;
  font-size: 0.7rem;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  padding: 14px 10px 8px;
  border-bottom: 1px solid #e2e8f0;
}
.p-schema td {
  padding: 9px 10px;
  border-bottom: 1px solid #eef2f7;
  color: #334155;
  vertical-align: top;
  line-height: 1.45;
}
.p-schema tr:last-child td { border-bottom: none; }
.p-schema code {
  background: #e2e8f0;
  color: #0f172a;
  padding: 1px 6px;
  border-radius: 5px;
  font-size: 0.78rem;
  font-weight: 600;
}
.p-tag {
  display: inline-block;
  border-radius: 999px;
  padding: 2px 9px;
  font-size: 0.68rem;
  font-weight: 700;
  white-space: nowrap;
}
.p-tag-impute { background: #ccfbf1; color: #0f766e; }
.p-tag-derive { background: #dbeafe; color: #1d4ed8; }
.p-tag-recalc { background: #e0e7ff; color: #4338ca; }
.p-tag-report { background: #fef3c7; color: #b45309; }
.p-rules {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  margin-top: 12px;
}
.p-rules span {
  background: #ffffff;
  border: 1px solid #e2e8f0;
  color: #475569;
  border-radius: 8px;
  padding: 6px 11px;
  font-size: 0.75rem;
  font-weight: 600;
}

/* ---------- Métricas ---------- */
[data-testid="stMetric"] {
  background: #f8fafc;
  border: 1px solid #e2e8f0;
  border-radius: 12px;
  padding: 14px 16px;
}
[data-testid="stMetricLabel"] {
  color: #64748b;
  font-weight: 600;
}
[data-testid="stMetricValue"] {
  color: #0f172a;
  font-weight: 700;
}

/* ---------- Botones ---------- */
[data-testid="stBaseButton-primary"],
.stButton button[kind="primary"] {
  background: #0f766e !important;
  border: 1px solid #0f766e !important;
  color: #ffffff !important;
  font-weight: 700;
}
[data-testid="stBaseButton-primary"]:hover,
.stButton button[kind="primary"]:hover {
  background: #115e59 !important;
  border-color: #115e59 !important;
  color: #ffffff !important;
}
[data-testid="stBaseButton-secondary"],
.stButton button[kind="secondary"] {
  border: 1px solid #cbd5e1 !important;
  color: #334155 !important;
  font-weight: 600;
}
[data-testid="stDownloadButton"] button {
  border: 1px solid #0f766e !important;
  background: #ffffff !important;
  color: #0f766e !important;
  font-weight: 700;
}
[data-testid="stDownloadButton"] button:hover {
  background: #f0fdfa !important;
  border-color: #115e59 !important;
  color: #115e59 !important;
}

/* ---------- Carga de archivo ---------- */
[data-testid="stFileUploaderDropzone"] {
  border: 1.5px dashed #94a3b8 !important;
  border-radius: 12px !important;
  background: #f8fafc !important;
}

/* ---------- Alertas (testid real: stAlertContainer > stAlertContent*) ---------- */
[data-testid="stAlertContainer"] {
  border-radius: 10px;
  border-width: 1px;
}
[data-testid="stAlertContentSuccess"] { color: #0f766e !important; }
[data-testid="stAlertContentInfo"] { color: #475569 !important; }

/* ---------- Responsive ---------- */
@media (max-width: 700px) {
  [data-testid="stHorizontalBlock"] {
    flex-wrap: wrap !important;
  }
  [data-testid="stColumn"] {
    min-width: 100% !important;
    flex: 1 1 100% !important;
  }
  .p-hero {
    padding: 20px 16px !important;
    border-radius: 12px;
  }
  .p-chips span {
    font-size: 0.7rem;
    padding: 4px 10px;
  }
  .p-schema {
    padding: 4px 10px 10px;
  }
  .p-schema table {
    font-size: 0.78rem;
  }
  .p-schema th,
  .p-schema td {
    padding-left: 6px;
    padding-right: 6px;
  }
  .p-step {
    margin-top: 26px;
  }
}
</style>
"""

# Overrides para el modo oscuro (se agregan a CUSTOM_CSS cuando está activo)
DARK_CSS = """
<style>
.stApp {
  background-color: #0b1220 !important;
  color: #cbd5e1 !important;
}
/* Barra superior / toolbar de Streamlit: en base light queda blanca */
header[data-testid="stHeader"],
[data-testid="stDecoration"],
.stApp > header {
  background: #0b1220 !important;
  border-bottom: none !important;
}
[data-testid="stMainBlockContainer"],
[data-testid="stAppViewBlockContainer"] {
  background: transparent !important;
}
.stApp h1, .stApp h2, .stApp h3, .stApp h4 {
  color: #f8fafc !important;
}
[data-testid="stAppViewBlockContainer"] p,
[data-testid="stAppViewBlockContainer"] li,
[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] li {
  color: #cbd5e1 !important;
}
[data-testid="stCaptionContainer"] {
  color: #94a3b8 !important;
}
hr { border-color: #263449 !important; }

/* Bloques propios */
.p-title { color: #e2e8f0 !important; }
.p-hint, .p-sub { color: #94a3b8 !important; }
.p-schema {
  background: #111c30 !important;
  border-color: #263449 !important;
}
.p-schema th {
  color: #94a3b8 !important;
  border-bottom-color: #263449 !important;
}
.p-schema td {
  color: #cbd5e1 !important;
  border-bottom-color: #1c2941 !important;
}
.p-schema code {
  background: #1c2941 !important;
  color: #5eead4 !important;
}
.p-rules span {
  background: #111c30 !important;
  border-color: #263449 !important;
  color: #cbd5e1 !important;
}

/* Métricas */
[data-testid="stMetric"] {
  background: #111c30 !important;
  border-color: #263449 !important;
}
[data-testid="stMetricLabel"] { color: #94a3b8 !important; }
[data-testid="stMetricValue"] { color: #f8fafc !important; }

/* Botones */
[data-testid="stBaseButton-secondary"],
.stButton button[kind="secondary"] {
  background: transparent !important;
  border-color: #475569 !important;
  color: #e2e8f0 !important;
}
[data-testid="stDownloadButton"] button {
  background: transparent !important;
  border-color: #0f766e !important;
  color: #2dd4bf !important;
}
[data-testid="stDownloadButton"] button:hover {
  background: #0f2f2e !important;
  color: #5eead4 !important;
}

/* Carga de archivo */
[data-testid="stFileUploaderDropzone"] {
  background: #111c30 !important;
  border-color: #475569 !important;
  color: #cbd5e1 !important;
}
[data-testid="stFileUploaderDropzone"] p,
[data-testid="stFileUploaderDropzone"] span,
[data-testid="stFileUploaderDropzone"] label,
[data-testid="stFileUploaderDropzone"] strong {
  color: #cbd5e1 !important;
}
[data-testid="stFileUploaderDropzone"] svg {
  color: #94a3b8 !important;
  stroke: #94a3b8 !important;
}

/* Alertas (testid real: stAlertContainer > stAlertContent*) */
[data-testid="stAlertContainer"] {
  background: #111c30 !important;
  border-color: #263449 !important;
}
[data-testid="stAlertContentSuccess"] { color: #5eead4 !important; }
[data-testid="stAlertContentInfo"] { color: #7dd3fc !important; }
[data-testid="stAlertContentError"] { color: #fca5a5 !important; }
[data-testid="stAlertContentWarning"] { color: #fcd34d !important; }
[data-testid="stAlertContainer"] p,
[data-testid="stAlertContainer"] li,
[data-testid="stAlertContainer"] span {
  color: inherit !important;
}
[data-testid="stAlertContainer"] svg {
  color: inherit !important;
  stroke: currentColor !important;
}

/* Sidebar */
[data-testid="stSidebar"] {
  background-color: #0f172a !important;
}
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] li,
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] a {
  color: #cbd5e1 !important;
}
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
  color: #f8fafc !important;
}

/* Expander y registro (log) */
[data-testid="stExpander"] {
  background: #111c30 !important;
  border-color: #263449 !important;
}
[data-testid="stExpander"] summary,
[data-testid="stExpander"] summary span {
  color: #e2e8f0 !important;
}
[data-testid="stExpander"] summary:hover {
  background: #1c2941 !important;
}
[data-testid="stExpander"] summary svg {
  color: #94a3b8 !important;
  stroke: currentColor !important;
}
/* st.text renderiza un div interno (StyledText) con color propio del tema:
   hay que forzar también a los hijos o el texto queda invisible en oscuro */
[data-testid="stText"],
[data-testid="stText"] * {
  background: #0f172a !important;
  color: #cbd5e1 !important;
}
pre,
pre * {
  background: #0f172a !important;
  color: #cbd5e1 !important;
}
[data-testid="stText"] pre,
[data-testid="stText"] pre span,
[data-testid="stText"] code,
[data-testid="stText"] span {
  color: #cbd5e1 !important;
}

/* Botón de colapsar sidebar y chevron de selects */
[data-testid="stSidebarCollapseButton"],
[data-testid="stBaseButton-headerNoPadding"],
[data-testid="stBaseButton-headerNoPadding"] span {
  color: #94a3b8 !important;
}
[data-testid="stSidebarCollapseButton"] svg,
[data-testid="stBaseButton-headerNoPadding"] svg {
  color: #94a3b8 !important;
  stroke: currentColor !important;
}
[data-baseweb="select"] svg {
  color: #94a3b8 !important;
  stroke: currentColor !important;
}

/* Inputs */
[data-baseweb="input"], [data-baseweb="select"] {
  background-color: #111c30 !important;
  border-color: #334155 !important;
}
[data-baseweb="input"] input,
[data-baseweb="select"] input {
  color: #e2e8f0 !important;
}
[data-baseweb="menu"] { background: #111c30 !important; }
[data-baseweb="menu"] li { color: #e2e8f0 !important; }

/* Tabla de datos */
[data-testid="stDataFrame"] { border-color: #334155 !important; }
[data-testid="stDataFrameHeader"] { color: #e2e8f0 !important; }
</style>
"""

st.set_page_config(
    page_title="Limpieza de datos de ventas",
    page_icon="🧹",
    layout="wide",
)


def step_header(numero: int, titulo: str, hint: str | None = None) -> None:
    """Encabezado numerado de sección."""
    html = (
        f'<div class="p-step"><span class="p-num">{numero}</span>'
        f'<span class="p-title">{titulo}</span></div>'
    )
    if hint:
        html += f'<p class="p-hint">{hint}</p>'
    st.markdown(html, unsafe_allow_html=True)


def sub_header(titulo: str) -> None:
    """Subtítulo en mayúsculas dentro de la sección de resultados."""
    st.markdown(f'<div class="p-sub">{titulo}</div>', unsafe_allow_html=True)


def render_schema() -> None:
    """Tabla del esquema que debe cumplir el archivo subido."""
    filas = ""
    for columna, tipo, clave, desc in SCHEMA:
        etiqueta, clase = TAG_LABELS[clave]
        filas += (
            "<tr>"
            f"<td><code>{columna}</code></td>"
            f"<td>{tipo}</td>"
            f'<td><span class="p-tag {clase}">{etiqueta}</span></td>'
            f"<td>{desc}</td>"
            "</tr>"
        )

    st.markdown(
        f"""
        <div class="p-schema">
          <table>
            <thead>
              <tr>
                <th>Columna</th>
                <th>Tipo</th>
                <th>Faltantes</th>
                <th>Qué hace el pipeline</th>
              </tr>
            </thead>
            <tbody>{filas}</tbody>
          </table>
        </div>
        """,
        unsafe_allow_html=True,
    )

    reglas = "".join(f"<span>{regla}</span>" for regla in REGLAS)
    st.markdown(f'<div class="p-rules">{reglas}</div>', unsafe_allow_html=True)


def preparar_workdir(datos: bytes, nombre: str) -> Path:
    """Crea un directorio temporal de trabajo con el archivo a procesar."""
    workdir = Path(tempfile.mkdtemp(prefix="limpieza-"))
    ext = Path(nombre).suffix.lower() or ".xlsx"
    (workdir / f"datos{ext}").write_bytes(datos)
    return workdir


def log_legible(log: str) -> str:
    """Conserva las fases y el reporte final; oculta el detalle fila a fila."""
    lineas = [ln for ln in log.splitlines() if not ln.startswith("Fila ")]
    return "\n".join(lineas).strip()


def ejecutar_pipeline(workdir: Path, archivo: Path, hoja: str):
    """Corre limpieza + informe PDF dentro de workdir; devuelve df, stats y log."""
    log = io.StringIO()
    cwd_anterior = os.getcwd()
    os.chdir(workdir)  # los gráficos y el PDF se escriben en workdir
    try:
        with redirect_stdout(log):
            df, stats = clean_transaction_data(str(archivo), sheet_name=hoja)
            generar_informe_pdf(
                df, stats, output_pdf=str(workdir / "informe_analisis.pdf")
            )
    finally:
        os.chdir(cwd_anterior)
    return df, stats, log_legible(log.getvalue())


def empaquetar(workdir: Path) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(workdir.iterdir()):
            if path.is_file():
                zf.write(path, path.name)
    return buffer.getvalue()


def reiniciar():
    for clave in ("datos_bytes", "datos_nombre", "workdir", "archivo", "hojas", "resultado"):
        st.session_state.pop(clave, None)


# ---------------------------------------------------------------- lateral
with st.sidebar:
    st.toggle(
        "🌙 Modo oscuro",
        key="dark_mode",
        help="Alterna entre el tema claro y el tema oscuro",
    )
    st.markdown("### Cómo funciona")
    st.markdown(
        "1. **Revisa el esquema** que debe tener tu archivo.\n\n"
        "2. **Sube tu Excel o CSV** (o usa el de ejemplo) y elige la hoja.\n\n"
        "3. **Ejecuta la limpieza** y descarga los resultados."
    )
    st.markdown("### Sobre tus datos")
    st.caption(
        "El archivo se procesa en el servidor de esta demo y no se conserva "
        "tras la ejecución: cada corrida usa un directorio temporal."
    )
    st.markdown("---")
    st.markdown(
        "[Ver repositorio en GitHub](https://github.com/JCAM2327/"
        "data-cleaning-sales-pipeline)"
    )

# CSS según el tema elegido (claro u oscuro)
st.markdown(
    CUSTOM_CSS + (DARK_CSS if st.session_state.get("dark_mode") else ""),
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- hero
st.markdown(
    """
    <div class="p-hero">
      <div class="p-eyebrow">Demo interactiva · Pipeline del repositorio</div>
      <h1>Limpieza de datos de ventas</h1>
      <p>
        Sube un Excel de transacciones y obtén una versión limpia, validada y
        lista para analizar: métricas de la ejecución, gráficos automáticos y
        un informe PDF descargables al instante.
      </p>
      <div class="p-chips">
        <span>Entrada: Excel .xlsx · CSV</span>
        <span>Limpieza + validación + imputación</span>
        <span>Salidas: Excel · PDF · gráficos</span>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- 1. esquema
step_header(
    1,
    "Qué debe contener tu archivo",
    "El pipeline espera un archivo `.xlsx` o `.csv` con estas 7 columnas, con "
    "el nombre exacto y en inglés. Puedes tenerlas en cualquier orden y con "
    "filas vacías: el pipeline las corrige.",
)
render_schema()

# ---------------------------------------------------------------- 2. carga
step_header(
    2,
    "Carga y configuración",
    "Sube un archivo `.xlsx` o `.csv` o usa el dataset de ejemplo del "
    "repositorio (10.000 transacciones con problemas típicos de calidad).",
)

col_fuente, col_hoja = st.columns([3, 2], gap="medium")

with col_fuente:
    fuente = st.file_uploader(
        "Archivo de transacciones (.xlsx o .csv)",
        type=["xlsx", "csv"],
        help=(
            "Columnas requeridas: "
            + COLUMNAS_ESPERADAS
        ),
    )
    usar_ejemplo = st.button(
        "Usar datos de ejemplo",
        disabled=fuente is not None,
        width="stretch",
    )

if fuente is not None:
    nuevos = fuente.getvalue()
    if st.session_state.get("datos_bytes") != nuevos:
        reiniciar()
        st.session_state["datos_bytes"] = nuevos
        st.session_state["datos_nombre"] = fuente.name
elif usar_ejemplo:
    reiniciar()
    st.session_state["datos_bytes"] = SAMPLE_FILE.read_bytes()
    st.session_state["datos_nombre"] = "db_for_cleanning.xlsx"

if "datos_bytes" not in st.session_state:
    st.info("Carga un archivo o usa el de ejemplo para continuar.")
    st.stop()

if "workdir" not in st.session_state:
    workdir = preparar_workdir(
        st.session_state["datos_bytes"], st.session_state["datos_nombre"]
    )
    archivo = workdir / f"datos{Path(st.session_state['datos_nombre']).suffix.lower() or '.xlsx'}"
    try:
        if archivo.suffix.lower() == ".csv":
            hojas = []  # el CSV no tiene hojas
        else:
            hojas = pd.ExcelFile(archivo).sheet_names
    except Exception as exc:
        st.error(f"No se pudo leer el archivo: {exc}")
        reiniciar()
        st.stop()
    st.session_state["workdir"] = str(workdir)
    st.session_state["archivo"] = str(archivo)
    st.session_state["hojas"] = hojas

workdir = Path(st.session_state["workdir"])
archivo = Path(st.session_state["archivo"])
hojas = st.session_state["hojas"]

if hojas:
    with col_hoja:
        hoja = st.selectbox(
            "Hoja con las transacciones",
            hojas,
            index=hojas.index("Hoja1") if "Hoja1" in hojas else 0,
        )
else:
    hoja = None
    with col_hoja:
        st.caption("Archivo CSV: no requiere selección de hoja.")

c1, c2 = st.columns([4, 1])
with c1:
    st.caption(f"Archivo listo: **{st.session_state['datos_nombre']}**")
with c2:
    if st.button("Empezar de nuevo", width="stretch"):
        reiniciar()
        st.rerun()

# ---------------------------------------------------------------- 3. ejecutar
step_header(
    3,
    "Ejecutar limpieza",
    "Corre el mismo pipeline del repositorio: formatea números, imputa "
    "faltantes, valida rangos, completa fechas y elimina duplicados.",
)

if st.button("Ejecutar limpieza", type="primary", width="stretch"):
    with st.spinner("Ejecutando el pipeline de limpieza…"):
        try:
            df, stats, log = ejecutar_pipeline(workdir, archivo, hoja)
        except KeyError as exc:
            st.error(
                f"Falta la columna {exc}. El pipeline espera un archivo con las "
                f"columnas: {COLUMNAS_ESPERADAS}."
            )
            st.stop()
        except Exception as exc:
            st.error(f"Error al procesar el archivo: {exc}")
            st.stop()

    st.session_state["resultado"] = {
        "workdir": str(workdir),
        "stats": stats,
        "log": log,
        "vista_previa": df.head(50),
    }

# ---------------------------------------------------------------- 4. resultados
resultado = st.session_state.get("resultado")

if not resultado:
    st.info("Pulsa **Ejecutar limpieza** para generar los resultados.")
    st.stop()

workdir = Path(resultado["workdir"])
stats = resultado["stats"]

step_header(
    4,
    "Resultados",
    "Descarga el archivo limpio (Excel o CSV), el informe PDF o el paquete "
    "completo con los gráficos.",
)

st.success("Limpieza completada. Tus archivos están listos para descargar.")

sub_header("Resumen de la ejecución")
r1 = st.columns(3)
r1[0].metric("Filas procesadas", f"{stats['total_rows']:,}")
r1[1].metric("Celdas imputadas", f"{stats.get('n_imputed', 0):,}")
r1[2].metric("Duplicados eliminados", stats["n_dupes"])
r2 = st.columns(3)
r2[0].metric("Precios fuera de rango", stats["n_price_out"])
r2[1].metric("Cantidades fuera de rango", stats["n_qty_out"])
r2[2].metric("Fechas vacías", stats["n_fecha_vacia"])

excel_limpio = next(
    (p for p in (workdir / "datos_CLEANED.xlsx", workdir / "datos_CLEANED.csv")
     if p.exists()),
    None,
)
informe_pdf = workdir / "informe_analisis.pdf"

sub_header("Descargas")
d1, d2, d3 = st.columns(3)

if excel_limpio is not None:
    es_csv = excel_limpio.suffix.lower() == ".csv"
    d1.download_button(
        "⬇️ Archivo limpio" if es_csv else "⬇️ Excel limpio",
        data=excel_limpio.read_bytes(),
        file_name=excel_limpio.name,
        mime="text/csv" if es_csv else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )

if informe_pdf.exists():
    d2.download_button(
        "⬇️ Informe PDF",
        data=informe_pdf.read_bytes(),
        file_name="informe_analisis.pdf",
        mime="application/pdf",
        width="stretch",
    )

d3.download_button(
    "⬇️ Paquete completo (ZIP)",
    data=empaquetar(workdir),
    file_name="resultados_limpieza.zip",
    mime="application/zip",
    width="stretch",
)

sub_header(f"Vista previa (primeras {len(resultado['vista_previa'])} filas)")
st.dataframe(resultado["vista_previa"], width="stretch", height=380)

sub_header("Gráficos generados")
existentes = [(f, t) for f, t in GRAFICOS if (workdir / f).exists()]
for i in range(0, len(existentes), 3):
    cols = st.columns(3)
    for col, (nombre, titulo) in zip(cols, existentes[i : i + 3]):
        with col:
            with st.container(border=True):
                st.markdown(f"**{titulo}**")
                st.image(str(workdir / nombre), width="stretch")
                explicacion = EXPLICACIONES_GRAFICOS.get(nombre)
                if explicacion:
                    st.caption(explicacion)

with st.expander("Lo que se hizo en esta ejecución"):
    st.text(resultado["log"])
