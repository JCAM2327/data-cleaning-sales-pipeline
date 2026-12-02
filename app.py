"""
App Streamlit del pipeline de limpieza de datos de ventas.

Reutiliza la lógica de `inicio.py`: sube un Excel (o usa el dataset de ejemplo
del repositorio), ejecuta la limpieza completa y ofrece los resultados
(Excel limpio, informe PDF y gráficos) para descarga.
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

from inicio import clean_transaction_data, generar_informe_pdf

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

st.set_page_config(
    page_title="Limpieza de datos de ventas",
    page_icon="🧹",
    layout="wide",
)

st.title("🧹 Limpieza de datos de ventas")
st.markdown(
    "Sube un archivo `.xlsx` de transacciones y ejecuta el mismo pipeline de "
    "limpieza del repositorio: corrige formatos, imputa faltantes, valida rangos, "
    "elimina duplicados y genera gráficos e informe PDF."
)


def preparar_workdir(datos: bytes) -> Path:
    """Crea un directorio temporal de trabajo con el Excel a procesar."""
    workdir = Path(tempfile.mkdtemp(prefix="limpieza-"))
    (workdir / "datos.xlsx").write_bytes(datos)
    return workdir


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
    return df, stats, log.getvalue()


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
    st.header("Cómo funciona")
    st.markdown(
        "1. Sube tu Excel (o usa el de ejemplo).\n"
        "2. Elige la hoja con las transacciones.\n"
        "3. Revisa métricas, gráficos y descarga los resultados."
    )
    st.caption(
        "Los archivos se procesan en el servidor de esta demo y no se almacenan "
        "tras la ejecución."
    )

# ---------------------------------------------------------------- entrada
col_fuente, col_hoja = st.columns([3, 2])

with col_fuente:
    fuente = st.file_uploader("Archivo Excel de transacciones", type=["xlsx"])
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
    st.info("Carga un archivo o usa el de ejemplo y pulsa **Limpiar datos**.")
    st.stop()

if "workdir" not in st.session_state:
    workdir = preparar_workdir(st.session_state["datos_bytes"])
    archivo = workdir / "datos.xlsx"
    try:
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

with col_hoja:
    hoja = st.selectbox(
        "Hoja con las transacciones",
        hojas,
        index=hojas.index("Hoja1") if "Hoja1" in hojas else 0,
    )

c1, c2 = st.columns([4, 1])
with c1:
    st.caption(f"Archivo listo: **{st.session_state['datos_nombre']}**")
with c2:
    if st.button("Empezar de nuevo", width="stretch"):
        reiniciar()
        st.rerun()

if st.button("Limpiar datos", type="primary"):
    with st.spinner("Ejecutando el pipeline de limpieza…"):
        try:
            df, stats, log = ejecutar_pipeline(workdir, archivo, hoja)
        except KeyError as exc:
            st.error(
                f"Falta la columna {exc}. El pipeline espera un Excel con las "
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

# ---------------------------------------------------------------- resultados
resultado = st.session_state.get("resultado")

if not resultado:
    st.info("Pulsa **Limpiar datos** para ejecutar el pipeline.")
    st.stop()

workdir = Path(resultado["workdir"])
stats = resultado["stats"]

st.success("Limpieza completada.")

m1, m2, m3, m4, m5, m6 = st.columns(6)
m1.metric("Filas", f"{stats['total_rows']:,}")
m2.metric("Duplicados", stats["n_dupes"])
m3.metric("Celdas corregidas", f"{stats['n_na']:,}")
m4.metric("Precios fuera de rango", stats["n_price_out"])
m5.metric("Cantidades fuera de rango", stats["n_qty_out"])
m6.metric("Fechas vacías", stats["n_fecha_vacia"])

excel_limpio = workdir / "datos_CLEANED.xlsx"
informe_pdf = workdir / "informe_analisis.pdf"

st.markdown("#### Descargas")
d1, d2, d3 = st.columns(3)

if excel_limpio.exists():
    d1.download_button(
        "⬇️ Excel limpio",
        data=excel_limpio.read_bytes(),
        file_name="datos_CLEANED.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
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

st.markdown("#### Vista previa (primeras 50 filas)")
st.dataframe(resultado["vista_previa"], width="stretch")

st.markdown("#### Gráficos")
existentes = [(f, t) for f, t in GRAFICOS if (workdir / f).exists()]
for i in range(0, len(existentes), 3):
    cols = st.columns(3)
    for col, (nombre, titulo) in zip(cols, existentes[i : i + 3]):
        with col:
            st.markdown(f"**{titulo}**")
            st.image(str(workdir / nombre), width="stretch")

with st.expander("Registro de la ejecución"):
    st.text(resultado["log"])
