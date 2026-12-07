from datetime import datetime
from pathlib import Path
import sys

import matplotlib.pyplot as plt
import pandas as pd
from fpdf import FPDF

# Estilo consistente de los gráficos (los comparten la app y el PDF)
plt.rcParams.update({
    "figure.figsize": (6, 4),
    "figure.dpi": 150,
    "savefig.dpi": 150,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.titlecolor": "#0f172a",
    "axes.labelsize": 10,
    "axes.edgecolor": "#94a3b8",
    "axes.grid": True,
    "grid.color": "#e2e8f0",
    "grid.alpha": 0.9,
    "axes.axisbelow": True,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "font.size": 10,
    "axes.prop_cycle": plt.cycler(
        color=["#0f766e", "#14b8a6", "#0ea5e9", "#f59e0b", "#8b5cf6"]
    ),
})

# Descripción breve de cada gráfico (la usan la app y el informe PDF)
EXPLICACIONES_GRAFICOS = {
    "price_per_unit_hist.png": (
        "Histograma de precios unitarios: muestra cómo se reparten los precios. "
        "Un pico a la izquierda indica que la mayoría de los productos son de bajo "
        "costo y las colas a la derecha señalan artículos premium."
    ),
    "quantity_hist.png": (
        "Distribución de cantidades por transacción: permite ver el rango habitual "
        "de unidades por venta y detectar valores atípicos."
    ),
    "payment_method_bar.png": (
        "Volumen de transacciones por método de pago: revela qué canales concentran "
        "la actividad y cuáles requieren revisión de datos."
    ),
    "boxplot_price_per_unit.png": (
        "Diagrama de caja de precios: resume la mediana, la dispersión (caja) y los "
        "valores atípicos (puntos) de Price Per Unit."
    ),
    "boxplot_quantity.png": (
        "Diagrama de caja de cantidades: resume la mediana y la variación de Quantity; "
        "los puntos fuera de los bigotes indican compras inusuales."
    ),
    "top_locations.png": (
        "Top 10 de ubicaciones por número de transacciones: identifica los puntos de "
        "venta más activos y dónde priorizar controles de calidad."
    ),
    "transacciones_por_mes.png": (
        "Serie temporal de transacciones por mes: muestra la evolución del volumen de "
        "ventas y ayuda a detectar estacionalidad o huecos de registro."
    ),
}

def clean_transaction_data(input_file, sheet_name="Hoja1"):
    """
    Limpia y prepara los datos de transacciones con validaciones y reportes:
    1. Maneja valores ERROR/UNKNOWN
    2. Corrige formatos numéricos
    3. Imputa valores faltantes
    4. Maneja fechas correctamente
    5. Elimina columna Date_status
    6. Valida rangos aceptables
    7. Elimina duplicados
    8. Genera gráficos automáticos
    """
    # Lectura de la entrada: Excel (.xlsx) o CSV (detecta separador , o ;)
    entrada = Path(input_file)
    if entrada.suffix.lower() == ".csv":
        df = pd.read_csv(input_file, sep=None, engine="python")
    else:
        df = pd.read_excel(input_file, sheet_name=sheet_name)

    # 1. LIMPIEZA DE VALORES ESPECIALES (ERROR/UNKNOWN)
    print("Reemplazando ERROR y UNKNOWN por celdas vacías...")
    cols_to_clean = ['Item', 'Quantity', 'Price Per Unit', 'Total Spent', 
                     'Payment Method', 'Location', 'Transaction Date']
    n_error_unknown = int(
        df[cols_to_clean].isin(['ERROR', 'UNKNOWN']).any(axis=1).sum()
    )
    df[cols_to_clean] = df[cols_to_clean].replace(['ERROR', 'UNKNOWN'], '')

    # 2. CORRECCIÓN DE FORMATOS NUMÉRICOS
    print("Corrigiendo formatos numéricos...")
    df['Price Per Unit'] = (
        df['Price Per Unit']
        .astype(str)
        .str.replace(',', '.')
        .replace('', pd.NA)
        .apply(pd.to_numeric, errors='coerce')
    )
    df['Quantity'] = pd.to_numeric(df['Quantity'].replace('', pd.NA), errors='coerce')
    # Conservar el total original del archivo: sirve para derivar Quantity si falta
    total_original = pd.to_numeric(df['Total Spent'], errors='coerce')
    df['Total Spent'] = df['Quantity'] * df['Price Per Unit']

    # 3. IMPUTACIÓN DE VALORES FALTANTES
    print("Imputando valores faltantes...")
    na_antes = int(df.isna().sum().sum())
    df['Item'] = df['Item'].replace('', pd.NA).fillna('Miscellaneous')
    df['Payment Method'] = df['Payment Method'].replace('', pd.NA).fillna('Not Specified')
    df['Payment Method'] = df['Payment Method'].replace('Miscellaneous', 'Not Specified')
    df['Location'] = df['Location'].replace('', pd.NA).fillna('Undefined')

    # Rellenar Price Per Unit y Total Spent si tenemos Item y Quantity pero falta Price Per Unit
    for idx, row in df[df['Price Per Unit'].isna() & df['Item'].notna() & df['Quantity'].notna()].iterrows():
        item = row['Item']
        # Buscar el valor más frecuente o promedio de Price Per Unit para ese item
        item_prices = df.loc[(df['Item'] == item) & (~df['Price Per Unit'].isna()), 'Price Per Unit']
        if not item_prices.empty:
            price_item = item_prices.mode().iloc[0] if not item_prices.mode().empty else item_prices.mean()
            df.at[idx, 'Price Per Unit'] = price_item
            print(f"Fila {idx}: Price Per Unit para '{item}' rellenado con {price_item}")
            # Si Quantity está presente, rellenar Total Spent
            if not pd.isna(df.at[idx, 'Quantity']):
                df.at[idx, 'Total Spent'] = df.at[idx, 'Price Per Unit'] * df.at[idx, 'Quantity']
                print(f"Fila {idx}: Total Spent calculado como {df.at[idx, 'Total Spent']}")

    # Rellenar Quantity si tenemos Price Per Unit y Total Spent original pero falta Quantity
    mask = df['Quantity'].isna() & df['Price Per Unit'].notna() & total_original.notna()
    df.loc[mask, 'Quantity'] = total_original.loc[mask] / df.loc[mask, 'Price Per Unit']
    df.loc[mask, 'Total Spent'] = df.loc[mask, 'Quantity'] * df.loc[mask, 'Price Per Unit']
    for idx in df[mask].index:
        print(f"Fila {idx}: Quantity calculado como {df.at[idx, 'Quantity']}")

    # 4. VALIDACIONES DE RANGOS ACEPTABLES
    print("Validando rangos aceptables para precios y cantidades...")
    min_price, max_price = 0.01, 10000
    min_qty, max_qty = 1, 1000
    out_of_range_price = ~df['Price Per Unit'].between(min_price, max_price)
    out_of_range_qty = ~df['Quantity'].between(min_qty, max_qty)
    n_price_out = out_of_range_price.sum()
    n_qty_out = out_of_range_qty.sum()
    df.loc[out_of_range_price, 'Price Per Unit'] = pd.NA
    df.loc[out_of_range_qty, 'Quantity'] = pd.NA
    df['Total Spent'] = df['Quantity'] * df['Price Per Unit']

    # 5. MANEJO DE FECHAS
    print("Procesando fechas de transacción...")
    serie = df['Transaction Date'].replace('', pd.NA)

    # Detectar el formato dominante del archivo: dd/mm/aa frente a aa-mm-dd / mm/dd/aa
    partes = serie.astype(str).str.extract(r'^(\d{1,2})[/-](\d{1,2})[/-]')
    p1 = pd.to_numeric(partes[0], errors='coerce')
    p2 = pd.to_numeric(partes[1], errors='coerce')
    senal_dmy = int(((p1 > 12) & (p2 <= 12)).sum())  # día > 12 => es dd/mm
    senal_mdy = int(((p2 > 12) & (p1 <= 12)).sum())  # mes > 12 => es mm/dd

    if senal_dmy > senal_mdy:
        # Formato día/mes/año en todo el archivo
        fechas = pd.to_datetime(serie, errors='coerce', dayfirst=True)
    else:
        # ISO (aaaa-mm-dd) u otro: interpretación por defecto, con reintento
        # día/mes solo para los valores que quedaron inválidos
        fechas = pd.to_datetime(serie, errors='coerce')
        resto = fechas.isna() & serie.notna()
        if resto.any():
            fechas.loc[resto] = pd.to_datetime(
                serie.loc[resto], errors='coerce', dayfirst=True
            )

    # Contar fechas vacías antes de rellenar
    n_fecha_vacia = int(fechas.isna().sum())

    # Rellenar fechas vacías con la fecha promedio si existen fechas válidas, si no con la fecha de hoy
    fecha_promedio_str = None
    if n_fecha_vacia > 0:
        fechas_validas = fechas.dropna()
        if not fechas_validas.empty:
            fecha_promedio = fechas_validas.mean()
            fecha_promedio_str = fecha_promedio.strftime('%d/%m/%y')
        else:
            fecha_promedio_str = datetime.now().strftime('%d/%m/%y')
        fechas.loc[fechas.isna()] = pd.to_datetime(
            fecha_promedio_str, format='%d/%m/%y'
        )
        print(f"Fechas vacías rellenadas con la fecha promedio: {fecha_promedio_str}")

    df['Transaction Date'] = fechas.dt.strftime('%d/%m/%y')

    # 6. ELIMINACIÓN DE DUPLICADOS
    n_before = len(df)
    df = df.drop_duplicates()
    n_after = len(df)
    n_dupes = n_before - n_after

    # 7. ELIMINAR COLUMNA DATE_STATUS
    if 'Date_status' in df.columns:
        df = df.drop(columns=['Date_status'])
        print("Columna Date_status eliminada")

    # 8. GUARDAR RESULTADOS (respeta el formato de la entrada)
    salida = Path(input_file)
    if salida.suffix.lower() == ".csv":
        output_file = str(salida.with_name(salida.stem + "_CLEANED.csv"))
        df.to_csv(output_file, index=False)
    else:
        output_file = str(salida.with_name(salida.stem + "_CLEANED.xlsx"))
        df.to_excel(output_file, index=False)

    # 9. REPORTE DE VALIDACIÓN Y LIMPIEZA
    print("\n=== REPORTE DE LIMPIEZA Y VALIDACIÓN ===")
    print(f"- Duplicados eliminados: {n_dupes}")
    print(f"- Fechas vacías detectadas: {n_fecha_vacia}")
    print(f"- Valores ERROR/UNKNOWN reemplazados: {n_error_unknown}")
    print(f"- Celdas vacías tras la limpieza: {df.isna().sum().sum()}")
    print(f"- Precios fuera de rango corregidos: {n_price_out}")
    print(f"- Cantidades fuera de rango corregidas: {n_qty_out}")
    print(f"- Total de filas procesadas: {len(df)}")

    # 10. GENERACIÓN DE GRÁFICOS AUTOMÁTICOS
    print("Generando gráficos automáticos...")
    plt.figure(figsize=(6,4))
    df['Price Per Unit'].dropna().hist(bins=30)
    plt.title('Distribución de Precios por Unidad')
    plt.xlabel('Precio por Unidad')
    plt.ylabel('Frecuencia')
    plt.tight_layout()
    plt.savefig('price_per_unit_hist.png')
    plt.close()

    plt.figure(figsize=(6,4))
    df['Quantity'].dropna().hist(bins=30)
    plt.title('Distribución de Cantidades')
    plt.xlabel('Cantidad')
    plt.ylabel('Frecuencia')
    plt.tight_layout()
    plt.savefig('quantity_hist.png')
    plt.close()

    plt.figure(figsize=(6,4))
    df['Payment Method'].value_counts().plot(kind='bar')
    plt.title('Métodos de Pago')
    plt.xlabel('Método de Pago')
    plt.ylabel('Frecuencia')
    plt.tight_layout()
    plt.savefig('payment_method_bar.png')
    plt.close()

    # Boxplots de dispersión
    if "Price Per Unit" in df.columns:
        fig, ax = plt.subplots(figsize=(5, 2.4))
        ax.boxplot(
            df["Price Per Unit"].dropna().values,
            patch_artist=True,
            boxprops=dict(facecolor="#ccfbf1", edgecolor="#0f766e"),
            medianprops=dict(color="#0f766e", linewidth=2),
            whiskerprops=dict(color="#0f766e"),
            capprops=dict(color="#0f766e"),
            flierprops=dict(
                marker="o", markerfacecolor="#f59e0b",
                markersize=4, alpha=0.75,
            ),
        )
        ax.set_title("Boxplot Price Per Unit")
        ax.grid(axis="y", alpha=0.35)
        fig.tight_layout()
        plt.savefig("boxplot_price_per_unit.png", bbox_inches="tight")
        plt.close(fig)

    if "Quantity" in df.columns:
        fig, ax = plt.subplots(figsize=(5, 2.4))
        ax.boxplot(
            df["Quantity"].dropna().values,
            patch_artist=True,
            boxprops=dict(facecolor="#ccfbf1", edgecolor="#0f766e"),
            medianprops=dict(color="#0f766e", linewidth=2),
            whiskerprops=dict(color="#0f766e"),
            capprops=dict(color="#0f766e"),
            flierprops=dict(
                marker="o", markerfacecolor="#f59e0b",
                markersize=4, alpha=0.75,
            ),
        )
        ax.set_title("Boxplot Quantity")
        ax.grid(axis="y", alpha=0.35)
        fig.tight_layout()
        plt.savefig("boxplot_quantity.png", bbox_inches="tight")
        plt.close(fig)

    # Top de ubicaciones
    if "Location" in df.columns:
        fig, ax = plt.subplots(figsize=(6, 3.4))
        df["Location"].value_counts().head(10).plot(
            kind="bar", ax=ax, color="#0f766e"
        )
        ax.set_title("Top 10 Ubicaciones")
        ax.set_xlabel("Ubicación")
        ax.set_ylabel("Frecuencia")
        plt.setp(ax.get_xticklabels(), rotation=30, ha="right")
        fig.tight_layout()
        plt.savefig("top_locations.png", bbox_inches="tight")
        plt.close(fig)

    # Serie temporal de transacciones por mes
    if "Transaction Date" in df.columns:
        fechas = pd.to_datetime(
            df["Transaction Date"], format="%d/%m/%y", errors="coerce"
        )
        if not fechas.isna().all():
            trans_mes = (
                fechas.dropna().dt.to_period("M").value_counts().sort_index()
            )
            fig, ax = plt.subplots(figsize=(7, 3))
            trans_mes.plot(
                ax=ax, color="#0f766e", marker="o", markersize=3.5, linewidth=2
            )
            ax.set_title("Transacciones por Mes")
            ax.set_xlabel("Mes")
            ax.set_ylabel("Cantidad")
            ax.grid(alpha=0.35)
            fig.tight_layout()
            plt.savefig("transacciones_por_mes.png", bbox_inches="tight")
            plt.close(fig)

    print("Gráficos guardados: price_per_unit_hist.png, quantity_hist.png, payment_method_bar.png, boxplot_price_per_unit.png, boxplot_quantity.png, top_locations.png, transacciones_por_mes.png")
    # Devuelve también estadísticas para el informe
    stats = {
        "n_dupes": n_dupes,
        "n_price_out": n_price_out,
        "n_qty_out": n_qty_out,
        "n_na": df.isna().sum().sum(),
        "n_imputed": max(0, na_antes - int(df.isna().sum().sum())),
        "total_rows": len(df),
        "n_fecha_vacia": n_fecha_vacia,
        "fecha_promedio_str": fecha_promedio_str
    }
    return df, stats

class InformePDF(FPDF):
    """PDF con banda de marca arriba y pie con numeración de páginas."""

    def header(self):
        self.set_fill_color(15, 118, 110)
        self.rect(0, 0, 210, 12, "F")
        self.set_xy(10, 3)
        self.set_font("Helvetica", "B", 9)
        self.set_text_color(255, 255, 255)
        self.cell(
            0, 6,
            "INFORME DE CALIDAD DE DATOS  ·  PIPELINE DE LIMPIEZA DE VENTAS",
        )
        self.set_y(18)

    def footer(self):
        self.set_y(-14)
        self.set_draw_color(203, 213, 225)
        self.line(10, self.get_y(), 200, self.get_y())
        self.ln(1.5)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(100, 116, 139)
        self.set_x(10)
        self.cell(
            95, 5,
            "Generado automáticamente por data-cleaning-sales-pipeline",
        )
        self.cell(95, 5, f"Página {self.page_no()} de {{nb}}", align="R")


def _seccion(pdf, numero, titulo):
    """Banda de sección numerada en verde de marca."""
    pdf.ln(5)
    pdf.set_x(pdf.l_margin)
    pdf.set_fill_color(15, 118, 110)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 7.5, f"  {numero}. {titulo}", ln=True, fill=True)
    pdf.set_text_color(30, 41, 59)
    pdf.ln(2.5)


def _sub(pdf, titulo):
    """Subtítulo en verde dentro de una sección."""
    pdf.ln(2)
    pdf.set_x(pdf.l_margin)
    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(15, 118, 110)
    pdf.cell(0, 6, titulo, ln=True)
    pdf.set_text_color(51, 65, 85)
    pdf.set_font("Helvetica", "", 9.5)


def _tabla(pdf, encabezados, filas, anchos):
    """Tabla con encabezado en verde y filas alternadas."""
    pdf.set_x(pdf.l_margin)
    pdf.set_font("Helvetica", "B", 8.5)
    pdf.set_fill_color(15, 118, 110)
    pdf.set_text_color(255, 255, 255)
    for titulo, ancho in zip(encabezados, anchos):
        pdf.cell(ancho, 7, f" {titulo}", fill=True)
    pdf.ln()
    pdf.set_font("Helvetica", "", 8.5)
    for i, fila in enumerate(filas):
        pdf.set_x(pdf.l_margin)
        if i % 2 == 0:
            pdf.set_fill_color(241, 245, 249)
        else:
            pdf.set_fill_color(255, 255, 255)
        pdf.set_text_color(51, 65, 85)
        for valor, ancho in zip(fila, anchos):
            texto = str(valor)
            # recorta para que no desborde la celda
            max_chars = max(4, int(ancho / 1.6))
            if len(texto) > max_chars:
                texto = texto[: max_chars - 3] + "..."
            pdf.cell(ancho, 6.5, f" {texto}", fill=True)
        pdf.ln()
    pdf.set_text_color(30, 41, 59)


def _bullets(pdf, items):
    """Lista de viñetas con guion (compatible con fuentes core de FPDF)."""
    pdf.set_font("Helvetica", "", 9.5)
    pdf.set_text_color(51, 65, 85)
    for item in items:
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(0, 5.2, f"- {item}")
        pdf.ln(1)
    pdf.set_text_color(30, 41, 59)


def _numero_miles(valor):
    """Formatea 10000 → 10.000 (separador de miles en español)."""
    return f"{valor:,}".replace(",", ".")


def generar_informe_pdf(df, stats, output_pdf="informe_analisis.pdf"):
    """Genera el informe PDF profesional de calidad de datos."""
    pdf = InformePDF()
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(True, margin=18)
    pdf.add_page()

    # ---------------------------------------------------------- portada
    pdf.ln(6)
    pdf.set_font("Helvetica", "B", 26)
    pdf.set_text_color(15, 118, 110)
    pdf.cell(0, 13, "Informe de calidad de datos", ln=True)
    pdf.set_font("Helvetica", "", 13)
    pdf.set_text_color(71, 85, 105)
    pdf.cell(0, 8, "Resultados del pipeline de limpieza de transacciones", ln=True)
    pdf.ln(2)
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(100, 116, 139)
    fecha = datetime.now().strftime("%d/%m/%Y %H:%M")
    pdf.cell(0, 6, f"Fecha de generación: {fecha}", ln=True)
    pdf.cell(
        0, 6,
        f"Registros analizados: {_numero_miles(stats['total_rows'])} transacciones",
        ln=True,
    )

    # Cajas de KPI
    pdf.ln(6)
    kpis = [
        (_numero_miles(stats["total_rows"]), "Filas procesadas"),
        (_numero_miles(stats["n_dupes"]), "Duplicados eliminados"),
        (_numero_miles(stats["n_price_out"]), "Precios fuera de rango"),
        (_numero_miles(stats["n_qty_out"]), "Cantidades fuera de rango"),
    ]
    ancho_caja, alto_caja, y0 = 45, 22, pdf.get_y()
    for i, (valor, etiqueta) in enumerate(kpis):
        x = 10 + i * (ancho_caja + 3.33)
        pdf.set_fill_color(241, 245, 249)
        pdf.set_draw_color(226, 232, 240)
        pdf.rect(x, y0, ancho_caja, alto_caja, "DF")
        pdf.set_xy(x, y0 + 4)
        pdf.set_font("Helvetica", "B", 15)
        pdf.set_text_color(15, 118, 110)
        pdf.cell(ancho_caja, 8, valor, align="C")
        pdf.set_xy(x, y0 + 13.5)
        pdf.set_font("Helvetica", "", 7.5)
        pdf.set_text_color(100, 116, 139)
        pdf.cell(ancho_caja, 5, etiqueta, align="C")
    pdf.set_xy(10, y0 + alto_caja + 8)
    pdf.set_text_color(30, 41, 59)

    n_celdas_vacias = int(df.isna().sum().sum())
    _sub(pdf, "Resumen ejecutivo")
    pdf.set_font("Helvetica", "", 10)
    pdf.set_text_color(51, 65, 85)
    pdf.multi_cell(
        0, 5.5,
        f"Este informe documenta la limpieza aplicada sobre "
        f"{_numero_miles(stats['total_rows'])} transacciones de venta. El pipeline "
        f"normalizó formatos numéricos, imputó valores faltantes con criterios "
        f"reproducibles, validó rangos de precio y cantidad, completó fechas "
        f"vacías y eliminó duplicados. Al cierre quedaron "
        f"{_numero_miles(n_celdas_vacias)} celdas vacías, "
        f"{_numero_miles(stats['n_price_out'])} precios y "
        f"{_numero_miles(stats['n_qty_out'])} cantidades fuera de rango "
        f"corregidos, y {_numero_miles(stats['n_dupes'])} filas duplicadas "
        f"eliminadas. El resultado es un dataset apto para análisis "
        f"estadístico y modelado.",
    )

    # -------------------------------------------------- 1. perfil
    _seccion(pdf, 1, "Perfil del dataset")
    _tabla(
        pdf,
        ["Concepto", "Detalle"],
        [
            ["Transacciones procesadas", _numero_miles(stats["total_rows"])],
            ["Columnas de entrada", str(len(df.columns))],
            ["Celdas vacías tras la limpieza", _numero_miles(n_celdas_vacias)],
            ["Fechas vacías detectadas", _numero_miles(stats["n_fecha_vacia"])],
            [
                "Fecha promedio utilizada",
                stats.get("fecha_promedio_str") or "No aplica",
            ],
        ],
        [80, 110],
    )
    pdf.ln(1)
    pdf.set_font("Helvetica", "I", 8.5)
    pdf.set_text_color(100, 116, 139)
    pdf.set_x(pdf.l_margin)
    pdf.multi_cell(0, 4.5, "Columnas: " + ", ".join(str(c) for c in df.columns))
    pdf.set_text_color(30, 41, 59)

    # ------------------------------------------- 2. acciones aplicadas
    _seccion(pdf, 2, "Acciones de limpieza aplicadas")
    _tabla(
        pdf,
        ["Columna", "Acción aplicada"],
        [
            ["Item", "Vacíos imputados con 'Miscellaneous'"],
            ["Quantity", "Se deriva de Total Spent ÷ Price Per Unit si falta"],
            ["Price Per Unit", "Se imputa con la moda del mismo producto"],
            ["Total Spent", "Siempre se recalcula como Quantity × Price Per Unit"],
            ["Payment Method", "Vacíos imputados con 'Not Specified'"],
            ["Location", "Vacíos imputados con 'Undefined'"],
            ["Transaction Date", "Vacías completadas con la fecha promedio"],
            ["Date_status", "Columna técnica eliminada del dataset"],
            ["Duplicados", "Filas exactamente repetidas eliminadas"],
        ],
        [50, 140],
    )

    # ------------------------------------------- 3. indicadores
    _seccion(pdf, 3, "Indicadores de calidad")
    _tabla(
        pdf,
        ["Indicador", "Valor"],
        [
            ["Filas totales procesadas", _numero_miles(stats["total_rows"])],
            ["Duplicados eliminados", _numero_miles(stats["n_dupes"])],
            ["Fechas vacías detectadas", _numero_miles(stats["n_fecha_vacia"])],
            ["Precios fuera de rango corregidos", _numero_miles(stats["n_price_out"])],
            ["Cantidades fuera de rango corregidas", _numero_miles(stats["n_qty_out"])],
            ["Celdas vacías restantes", _numero_miles(n_celdas_vacias)],
        ],
        [130, 60],
    )

    # ------------------------------------------- 4. estadísticas
    if {"Price Per Unit", "Quantity"} <= set(df.columns):
        _seccion(pdf, 4, "Estadísticas descriptivas")
        calculos = [
            ("Media", lambda s: s.mean()),
            ("Mediana", lambda s: s.median()),
            ("Mínimo", lambda s: s.min()),
            ("Máximo", lambda s: s.max()),
            ("Desviación estándar", lambda s: s.std()),
            ("Percentil 25%", lambda s: s.quantile(0.25)),
            ("Percentil 75%", lambda s: s.quantile(0.75)),
        ]
        filas = []
        for nombre, calc in calculos:
            precio = calc(df["Price Per Unit"].dropna())
            cantidad = calc(df["Quantity"].dropna())
            filas.append([nombre, f"{precio:.2f}", f"{cantidad:.2f}"])
        _tabla(
            pdf,
            ["Estadística", "Price Per Unit", "Quantity"],
            filas,
            [70, 60, 60],
        )

    # ------------------------------------------- 5. visualizaciones
    _seccion(pdf, 5, "Visualizaciones")
    visuales = [
        ("price_per_unit_hist.png", "Distribución de precios por unidad"),
        ("quantity_hist.png", "Distribución de cantidades"),
        ("payment_method_bar.png", "Transacciones por método de pago"),
        ("top_locations.png", "Ubicaciones con más transacciones"),
        ("transacciones_por_mes.png", "Evolución mensual de transacciones"),
        ("boxplot_price_per_unit.png", "Dispersión de precios (boxplot)"),
        ("boxplot_quantity.png", "Dispersión de cantidades (boxplot)"),
    ]
    for archivo, titulo in visuales:
        if not Path(archivo).exists():
            continue
        if pdf.get_y() > 170:
            pdf.add_page()
        pdf.set_x(pdf.l_margin)
        pdf.set_font("Helvetica", "B", 10)
        pdf.set_text_color(15, 118, 110)
        pdf.cell(0, 6, titulo, ln=True)
        y_img = pdf.get_y()
        ancho_img = 135
        arr = plt.imread(archivo)
        alto_img = ancho_img * arr.shape[0] / arr.shape[1]
        pdf.image(archivo, x=(210 - ancho_img) / 2, w=ancho_img)
        pdf.set_y(y_img + alto_img + 2)
        pdf.set_font("Helvetica", "I", 8.5)
        pdf.set_text_color(100, 116, 139)
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(0, 4.5, EXPLICACIONES_GRAFICOS.get(archivo, ""))
        pdf.ln(4)

    # ------------------------------------------- 6. análisis por categoría
    if "Location" in df.columns:
        _seccion(pdf, 6, "Análisis por categoría")
        _sub(pdf, "Top 5 ubicaciones")
        resumen_loc = (
            df.groupby("Location")
            .agg(
                transacciones=("Item", "count"),
                gasto_total=("Total Spent", "sum"),
                gasto_promedio=("Total Spent", "mean"),
            )
            .sort_values("transacciones", ascending=False)
            .head(5)
        )
        _tabla(
            pdf,
            ["Ubicación", "Transacciones", "Gasto total", "Gasto promedio"],
            [
                [
                    loc,
                    _numero_miles(int(row["transacciones"])),
                    f"{row['gasto_total']:.2f}",
                    f"{row['gasto_promedio']:.2f}",
                ]
                for loc, row in resumen_loc.iterrows()
            ],
            [55, 45, 45, 45],
        )
        if "Payment Method" in df.columns:
            _sub(pdf, "Top 5 métodos de pago")
            resumen_pay = (
                df.groupby("Payment Method")
                .agg(
                    transacciones=("Item", "count"),
                    gasto_total=("Total Spent", "sum"),
                    gasto_promedio=("Total Spent", "mean"),
                )
                .sort_values("transacciones", ascending=False)
                .head(5)
            )
            _tabla(
                pdf,
                ["Método de pago", "Transacciones", "Gasto total", "Gasto promedio"],
                [
                    [
                        met,
                        _numero_miles(int(row["transacciones"])),
                        f"{row['gasto_total']:.2f}",
                        f"{row['gasto_promedio']:.2f}",
                    ]
                    for met, row in resumen_pay.iterrows()
                ],
                [55, 45, 45, 45],
            )

    # ------------------------------------------- 7. hallazgos
    _seccion(pdf, 7, "Hallazgos clave")
    undefined_pct = 0
    if "Location" in df.columns:
        undefined_pct = (df["Location"] == "Undefined").mean() * 100
    no_payment_pct = 0
    if "Payment Method" in df.columns:
        no_payment_pct = (df["Payment Method"] == "Not Specified").mean() * 100
    no_date_pct = (
        stats["n_fecha_vacia"] / stats["total_rows"] * 100
        if stats["total_rows"] > 0
        else 0
    )
    top_pay = (
        df.groupby("Payment Method")["Total Spent"]
        .mean()
        .sort_values(ascending=False)
        .head(2)
        .index.tolist()
    )
    _bullets(
        pdf,
        [
            f"El {undefined_pct:.1f}% de las transacciones no tienen ubicación "
            f"registrada ('Undefined'); conviene revisar el punto de venta.",
            f"{', '.join(top_pay)} son los métodos de pago con mayor gasto promedio.",
            f"El {no_date_pct:.1f}% de los registros carecía de fecha válida y se "
            f"completó con la fecha promedio del período.",
            f"El {no_payment_pct:.1f}% de las transacciones no tienen método de "
            f"pago definido ('Not Specified').",
        ],
    )

    # ------------------------------------------- 8. recomendaciones
    # Recomendación de pago calculada desde los datos (no predeterminada)
    ticket_pago = (
        df.loc[df["Payment Method"] != "Not Specified"]
        .groupby("Payment Method")["Total Spent"]
        .mean()
        .dropna()
    )
    if len(ticket_pago) >= 2 and ticket_pago.max() > ticket_pago.min() * 1.02:
        mejor_pago = ticket_pago.idxmax()
        rec_pago = (
            f"Incentivar el uso de '{mejor_pago}', que presenta el ticket "
            f"promedio más alto (${ticket_pago.max():.2f})."
        )
    else:
        rec_pago = (
            "Los tickets promedios son casi idénticos entre métodos de pago: "
            "los datos no respaldan incentivar uno sobre otro; conviene revisar "
            "la consistencia de los precios registrados."
        )

    _seccion(pdf, 8, "Recomendaciones del analista")
    _bullets(
        pdf,
        [
            "Estandarizar nombres de productos y métodos de pago en el sistema "
            "de entrada para mejorar la consistencia.",
            rec_pago,
            "Auditar las ubicaciones 'Undefined': podría haber un error de "
            "registro en el punto de venta.",
            "Implementar validaciones automáticas al momento del registro "
            "(precio mínimo, fechas válidas) para evitar correcciones posteriores.",
            "Explorar por qué una parte relevante de las transacciones carece de "
            "método de pago definido; podría reflejar una falla en la interfaz "
            "de captura.",
        ],
    )

    # ------------------------------------------- 9. conclusiones
    _seccion(pdf, 9, "Conclusiones")
    pdf.set_font("Helvetica", "", 9.5)
    pdf.set_text_color(51, 65, 85)
    pdf.multi_cell(
        0, 5.5,
        "El proceso de limpieza transformó un dataset con múltiples "
        "inconsistencias en una base lista para análisis avanzado. Se corrigieron "
        "valores erróneos, se imputaron datos faltantes con criterios "
        "reproducibles y se detectaron patrones relevantes por ubicación y método "
        "de pago. El dataset resultante es apto para análisis estadístico y "
        "modelado; se recomienda mantener monitoreo periódico de calidad y "
        "reforzar las validaciones en el origen de captura.",
    )

    pdf.output(output_pdf)
    print(f"Informe PDF generado: {output_pdf}")

# Ejecutar la limpieza: python inicio.py [ruta_del_archivo]
if __name__ == "__main__":
    entrada = sys.argv[1] if len(sys.argv) > 1 else "db_for_cleanning.xlsx"
    cleaned_data, stats = clean_transaction_data(entrada)
    generar_informe_pdf(cleaned_data, stats)