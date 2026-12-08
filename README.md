# Data Cleaning and Reporting Pipeline for Sales Transactions
Automatización completa de limpieza y análisis de datos transaccionales en Excel y CSV con Python.

Este proyecto automatiza la limpieza, validación y análisis de una base de datos de transacciones en Excel o CSV, generando reportes y visualizaciones útiles para la toma de decisiones y la mejora continua de la calidad de datos.

## Características principales

- Limpieza automática de valores erróneos (`ERROR`, `UNKNOWN`).
- Corrección de formatos numéricos y de fechas.
- Imputación de valores faltantes.
- Eliminación y reporte de duplicados.
- Validación de rangos aceptables para precios y cantidades.
- Estandarización de métodos de pago y productos.
- Generación automática de gráficos (histogramas, barras, boxplots y serie temporal) con una explicación breve de cada uno.
- Exportación de resultados limpios respetando el formato de entrada (`.xlsx` → `*_CLEANED.xlsx`, `.csv` → `*_CLEANED.csv`).
- Informe PDF profesional con portada, indicadores clave, secciones numeradas y tablas con estilo.
- Sección de recomendaciones y conclusiones en el informe; la sugerencia de método de pago se calcula a partir de los datos de cada ejecución.

## Instalación

1. Clona el repositorio:

```bash
git clone https://github.com/JCAM2327/data-cleaning-sales-pipeline.git
cd data-cleaning-sales-pipeline
```

2. Instala las dependencias (incluye `openpyxl` para leer y escribir Excel; los CSV no requieren dependencias extra):

```bash
pip install -r requirements.txt
```

## Uso

1. Ubica tu archivo `.xlsx` o `.csv` con datos sucios en el directorio raíz del proyecto.
2. Ejecuta el script:
   - `python inicio.py` → procesa el dataset de ejemplo (`db_for_cleanning.xlsx`).
   - `python inicio.py tu_archivo.csv` → procesa tu propio archivo (acepta `.xlsx` o `.csv`).
3. Se generarán:
   - Un archivo limpio (`*_CLEANED.xlsx` o `*_CLEANED.csv`, según la entrada)
   - Gráficos en PNG
   - Un informe PDF con resumen, advertencias, recomendaciones y visualizaciones

## Ejemplo de uso

```python
from inicio import clean_transaction_data, generar_informe_pdf

df, stats = clean_transaction_data("db_for_cleanning.xlsx")
generar_informe_pdf(df, stats)
```
Esto generará el archivo limpio, los gráficos y el informe PDF en la misma carpeta.

Puedes ver un [ejemplo del informe PDF generado aquí](informe_analisis.pdf).

## App web (Streamlit)

El repositorio incluye `app.py`, una interfaz web para ejecutar el pipeline sin usar la terminal: sube un Excel o un CSV (o usa el dataset de ejemplo), elige la hoja si es un Excel, revisa métricas y gráficos con su explicación, y descarga el archivo limpio, el informe PDF o un ZIP con todo. La interfaz incluye un conmutador de modo claro / oscuro y, tras cada corrida, un expander con el registro de lo que hizo el pipeline (sin el detalle fila a fila).

```bash
streamlit run app.py
```

Se abre en `http://localhost:8501`. Hay una **demo publicada** en [Streamlit Community Cloud](https://data-cleaning-sales-pipeline-cstkpehxebzatak39bej6r.streamlit.app); para publicarla gratis conecta este repositorio en [share.streamlit.io](https://share.streamlit.io/).

## Motivación

Este proyecto fue desarrollado para demostrar habilidades en limpieza y análisis de datos, automatización de reportes y buenas prácticas en la gestión de calidad de datos. Es ideal para incluir en tu CV o portafolio de GitHub como ejemplo de proyectos de Data Analytics aplicados a problemas reales.

## Requisitos

- Python 3.10 o superior
- Compatible con Windows, macOS y Linux
- Excel o cualquier lector de CSV para visualizar los archivos generados

## Próximos pasos / Roadmap

- Integrar validaciones automáticas al cargar datos
- Soporte para Google Sheets
- Mejorar la personalización del informe PDF
- Añadir más visualizaciones y análisis exploratorio

## Consideraciones especiales

- Las fechas vacías en la columna `Transaction Date` (incluidas las que venían como `ERROR` o `UNKNOWN`) se detectan antes de formatear y se rellenan automáticamente con la **fecha promedio** de las transacciones existentes (o la fecha actual si no hay fechas válidas). El conteo y el valor usado se reportan en el informe PDF y en la métrica «Fechas vacías» de la app. Esto permite mantener la integridad del dato y facilita el análisis posterior (se sugiere futura revisión).
- Si existen valores faltantes en `Price Per Unit`, `Quantity` o `Total Spent`, el sistema realiza una **imputación cruzada**:
  - Si se conoce el `Item` y la `Quantity`, pero falta `Price Per Unit`, se utiliza el valor más frecuente o promedio de ese producto.
  - Si se dispone de `Price Per Unit` y `Total Spent`, pero falta `Quantity`, se calcula como `Total Spent / Price Per Unit`.
  - Si se completan estos valores, también se recalcula `Total Spent` si corresponde.
  - Esta lógica reduce la cantidad de datos faltantes y mejora la calidad del archivo final.
- El informe PDF incluye:
  - Calidad de datos inicial y post-limpieza.
  - Cambios realizados por columna.
  - Estadísticas descriptivas extendidas (media, mediana, percentiles, std).
  - Visualizaciones adicionales (boxplots, barras, serie temporal).
  - Análisis por categoría (ubicación, método de pago).
  - **Hallazgos clave** y **análisis comparativo** entre ubicaciones y métodos de pago.
  - **Recomendaciones estratégicas** orientadas a negocio y calidad de datos.
  - Conclusiones del analista.

## Recomendaciones para la mejora continua

- Estandariza los valores desde el origen (por ejemplo, métodos de pago y productos).
- Implementa validaciones automáticas al momento de la captura de datos.
- Agrega controles de calidad periódicos y alertas para valores atípicos.
- Documenta el flujo de limpieza y análisis para facilitar la transferencia de conocimiento.
- Automatiza la ejecución periódica del script.
- Añade pruebas unitarias para asegurar la robustez del proceso.
- Integra control de versiones para el código y los datos limpios.

## Tecnologías utilizadas

- Python (pandas, matplotlib, fpdf2, openpyxl)
- Streamlit (interfaz web)
- Excel / CSV

## Licencia

Este proyecto está bajo la licencia [MIT](LICENSE). Puedes usarlo, modificarlo y compartirlo libremente.

---

Autor: José Mondragón  
Contacto: [LinkedIn](https://www.linkedin.com/in/jose-mondragon-ds-iq/)

---

¿Tienes alguna sugerencia o recomendación para mejorar este proyecto?  
¡Estaré muy agradecido si me lo haces saber! Tu feedback es bienvenido y me ayuda a seguir creciendo profesionalmente.

---

🎯 *Este proyecto fue creado como muestra profesional de mis habilidades en Data Cleaning, Exploratory Data Analysis (EDA) y automatización de reportes con Python, ideal para roles como Data Analyst o Data Scientist.*
