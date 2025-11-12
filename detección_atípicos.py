import pandas as pd
import numpy as np
from scipy.stats import shapiro
from statsmodels.stats.diagnostic import normal_ad
import xlwings as xw
import sys

# === Configuración inicial ===
archivo = sys.argv[1]  
df = pd.read_excel(archivo, sheet_name='INGRESO_DATOS')

# === Paso 1: Unir datos ===
valores = []
analistas = []
for col in df.columns:
    if df[col].dtype in [np.float64, np.int64]:
        for val in df[col].dropna():
            valores.append(val)
            analistas.append(col)

valores = np.array(valores)

# === Paso 2: Test de normalidad ===
if len(valores) <= 7:
    stat, p_value = shapiro(valores)
else:
    stat, p_value = normal_ad(valores)

es_normal = p_value > 0.05
tipo_distribucion = "Normal" if es_normal else "No Normal"
p_valor_texto = round(p_value, 5)

# === Paso 3: Calcular Z-Score ===
if es_normal:
    media = np.mean(valores)
    std = np.std(valores, ddof=1)
    z_scores = (valores - media) / std
    metodo = "Z-Score clásico"
else:
    mediana = np.median(valores)
    mad = np.median(np.abs(valores - mediana))
    s_robusto = 1.4826 * mad
    z_scores = (valores - mediana) / s_robusto
    metodo = "Z-Score robusto"

# === Paso 4: Calificaciones ===
calificaciones = []
for z in np.abs(z_scores):
    if z <= 2:
        calificaciones.append("SATISFACTORIO")
    elif z <= 3:
        calificaciones.append("CUESTIONABLE")
    else:
        calificaciones.append("NO SATISFACTORIO")

# === Paso 5: DataFrame resultado ===
df_resultado = pd.DataFrame({
    "Analista": analistas,
    "Valor": valores,
    "Z-Score": np.round(z_scores, 4),
    "|Z-Score|": np.round(np.abs(z_scores), 4),
    "Calificación": calificaciones,
    "Método Z aplicado": metodo,
    "Distribución": tipo_distribucion,
    "P-valor": p_valor_texto
})

# === Paso 6: Abrir el archivo con xlwings ===
app = xw.App(visible=False)
wb = xw.Book(archivo)
ws = wb.sheets['DETECCION_ATIPICOS']

# Escribir tabla a partir de celda B25
# (sin índice) y formatearla como Tabla de Excel con bordes y estilo
inicio = ws.range('B25')
inicio.options(index=False).value = df_resultado

# Determinar el rango que ocupa la tabla escrita
tabla_rng = inicio.expand()

# Eliminar tablas existentes para evitar duplicados al re-ejecutar
try:
    for lo in list(ws.api.ListObjects):
        lo.Delete()
except Exception:
    pass

# Crear una ListObject (Tabla de Excel) sobre el rango con encabezados
tabla = ws.api.ListObjects.Add(1, tabla_rng.api, None, 1)  # xlSrcRange=1, xlYes=1
try:
    tabla.Name = "Tabla_DeteccionAtipicos"
except Exception:
    pass

# Aplicar un estilo de tabla con bordes visibles
try:
    tabla.TableStyle = "TableStyleMedium9"
except Exception:
    pass

# Ajustes de presentación: autofit columnas y encabezados destacados
tabla_rng.columns.autofit()
encabezado = ws.range((tabla_rng.row, tabla_rng.column), (tabla_rng.row, tabla_rng.last_cell.column))
try:
    encabezado.api.HorizontalAlignment = -4108  # xlCenter
    encabezado.api.VerticalAlignment = -4108    # xlCenter
    encabezado.api.Font.Bold = True
except Exception:
    pass

# Asegurar bordes visibles en todo el rango de la tabla
try:
    # Índices de bordes en Excel: 7=Left, 8=Top, 9=Bottom, 10=Right, 11=InsideVertical, 12=InsideHorizontal
    for idx in [7, 8, 9, 10, 11, 12]:
        b = tabla_rng.api.Borders(idx)
        b.LineStyle = 1    # xlContinuous
        b.Weight = 2       # xlThin
except Exception:
    pass

# Escribir B14 y G4
ws.range('B14').value = (
    "Si existen datos atípicos en el conjunto de datos"
    if "NO SATISFACTORIO" in calificaciones else
    "No existen datos atípicos en el conjunto de datos"
)
ws.range('G4').value = "Si Aplica" if metodo == "Z-Score robusto" else "No Aplica"

# Guardar y cerrar
wb.save()
wb.close()
app.quit()

# Mensajes
print(f"Análisis completado: {metodo} ({tipo_distribucion}). p-valor = {p_value:.5f}")
