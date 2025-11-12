import pandas as pd
import xlwings as xw
import scipy.stats as stats
import numpy as np
import matplotlib.pyplot as plt
from statsmodels.stats.diagnostic import normal_ad
import sys
import os

# Ruta del archivo Excel
archivo_origen = sys.argv[1]  

# Cargar las hojas especificadas
df_ingreso = pd.read_excel(archivo_origen, sheet_name="INGRESO_DATOS", engine="openpyxl")

# Filtrar solo columnas numéricas
df_ingreso = df_ingreso.select_dtypes(include='number')
cantidad_analistas = df_ingreso.shape[1]

# Abrir el archivo con xlwings
app = xw.App(visible=False)
wb = xw.Book(archivo_origen)

# Crear nuevas hojas para los gráficos si no existen
sheets = ["GRAFICOS_NORMALIDAD", "GRAFICOS_DISPERSION", "GRAFICOS_TENDENCIACENTRAL"]
for sheet in sheets:
    if sheet in [s.name for s in wb.sheets]:
        wb.sheets[sheet].delete()
    wb.sheets.add(sheet, after=wb.sheets[-1])

# Obtener los objetos de las hojas
grafico_normalidad = wb.sheets["GRAFICOS_NORMALIDAD"]
grafico_dispersion = wb.sheets["GRAFICOS_DISPERSION"]
grafico_tendencia = wb.sheets["GRAFICOS_TENDENCIACENTRAL"]

# Crear gráficos e insertarlos en Excel
for i, col in enumerate(df_ingreso.columns):
    datos = df_ingreso[col].dropna()

    # --- HISTOGRAMA ---
    fig, ax = plt.subplots(figsize=(5, 4))
    ax.hist(datos, bins=10, alpha=0.7, color='b', edgecolor='black', density=True)
    
    xmin, xmax = ax.get_xlim()
    x = np.linspace(xmin, xmax, 100)
    p = stats.norm.pdf(x, datos.mean(), datos.std())
    ax.plot(x, p, 'k', linewidth=2)
    
    ax.set_title(f"Histograma de {col}")
    ax.set_xlabel("Valor")
    ax.set_ylabel("Densidad")

    # Guardar imagen temporal
    output_dir = os.path.dirname(os.path.abspath(__file__))
    hist_path = os.path.join(output_dir, f"hist_{col}.png")
    fig.savefig(hist_path, dpi=300)
    plt.close(fig)

    # --- QQ-PLOT ---
    fig, ax = plt.subplots(figsize=(5, 4))
    stats.probplot(datos, dist="norm", plot=ax)
    ax.set_title(f"QQ-Plot de {col}")

    qq_path = os.path.join(output_dir, f"qq_{col}.png")
    fig.savefig(qq_path, dpi=300)
    plt.close(fig)

    # Insertar imágenes en Excel
    fila = 1 + i * 25  # A1, A25, A50, etc.
    
    # Insertar histograma en columna A
    grafico_normalidad.pictures.add(hist_path, name=f"Hist_{col}", anchor=grafico_normalidad.range(f"A{fila}"))
    os.remove(hist_path)

    # Insertar QQ-Plot en columna G
    grafico_normalidad.pictures.add(qq_path, name=f"QQ_{col}", anchor=grafico_normalidad.range(f"G{fila}"))
    os.remove(qq_path)

print("Gráficos insertados en Excel correctamente.")

# ===============================
# Verificar normalidad de los analistas
# ===============================
es_normal_todos = True
normalidad_resultados = {}

for analista in df_ingreso.columns:
    datos = df_ingreso[analista].dropna()
    n = len(datos)

    if n > 7:
        stat, p_value = normal_ad(datos)   # Anderson-Darling de statsmodels
        es_normal = p_value >= 0.05
    else:
        resultado = stats.shapiro(datos)  # Shapiro-Wilk
        es_normal = resultado.pvalue >= 0.05

    normalidad_resultados[analista] = es_normal
    if not es_normal:
        es_normal_todos = False


# Gráfico de dispersión: Intervalos de confianza de Bonferroni para Desv. Estándar (Horizontal)
fig, ax = plt.subplots(figsize=(8, 5))
for i, analista in enumerate(df_ingreso.columns):
    datos = df_ingreso[analista].dropna()
    n = len(datos)
    std = np.std(datos, ddof=1)
    alpha = 0.05 / cantidad_analistas  # Bonferroni
    chi2_lower = stats.chi2.ppf(1 - alpha / 2, df=n-1)
    chi2_upper = stats.chi2.ppf(alpha / 2, df=n-1)
    lower_bound = np.sqrt((n-1) * std**2 / chi2_lower)
    upper_bound = np.sqrt((n-1) * std**2 / chi2_upper)
    
    # Invertir los ejes para orientación horizontal
    ax.errorbar(std, i + 1, xerr=[[std - lower_bound], [upper_bound - std]], fmt='o', label=analista)

ax.set_yticks(range(1, cantidad_analistas + 1))
ax.set_yticklabels(df_ingreso.columns)
ax.set_title("Intervalos de Confianza Bonferroni (Desv. Estándar)")
ax.set_xlabel("Desviación Estándar")
ax.set_ylabel("Analistas")

grafico_dispersion.pictures.add(fig, name="Dispersion", update=True)
plt.close(fig)


# Gráfico de tendencia central: Boxplot si no es normal, Intervalos de Confianza para la media si es normal
fig, ax = plt.subplots(figsize=(8, 5))
if es_normal_todos:
    for i, analista in enumerate(df_ingreso.columns):
        datos = df_ingreso[analista].dropna()
        n = len(datos)
        mean = np.mean(datos)
        std_err = stats.sem(datos)
        conf_interval = stats.t.interval(0.95, df=n-1, loc=mean, scale=std_err)
        ax.errorbar(i + 1, mean, yerr=[[mean - conf_interval[0]], [conf_interval[1] - mean]], fmt='o', label=analista)
    ax.set_title("Intervalos de Confianza para la Media")
    ax.set_ylabel("Media")
else:
    ax.boxplot([df_ingreso[analista].dropna() for analista in df_ingreso.columns], labels=df_ingreso.columns)
    ax.set_title("Boxplot (Datos No Normales)")
    ax.set_ylabel("Valor")

grafico_tendencia.pictures.add(fig, name="TendenciaCentral", update=True)
plt.close(fig)

# Guardar y cerrar el archivo Excel
wb.save(archivo_origen)
wb.close()
app.quit()

print("Gráficos Insertados")


