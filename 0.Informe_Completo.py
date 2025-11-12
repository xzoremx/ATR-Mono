import subprocess

archivo_origen = "test.xlsm"  # Definir el archivo origen

script1 = "Tratamiento_Estadistico.py"
script2 = "Creación_Gráficos.py"
script3 = "Generación_PDF.py"
script4 = "detección_atípicos.py"

try:
    # Ejecutar el primer script con el argumento
    subprocess.run(["python", script1, archivo_origen], check=True)

    # Ejecutar el segundo script con el argumento
    subprocess.run(["python", script2, archivo_origen], check=True)

    # Ejecutar el tercer script con el argumento
    subprocess.run(["python", script3, archivo_origen], check=True)

    # Ejecutar el cuarto script con el argumento
    subprocess.run(["python", script4, archivo_origen], check=True)

except subprocess.CalledProcessError as e:
    print(f"Error al ejecutar el script: {e}")
 