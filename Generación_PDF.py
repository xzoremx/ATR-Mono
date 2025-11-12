import os
import win32com.client
import fitz
import sys


archivo_origen = sys.argv[1]

# Obtener la carpeta donde está el script
script_dir = os.path.dirname(os.path.abspath(__file__))
archivo_ruta = os.path.join(script_dir, archivo_origen)  # Ruta absoluta

def excel_to_pdf(excel_path, sheet_name, temp_pdf):
    try:
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"El archivo '{excel_path}' no existe.")

        # Iniciar Excel
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False  # Ocultar Excel
        workbook = None  # Inicializar workbook

        try:
            workbook = excel.Workbooks.Open(excel_path)

            # Verificar si la hoja existe
            if sheet_name not in [s.Name for s in workbook.Sheets]:
                raise ValueError(f"La hoja '{sheet_name}' no existe en el archivo.")

            sheet = workbook.Sheets(sheet_name)

            # Exportar la hoja a PDF
            sheet.ExportAsFixedFormat(
                Type=0,  # xlTypePDF
                Filename=temp_pdf,
                Quality=0,  # xlQualityStandard
                IncludeDocProperties=True,
                IgnorePrintAreas=False,
                OpenAfterPublish=False
            )

            print(f"PDF temporal generado: {temp_pdf}")

        finally:
            if workbook:
                workbook.Close(SaveChanges=False)
            excel.Quit()

    except Exception as e:
        print(f"Error en excel_to_pdf: {e}")

def extract_pages(input_pdf, output_pdf, pages):
    try:
        if not os.path.exists(input_pdf):
            raise FileNotFoundError(f"El archivo '{input_pdf}' no existe.")

        doc = fitz.open(input_pdf)
        new_doc = fitz.open()

        for page_num in pages:
            if 1 <= page_num <= len(doc):  # Verifica que la página exista
                new_doc.insert_pdf(doc, from_page=page_num-1, to_page=page_num-1)
            else:
                print(f"Advertencia: La página {page_num} no existe en el PDF.")

        new_doc.save(output_pdf)
        new_doc.close()
        doc.close()

        print(f"PDF final generado con las páginas {pages}: {output_pdf}")

    except Exception as e:
        print(f"Error en extract_pages: {e}")

#  Uso del script
temp_pdf = os.path.join(script_dir, "temp_output.pdf")  # PDF temporal
output_pdf = os.path.join(script_dir, "Evaluación Estadística.pdf")  # PDF final

# Generar el PDF completo desde Excel
excel_to_pdf(archivo_ruta, "TRATAMIENTO_RESULTADOS", temp_pdf)

# Extraer solo las páginas deseadas
extract_pages(temp_pdf, output_pdf, [1, 2, 3, 6, 9])

# Eliminar el archivo temporal
if os.path.exists(temp_pdf):
    os.remove(temp_pdf)
    print(f"Archivo temporal eliminado: {temp_pdf}")

