import os
import re
import pandas as pd
import pdfplumber

def extraer_datos_paciente(ruta_pdf):
    """
    Extrae el texto de la primera página del PDF y aplica expresiones regulares
    optimizadas para el formato del reporte clínico.
    """
    texto_completo = ""
    
    # Abrir el PDF y extraer el texto (la cabecera está en la página 1)
    with pdfplumber.open(ruta_pdf) as pdf:
        if len(pdf.pages) > 0:
            texto_completo = pdf.pages[0].extract_text()

    if not texto_completo:
        return None

    # Expresiones regulares ajustadas al formato UPESUR
    patron_paciente = r"PACIENTE:\s*([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+)"
    patron_edad     = r"EDAD:\s*(\d+)\s*(?:AÑOS|Años|años)?"
    patron_fecha    = r"FECHA:\s*(\d{2}/\d{2}/\d{4})"
    patron_eps      = r"EPS:\s*([A-Za-z0-9ÁÉÍÓÚáéíóúÑñ\s]+)"
    patron_cedula   = r"CEDULA:\s*([0-9\.\-]+)"

    # Búsqueda de coincidencias
    match_paciente = re.search(patron_paciente, texto_completo, re.IGNORECASE)
    match_edad     = re.search(patron_edad, texto_completo, re.IGNORECASE)
    match_fecha    = re.search(patron_fecha, texto_completo, re.IGNORECASE)
    match_eps      = re.search(patron_eps, texto_completo, re.IGNORECASE)
    match_cedula   = re.search(patron_cedula, texto_completo, re.IGNORECASE)

    # Limpieza de resultados
    return {
        "Cédula": match_cedula.group(1).strip() if match_cedula else "No encontrado",
        "Nombre Paciente": match_paciente.group(1).strip() if match_paciente else "No encontrado",
        "Edad": match_edad.group(1).strip() if match_edad else "No encontrado",
        "Fecha": match_fecha.group(1).strip() if match_fecha else "No encontrado",
        "EPS": match_eps.group(1).strip() if match_eps else "No encontrado",
        "Archivo": os.path.basename(ruta_pdf)
    }

def procesar_lote_pdfs(directorio_entrada, salida_excel, salida_csv=None):
    """
    Recorre un directorio entero con reportes en PDF y exporta los datos recopilados.
    """
    lista_pacientes = []

    # Validar la ruta ingresada
    if not os.path.exists(directorio_entrada):
        print(f"Error: La ruta '{directorio_entrada}' no existe.")
        return

    # Iterar sobre los archivos
    archivos = [f for f in os.listdir(directorio_entrada) if f.lower().endswith('.pdf')]
    
    if not archivos:
        print("No se encontraron archivos PDF en la carpeta especificada.")
        return

    print(f"Iniciando procesamiento de {len(archivos)} archivos PDF...\n")

    for archivo in archivos:
        ruta_archivo = os.path.join(directorio_entrada, archivo)
        try:
            datos = extraer_datos_paciente(ruta_archivo)
            if datos:
                lista_pacientes.append(datos)
                print(f"✓ Procesado con éxito: {archivo}")
            else:
                print(f"⚠ No se pudo leer texto en: {archivo}")
        except Exception as error:
            print(f"✗ Error al procesar {archivo}: {error}")

    # Generar DataFrame con Pandas
    df = pd.DataFrame(lista_pacientes)
    
    # Reordenar las columnas
    columnas_orden = ["Cédula", "Nombre Paciente", "Edad", "Fecha", "EPS", "Archivo"]
    df = df[columnas_orden]

    # Exportación a Excel
    df.to_excel(salida_excel, index=False, engine='openpyxl')
    print(f"\n Archivo Excel generado: {salida_excel}")

    # Exportación a CSV
    if salida_csv:
        df.to_csv(salida_csv, index=False, encoding='utf-8-sig')
        print(f" Archivo CSV generado: {salida_csv}")

# --- EJECUCIÓN PRINCIPAL ---
if __name__ == "__main__":
    CARPETA_PDFS = "./mis_pdfs"  # Coloca aquí el nombre o la ruta de tu carpeta
    ARCHIVO_EXCEL = "reporte_pacientes_upesur.xlsx"
    ARCHIVO_CSV = "reporte_pacientes_upesur.csv"

    procesar_lote_pdfs(CARPETA_PDFS, ARCHIVO_EXCEL, ARCHIVO_CSV)