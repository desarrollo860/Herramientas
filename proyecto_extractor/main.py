import os
import re
import pdfplumber
import pandas as pd


def extraer_datos_pdf(ruta_pdf):
    """
    Extrae la información requerida de un archivo PDF específico.
    """
    nombre_archivo = os.path.basename(ruta_pdf)
    
    # Valores por defecto en caso de no encontrar coincidencia
    datos = {
        "Nombre PDF": nombre_archivo,
        "Nombre Paciente": None,
        "Documento (CC)": None,
        "Edad": None,
        "Fecha (INICIA)": None
    }
    
    try:
        with pdfplumber.open(ruta_pdf) as pdf:
            texto_completo = ""
            for pagina in pdf.pages:
                texto_pagina = pagina.extract_text()
                if texto_pagina:
                    texto_completo += texto_pagina + "\n"

        # Regex para los campos requeridos basados en la estructura exacta del documento:
        
        # NOMBRE: NOMBRE COMPLETO
        match_nombre = re.search(r'NOMBRE:\s*(.+)', texto_completo, re.IGNORECASE)
        if match_nombre:
            datos["Nombre Paciente"] = match_nombre.group(1).strip()

        # CC: NUMERO
        match_cc = re.search(r'CC:\s*(\d+)', texto_completo, re.IGNORECASE)
        if match_cc:
            datos["Documento (CC)"] = match_cc.group(1).strip()

        # EDAD: XX AÑOS
        match_edad = re.search(r'EDAD:\s*(.+)', texto_completo, re.IGNORECASE)
        if match_edad:
            datos["Edad"] = match_edad.group(1).strip()

        # INICIA: FECHA Y HORA (ejemplo: 2026/07/27 A LAS 09:38:00)
        match_inicia = re.search(r'INICIA:\s*(.+)', texto_completo, re.IGNORECASE)
        if match_inicia:
            datos["Fecha (INICIA)"] = match_inicia.group(1).strip()

    except Exception as e:
        print(f"Error al procesar el archivo {nombre_archivo}: {e}")

    return datos


def procesar_carpeta_pdfs(carpeta_origen, archivo_salida_excel, archivo_salida_csv):
    """
    Recorre una carpeta de PDFs, extrae la información y exporta a Excel y plano (CSV).
    """
    if not os.path.exists(carpeta_origen):
        print(f"Error: La carpeta '{carpeta_origen}' no existe.")
        return

    archivos = [f for f in os.listdir(carpeta_origen) if f.lower().endswith('.pdf')]
    
    if not archivos:
        print(f"No se encontraron archivos PDF en la carpeta '{carpeta_origen}'.")
        return

    print(f"Se encontraron {len(archivos)} archivos PDF. Procesando...")

    registros = []
    for archivo in archivos:
        ruta_pdf = os.path.join(carpeta_origen, archivo)
        info = extraer_datos_pdf(ruta_pdf)
        registros.append(info)

    # Convertir lista de diccionarios a DataFrame de Pandas
    df = pd.DataFrame(registros)

    # 1. Exportar a Excel
    df.to_excel(archivo_salida_excel, index=False, engine='openpyxl')
    print(f"✔ Datos exportados exitosamente a Excel: {archivo_salida_excel}")

    # 2. Exportar a Archivo Plano (CSV delimtado por pipes/barras)
    df.to_csv(archivo_salida_csv, index=False, sep='|', encoding='utf-8-sig')
    print(f"✔ Datos exportados exitosamente a Archivo Plano (CSV): {archivo_salida_csv}")


if __name__ == "__main__":
    # Configuración de rutas
    CARPETA_PDFS = "./pdfs"
    EXCEL_SALIDA = "reporte_pacientes.xlsx"
    CSV_SALIDA = "reporte_pacientes.csv"

    # Ejecución del pipeline
    procesar_carpeta_pdfs(CARPETA_PDFS, EXCEL_SALIDA, CSV_SALIDA)