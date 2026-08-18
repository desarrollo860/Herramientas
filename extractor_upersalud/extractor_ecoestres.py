import os
import re
import pandas as pd
import pdfplumber

def extraer_datos_paciente(ruta_pdf):
    """
    Extrae la información relevante del paciente leyendo la primera página del PDF.
    Funciona tanto para Ecocardiograma Transtorácico como para Ecocardiograma Estrés.
    """
    texto_pagina = ""
    
    with pdfplumber.open(ruta_pdf) as pdf:
        if len(pdf.pages) > 0:
            # La información siempre está en la primera página
            texto_pagina = pdf.pages[0].extract_text()

    if not texto_pagina:
        return None

    # --- EXPRESIONES REGULARES FLEXIBLES ---
    # Soporta 'PACIENTE:' o 'NOMBRE:'
    patron_nombre = r"(?:PACIENTE|NOMBRE):\s*([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+)"
    
    # Soporta 'CEDULA:' seguido de espacio o salto de línea con números
    patron_cedula = r"(?:CEDULA|CÉDULA|DOCUMENTO|IDENTIFICACIÓN):\s*([\d\.\-]+)"
    
    # Soporta 'EDAD:' seguido del número
    patron_edad = r"EDAD:\s*(\d+)"
    
    # Soporta 'FECHA:' en formato DD/MM/YYYY
    patron_fecha = r"FECHA:\s*(\d{2}/\d{2}/\d{4})"
    
    # Soporta 'EPS:' capturando texto de la misma línea (si existe)
    patron_eps = r"EPS:\s*([A-Za-z0-9ÁÉÍÓÚáéíóúÑñ\s]+)?"

    # --- BÚSQUEDA Y EXTRACTION ---
    match_nombre = re.search(patron_nombre, texto_pagina, re.IGNORECASE)
    match_cedula = re.search(patron_cedula, texto_pagina, re.IGNORECASE)
    match_edad   = re.search(patron_edad, texto_pagina, re.IGNORECASE)
    match_fecha  = re.search(patron_fecha, texto_pagina, re.IGNORECASE)
    
    # Búsqueda específica para EPS
    match_eps    = re.search(patron_eps, texto_pagina, re.IGNORECASE)

    # Limpieza de valores
    nombre = match_nombre.group(1).strip() if match_nombre else "No encontrado"
    
    # Si el nombre capturó palabras reservadas por un mal salto de línea, se limpia
    if "\n" in nombre:
        nombre = nombre.split("\n")[0].strip()

    cedula = match_cedula.group(1).strip() if match_cedula else "No encontrado"
    edad   = match_edad.group(1).strip() if match_edad else "No encontrado"
    fecha  = match_fecha.group(1).strip() if match_fecha else "No encontrado"
    
    # Manejo de EPS vacía o no especificada
    eps = "No especificado"
    if match_eps and match_eps.group(1):
        val_eps = match_eps.group(1).strip()
        # Evitar capturar la siguiente etiqueta si la línea estaba vacía
        if val_eps and not any(kw in val_eps.upper() for kw in ["FECHA", "EDAD", "MOTIVO"]):
            eps = val_eps

    return {
        "Cédula": cedula,
        "Nombre Paciente": nombre,
        "Edad": edad,
        "Fecha": fecha,
        "EPS": eps,
        "Archivo Source": os.path.basename(ruta_pdf)
    }

def procesar_carpeta_completa(carpeta_pdf, archivo_excel, archivo_csv=None):
    """
    Procesa todos los PDFs en la carpeta especificada y genera reportes en Excel y CSV.
    """
    if not os.path.exists(carpeta_pdf):
        print(f"La carpeta '{carpeta_pdf}' no existe.")
        return

    archivos_pdf = [f for f in os.listdir(carpeta_pdf) if f.lower().endswith(".pdf")]
    
    if not archivos_pdf:
        print("No se encontraron archivos .pdf en la carpeta.")
        return

    resultados = []
    print(f"Procesando {len(archivos_pdf)} archivos PDF...\n")

    for pdf in archivos_pdf:
        ruta_pdf = os.path.join(carpeta_pdf, pdf)
        try:
            datos = extraer_datos_paciente(ruta_pdf)
            if datos:
                resultados.append(datos)
                print(f" [OK] Extraído: {pdf}")
            else:
                print(f" [ADVERTENCIA] No se pudo leer contenido en: {pdf}")
        except Exception as error:
            print(f" [ERROR] Error procesando {pdf}: {error}")

    # Estructuración con pandas
    df = pd.DataFrame(resultados)
    
    # Reordenamiento estándar de columnas
    columnas = ["Cédula", "Nombre Paciente", "Edad", "Fecha", "EPS", "Archivo Source"]
    df = df[columnas]

    # Exportación
    df.to_excel(archivo_excel, index=False, engine='openpyxl')
    print(f"\n Excel exportado correctamente: {archivo_excel}")

    if archivo_csv:
        df.to_csv(archivo_csv, index=False, encoding='utf-8-sig')
        print(f" CSV exportado correctamente: {archivo_csv}")

if __name__ == "__main__":
    CARPETA_PDFS = "./mis_pdfs_ecoestres"  # Ajusta la ruta a tu carpeta con PDFs
    SALIDA_EXCEL = "pacientes_extraidos_ecoestre.xlsx"
    SALIDA_CSV = "pacientes_extraidos_ecoestre.csv"

    procesar_carpeta_completa(CARPETA_PDFS, SALIDA_EXCEL, SALIDA_CSV)