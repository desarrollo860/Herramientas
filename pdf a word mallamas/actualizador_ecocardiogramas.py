import re
import shutil
import tempfile
import tkinter as tk

from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import fitz  # PyMuPDF
from pdf2docx import Converter


# ==========================================================
# CONFIGURACIÓN
# ==========================================================

TITULO = (
    "REPORTE DE ECOCARDIOGRAMA TRANSTORÁCICO MODO M, "
    "BIDIMENSIONAL Y DOPPLER COLOR"
)

FORMATO_FECHA = "%d/%m/%Y"


# ==========================================================
# UTILIDADES
# ==========================================================

def normalizar(texto):
    """
    Normaliza espacios, saltos de línea y mayúsculas.
    Sirve para comparar textos aunque el PDF los tenga
    separados en diferentes líneas.
    """
    return re.sub(r"\s+", " ", texto).strip().upper()


def validar_fecha(fecha):
    """
    Valida una fecha con formato DD/MM/AAAA.
    """
    fecha = fecha.strip()

    if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", fecha):
        raise ValueError(
            "La fecha debe tener el formato DD/MM/AAAA."
        )

    try:
        datetime.strptime(fecha, FORMATO_FECHA)
    except ValueError:
        raise ValueError(
            "La fecha introducida no es válida."
        )

    return fecha


# ==========================================================
# BÚSQUEDA DE TEXTO EN PDF
# ==========================================================

def encontrar_linea(page, expresion):
    """
    Busca una línea específica dentro de una página PDF.

    Devuelve información de posición y estilo.
    """

    patron = re.compile(
        expresion,
        re.IGNORECASE
    )

    data = page.get_text("dict")

    for block in data["blocks"]:

        if "lines" not in block:
            continue

        for line in block["lines"]:

            texto = "".join(
                span["text"]
                for span in line["spans"]
            )

            if patron.search(texto):

                if not line["spans"]:
                    continue

                span = line["spans"][0]

                return {
                    "text": texto,
                    "bbox": fitz.Rect(line["bbox"]),
                    "size": span.get("size", 9),
                    "font": span.get(
                        "font",
                        "Arial"
                    ),
                    "color": span.get(
                        "color",
                        0
                    ),
                }

    return None


def encontrar_fecha(page):
    """
    Busca la línea que contiene:

        FECHA: 14/07/2026

    Importante:
    algunos PDF guardan internamente el texto en un orden
    diferente al orden visual. Por eso buscamos espacialmente
    la etiqueta FECHA y la fecha.
    """

    patron_fecha = re.compile(
        r"\d{1,2}/\d{1,2}/\d{4}"
    )

    patron_label = re.compile(
        r"FECHA\s*:?",
        re.IGNORECASE
    )

    data = page.get_text("dict")

    # ------------------------------------------------------
    # PRIMERA ESTRATEGIA
    # Buscar FECHA y la fecha dentro de la misma línea.
    # ------------------------------------------------------

    for block in data["blocks"]:

        if "lines" not in block:
            continue

        for line in block["lines"]:

            spans = line["spans"]

            texto = "".join(
                span["text"]
                for span in spans
            )

            if not patron_label.search(texto):
                continue

            span_fecha = None

            for span in spans:

                if patron_fecha.search(
                    span["text"]
                ):
                    span_fecha = span
                    break

            if span_fecha:

                match = patron_fecha.search(
                    span_fecha["text"]
                )

                return {
                    "line_bbox": fitz.Rect(
                        line["bbox"]
                    ),
                    "date_bbox": fitz.Rect(
                        span_fecha["bbox"]
                    ),
                    "date_text": match.group(0),
                    "size": span_fecha.get(
                        "size",
                        9
                    ),
                    "font": span_fecha.get(
                        "font",
                        "Arial"
                    ),
                }

    # ------------------------------------------------------
    # SEGUNDA ESTRATEGIA
    # Buscar palabras independientemente.
    # ------------------------------------------------------

    palabras = page.get_text("words")

    palabras_fecha = []
    palabras_label = []

    for palabra in palabras:

        texto = palabra[4].strip()

        if patron_fecha.fullmatch(texto):
            palabras_fecha.append(palabra)

        if patron_label.fullmatch(texto):
            palabras_label.append(palabra)

    for fecha_word in palabras_fecha:

        fecha_rect = fitz.Rect(
            fecha_word[:4]
        )

        for label_word in palabras_label:

            label_rect = fitz.Rect(
                label_word[:4]
            )

            misma_linea = (
                abs(
                    label_rect.y0 -
                    fecha_rect.y0
                ) < 8
            )

            if misma_linea:

                rect_linea = fitz.Rect(
                    min(
                        label_rect.x0,
                        fecha_rect.x0
                    ),
                    min(
                        label_rect.y0,
                        fecha_rect.y0
                    ),
                    max(
                        label_rect.x1,
                        fecha_rect.x1
                    ),
                    max(
                        label_rect.y1,
                        fecha_rect.y1
                    )
                )

                return {
                    "line_bbox": rect_linea,
                    "date_bbox": fecha_rect,
                    "date_text": fecha_word[4],
                    "size": 9,
                    "font": "Arial",
                }

    return None


# ==========================================================
# DETECCIÓN DEL TÍTULO
# ==========================================================

def titulo_existe(page):
    """
    Comprueba si el título ya existe en la página.
    """

    texto = page.get_text("text")

    return (
        normalizar(TITULO)
        in normalizar(texto)
    )


# ==========================================================
# ACTUALIZAR FECHA
# ==========================================================

def actualizar_fecha_pdf(page, nueva_fecha):
    """
    Reemplaza la línea completa de fecha.

    Siempre escribe:

        FECHA: DD/MM/AAAA

    Esto evita el problema:

        07/08/2026 FECHA:

    """

    info = encontrar_fecha(page)

    if not info:
        return False

    rect = info["line_bbox"]

    # ------------------------------------------------------
    # Cubrir solamente la línea de FECHA.
    # ------------------------------------------------------

    rect_cubrir = fitz.Rect(
        rect.x0 - 2,
        rect.y0 - 2,
        rect.x1 + 2,
        rect.y1 + 2
    )

    page.draw_rect(
        rect_cubrir,
        color=(1, 1, 1),
        fill=(1, 1, 1),
        overlay=True
    )

    # ------------------------------------------------------
    # Escribir nuevamente FECHA + fecha.
    # ------------------------------------------------------

    posicion_x = rect.x0
    posicion_y = rect.y1 - 1.5

    page.insert_text(
        (
            posicion_x,
            posicion_y
        ),
        f"FECHA: {nueva_fecha}",
        fontname="hebo",
        fontsize=info["size"],
        color=(0, 0, 0),
        overlay=True
    )

    return True


# ==========================================================
# INSERTAR TÍTULO
# ==========================================================

def insertar_titulo_pdf(page):
    """
    Agrega el título si no existe.

    El título queda:

    - Centrado.
    - En negrita.
    - En dos líneas.
    - Antes de PACIENTE.
    - En el espacio superior del informe.
    """

    # Si ya existe, no hacemos nada.
    if titulo_existe(page):
        return False

    paciente = encontrar_linea(
        page,
        r"PACIENTE\s*:?"
    )

    if not paciente:
        return False

    paciente_rect = paciente["bbox"]

    # ------------------------------------------------------
    # TÍTULO
    # ------------------------------------------------------

    titulo_dos_lineas = (
        "\n"
        "REPORTE DE ECOCARDIOGRAMA TRANSTORÁCICO "
        "MODO M, BIDIMENSIONAL Y DOPPLER\n"
        "COLOR"
    )

    # Tamaño de fuente.
    tamano = 11.5

    # ------------------------------------------------------
    # POSICIÓN
    #
    # PACIENTE normalmente comienza debajo del título.
    # Dejamos una separación visual adecuada.
    # ------------------------------------------------------

    separacion_paciente = 18

    y2 = (
        paciente_rect.y0
        - separacion_paciente
    )

    alto_titulo = 38

    y1 = y2 - alto_titulo

    margen_x = 48

    rect_titulo = fitz.Rect(
        margen_x,
        y1,
        page.rect.width - margen_x,
        y2
    )

    # ------------------------------------------------------
    # INSERTAR EN NEGRITA Y CENTRADO.
    # ------------------------------------------------------

    resultado = page.insert_textbox(
        rect_titulo,
        titulo_dos_lineas,
        fontname="hebo",
        fontsize=tamano,
        color=(0, 0, 0),
        align=fitz.TEXT_ALIGN_CENTER,
        lineheight=1.05,
        overlay=True
    )

    # Si no cabe, intentamos un poco más pequeño.
    if resultado < 0:

        page.insert_textbox(
            rect_titulo,
            titulo_dos_lineas,
            fontname="hebo",
            fontsize=10.5,
            color=(0, 0, 0),
            align=fitz.TEXT_ALIGN_CENTER,
            lineheight=1.0,
            overlay=True
        )

    return True


# ==========================================================
# MODIFICAR PDF
# ==========================================================

def modificar_pdf(
    pdf_original,
    pdf_modificado,
    nueva_fecha
):
    """
    Modifica el PDF original:

    1. Actualiza la fecha.
    2. Agrega el título si falta.
    3. Guarda un PDF temporal.

    El PDF original nunca se modifica.
    """

    documento = fitz.open(
        pdf_original
    )

    titulo_agregado = False
    fecha_actualizada = False

    try:

        for page in documento:

            # --------------------------------------------------
            # Actualizar fecha.
            # --------------------------------------------------

            if actualizar_fecha_pdf(
                page,
                nueva_fecha
            ):
                fecha_actualizada = True

            # --------------------------------------------------
            # Agregar título.
            # --------------------------------------------------

            if (
                not titulo_agregado
                and insertar_titulo_pdf(page)
            ):
                titulo_agregado = True

        # ------------------------------------------------------
        # Guardar PDF temporal.
        # ------------------------------------------------------

        documento.save(
            pdf_modificado,
            garbage=4,
            deflate=True
        )

    finally:

        documento.close()

    return (
        titulo_agregado,
        fecha_actualizada
    )


# ==========================================================
# CONVERTIR PDF A WORD
# ==========================================================

def convertir_pdf_a_docx(
    pdf,
    docx
):
    """
    Convierte el PDF modificado a Word.

    pdf2docx intenta conservar:
    - posiciones
    - tablas
    - fuentes
    - tamaños
    - estructura
    """

    converter = Converter(pdf)

    try:

        converter.convert(
            docx,
            start=0,
            end=None
        )

    finally:

        converter.close()


# ==========================================================
# PROCESAR UN DOCUMENTO
# ==========================================================

def procesar_pdf(
    pdf,
    carpeta_salida,
    fecha
):
    """
    Procesa un PDF completo.
    """

    nombre = Path(pdf).stem

    # ------------------------------------------------------
    # Crear carpeta temporal.
    # ------------------------------------------------------

    temporal_dir = tempfile.mkdtemp(
        prefix="ecocardiograma_"
    )

    try:

        pdf_modificado = str(
            Path(temporal_dir)
            / f"{nombre}_modificado.pdf"
        )

        docx_final = (
            Path(carpeta_salida)
            / f"{nombre}.docx"
        )

        # --------------------------------------------------
        # Modificar PDF.
        # --------------------------------------------------

        (
            titulo_agregado,
            fecha_actualizada
        ) = modificar_pdf(
            pdf,
            pdf_modificado,
            fecha
        )

        # --------------------------------------------------
        # Convertir a Word.
        # --------------------------------------------------

        convertir_pdf_a_docx(
            pdf_modificado,
            str(docx_final)
        )

        return {
            "archivo": docx_final,
            "titulo_agregado": titulo_agregado,
            "fecha_actualizada": fecha_actualizada
        }

    finally:

        # Eliminar archivos temporales.
        shutil.rmtree(
            temporal_dir,
            ignore_errors=True
        )


# ==========================================================
# INTERFAZ
# ==========================================================

def seleccionar_pdfs():

    archivos = (
        filedialog.askopenfilenames(
            title="Seleccionar documentos PDF",
            filetypes=[
                (
                    "Archivos PDF",
                    "*.pdf"
                )
            ]
        )
    )

    if not archivos:
        return

    lista_pdfs.delete(
        0,
        tk.END
    )

    for archivo in archivos:

        lista_pdfs.insert(
            tk.END,
            archivo
        )

    etiqueta_archivos.config(
        text=(
            f"{len(archivos)} "
            f"documento(s) seleccionado(s)"
        )
    )


def seleccionar_carpeta_salida():

    carpeta = (
        filedialog.askdirectory(
            title=(
                "Seleccionar carpeta de resultados"
            )
        )
    )

    if carpeta:

        carpeta_salida.set(
            carpeta
        )


def actualizar_estado_fecha():

    if usar_hoy.get():

        entrada_fecha.config(
            state="disabled"
        )

        entrada_fecha.delete(
            0,
            tk.END
        )

        etiqueta_fecha.config(
            text=(
                "Se utilizará: "
                f"{datetime.now().strftime(FORMATO_FECHA)}"
            )
        )

    else:

        entrada_fecha.config(
            state="normal"
        )

        etiqueta_fecha.config(
            text=(
                "Introduce DD/MM/AAAA"
            )
        )


def obtener_fecha():

    if usar_hoy.get():

        return datetime.now().strftime(
            FORMATO_FECHA
        )

    return validar_fecha(
        entrada_fecha.get()
    )


# ==========================================================
# PROCESAR TODOS
# ==========================================================

def procesar():

    archivos = lista_pdfs.get(
        0,
        tk.END
    )

    # ------------------------------------------------------
    # Validar archivos.
    # ------------------------------------------------------

    if not archivos:

        messagebox.showwarning(
            "Sin documentos",
            (
                "Selecciona al menos "
                "un archivo PDF."
            )
        )

        return

    # ------------------------------------------------------
    # Validar carpeta.
    # ------------------------------------------------------

    salida = (
        carpeta_salida
        .get()
        .strip()
    )

    if not salida:

        messagebox.showwarning(
            "Carpeta de salida",
            (
                "Selecciona la carpeta "
                "donde se guardarán "
                "los Word."
            )
        )

        return

    # ------------------------------------------------------
    # Validar fecha.
    # ------------------------------------------------------

    try:

        fecha = obtener_fecha()

    except ValueError as error:

        messagebox.showerror(
            "Fecha incorrecta",
            str(error)
        )

        return

    # ------------------------------------------------------
    # Crear carpeta.
    # ------------------------------------------------------

    Path(salida).mkdir(
        parents=True,
        exist_ok=True
    )

    # ------------------------------------------------------
    # Desactivar botones.
    # ------------------------------------------------------

    boton_procesar.config(
        state="disabled"
    )

    boton_pdfs.config(
        state="disabled"
    )

    progreso["maximum"] = len(
        archivos
    )

    progreso["value"] = 0

    resultados = []
    errores = []

    # ------------------------------------------------------
    # Procesar.
    # ------------------------------------------------------

    try:

        for numero, pdf in enumerate(
            archivos,
            start=1
        ):

            etiqueta_estado.config(
                text=(
                    f"Procesando "
                    f"{numero}/"
                    f"{len(archivos)}: "
                    f"{Path(pdf).name}"
                )
            )

            ventana.update_idletasks()

            try:

                resultado = procesar_pdf(
                    pdf,
                    salida,
                    fecha
                )

                resultados.append(
                    resultado
                )

            except Exception as error:

                errores.append(
                    (
                        f"{Path(pdf).name}: "
                        f"{error}"
                    )
                )

            progreso["value"] = numero

            ventana.update_idletasks()

    finally:

        boton_procesar.config(
            state="normal"
        )

        boton_pdfs.config(
            state="normal"
        )

    etiqueta_estado.config(
        text="Proceso terminado."
    )

    # ------------------------------------------------------
    # Mostrar resultados.
    # ------------------------------------------------------

    mensaje = (
        "PROCESO TERMINADO\n\n"
        f"Documentos procesados: "
        f"{len(resultados)}\n"
        f"Errores: {len(errores)}\n"
        f"Fecha utilizada: {fecha}\n\n"
        "Carpeta de resultados:\n"
        f"{salida}\n\n"
    )

    if resultados:

        mensaje += (
            "RESULTADOS:\n"
        )

        for resultado in resultados:

            mensaje += (
                f"\n✓ "
                f"{resultado['archivo'].name}\n"
                "  Título agregado: "
                f"{'Sí' if resultado['titulo_agregado'] else 'No (ya existía)'}\n"
                "  Fecha actualizada: "
                f"{'Sí' if resultado['fecha_actualizada'] else 'No encontrada'}\n"
            )

    if errores:

        mensaje += (
            "\n\nERRORES:\n"
        )

        for error in errores:

            mensaje += (
                f"\n✗ {error}"
            )

    messagebox.showinfo(
        "Resultados",
        mensaje
    )


# ==========================================================
# CREAR INTERFAZ
# ==========================================================

ventana = tk.Tk()

ventana.title(
    "Actualizador de Ecocardiogramas"
)

ventana.geometry(
    "850x700"
)

ventana.minsize(
    750,
    600
)


# ----------------------------------------------------------
# Estilo
# ----------------------------------------------------------

estilo = ttk.Style()

try:

    estilo.theme_use(
        "vista"
    )

except tk.TclError:

    pass


# ----------------------------------------------------------
# Contenedor
# ----------------------------------------------------------

contenedor = ttk.Frame(
    ventana,
    padding=20
)

contenedor.pack(
    fill="both",
    expand=True
)


# ----------------------------------------------------------
# Título de aplicación
# ----------------------------------------------------------

ttk.Label(
    contenedor,
    text=(
        "ACTUALIZADOR DE "
        "ECOCARDIOGRAMAS"
    ),
    font=(
        "Segoe UI",
        18,
        "bold"
    )
).pack(
    pady=(0, 5)
)


ttk.Label(
    contenedor,
    text=(
        "Convierte PDF a Word "
        "actualizando fecha y título "
        "sin modificar los PDF originales."
    )
).pack(
    pady=(0, 20)
)


# ==========================================================
# DOCUMENTOS PDF
# ==========================================================

ttk.Label(
    contenedor,
    text="DOCUMENTOS PDF",
    font=(
        "Segoe UI",
        10,
        "bold"
    )
).pack(
    anchor="w"
)


frame_lista = ttk.Frame(
    contenedor
)

frame_lista.pack(
    fill="both",
    expand=True,
    pady=8
)


lista_pdfs = tk.Listbox(
    frame_lista,
    selectmode=tk.EXTENDED,
    height=12
)

lista_pdfs.pack(
    side="left",
    fill="both",
    expand=True
)


scroll = ttk.Scrollbar(
    frame_lista,
    orient="vertical",
    command=lista_pdfs.yview
)

scroll.pack(
    side="right",
    fill="y"
)


lista_pdfs.config(
    yscrollcommand=scroll.set
)


frame_botones_pdf = ttk.Frame(
    contenedor
)

frame_botones_pdf.pack(
    fill="x"
)


boton_pdfs = ttk.Button(
    frame_botones_pdf,
    text="Seleccionar PDF",
    command=seleccionar_pdfs
)

boton_pdfs.pack(
    side="left"
)


etiqueta_archivos = ttk.Label(
    frame_botones_pdf,
    text=(
        "Ningún documento seleccionado"
    )
)

etiqueta_archivos.pack(
    side="left",
    padx=15
)


# ==========================================================
# FECHA
# ==========================================================

ttk.Label(
    contenedor,
    text="FECHA",
    font=(
        "Segoe UI",
        10,
        "bold"
    )
).pack(
    anchor="w",
    pady=(20, 5)
)


usar_hoy = tk.BooleanVar(
    value=True
)


ttk.Checkbutton(
    contenedor,
    text="Usar fecha de hoy",
    variable=usar_hoy,
    command=actualizar_estado_fecha
).pack(
    anchor="w"
)


frame_fecha = ttk.Frame(
    contenedor
)

frame_fecha.pack(
    fill="x",
    pady=5
)


ttk.Label(
    frame_fecha,
    text="Fecha personalizada:"
).pack(
    side="left"
)


entrada_fecha = ttk.Entry(
    frame_fecha,
    width=18,
    state="disabled"
)

entrada_fecha.pack(
    side="left",
    padx=10
)


etiqueta_fecha = ttk.Label(
    frame_fecha,
    text=(
        "Se utilizará: "
        f"{datetime.now().strftime(FORMATO_FECHA)}"
    )
)

etiqueta_fecha.pack(
    side="left"
)


# ==========================================================
# CARPETA DE RESULTADOS
# ==========================================================

ttk.Label(
    contenedor,
    text="CARPETA DE RESULTADOS",
    font=(
        "Segoe UI",
        10,
        "bold"
    )
).pack(
    anchor="w",
    pady=(20, 5)
)


carpeta_salida = tk.StringVar()


frame_salida = ttk.Frame(
    contenedor
)

frame_salida.pack(
    fill="x"
)


ttk.Entry(
    frame_salida,
    textvariable=carpeta_salida
).pack(
    side="left",
    fill="x",
    expand=True
)


ttk.Button(
    frame_salida,
    text="Elegir carpeta",
    command=seleccionar_carpeta_salida
).pack(
    side="left",
    padx=(10, 0)
)


# ==========================================================
# PROGRESO
# ==========================================================

etiqueta_estado = ttk.Label(
    contenedor,
    text="Esperando documentos..."
)

etiqueta_estado.pack(
    anchor="w",
    pady=(20, 5)
)


progreso = ttk.Progressbar(
    contenedor,
    orient="horizontal",
    mode="determinate"
)

progreso.pack(
    fill="x",
    pady=(0, 20)
)


# ==========================================================
# BOTÓN PROCESAR
# ==========================================================

boton_procesar = ttk.Button(
    contenedor,
    text="PROCESAR DOCUMENTOS",
    command=procesar
)

boton_procesar.pack(
    ipadx=30,
    ipady=10
)


ttk.Label(
    contenedor,
    text=(
        "Los PDF originales nunca se modifican. "
        "Los documentos Word se generan en la carpeta seleccionada."
    ),
    justify="center"
).pack(
    pady=20
)


# ==========================================================
# INICIAR
# ==========================================================

ventana.mainloop()