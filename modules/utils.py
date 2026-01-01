# modules/utils.py
from tkinter import messagebox
import os
import subprocess
import platform
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font

# =========================
# FUNCIONES GENERALES
# =========================
def autoajustar_columnas(sheet):
    """Ajusta automáticamente el ancho de columnas en un Excel y pone negrita en la cabecera."""
    try:
        for celda in sheet[1]:
            celda.font = Font(bold=True)
        for columna in sheet.columns:
            largo_max = 0
            letra_columna = get_column_letter(columna[0].column)
            for celda in columna:
                try:
                    if celda.value:
                        largo_max = max(largo_max, len(str(celda.value)))
                except Exception:
                    pass
            sheet.column_dimensions[letra_columna].width = largo_max + 2
    except Exception:
        pass

def abrir_archivo(ruta):
    """Abre un archivo con el programa por defecto según el sistema operativo."""
    try:
        if platform.system() == "Windows":
            os.startfile(ruta)
        elif platform.system() == "Darwin":
            subprocess.call(["open", ruta])
        else:
            subprocess.call(["xdg-open", ruta])
    except Exception as e:
        messagebox.showwarning("Advertencia", f"No se pudo abrir el archivo automáticamente: {e}")

# Estas funciones ahora reciben los widgets como parámetros
def actualizar_estado(estado_label, ventana, texto):
    """Actualiza el label de estado."""
    estado_label.config(text=texto)
    ventana.update_idletasks()

def actualizar_progreso(progress_bar, progress_label, ventana, valor, texto=""):
    """Actualiza la barra de progreso y el texto opcional."""
    progress_bar['value'] = valor
    if texto:
        progress_label.config(text=texto)
    ventana.update_idletasks()

def mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label):
    """Muestra la barra de progreso."""
    progress_frame.pack(pady=5, before=estado_label)
    progress_bar['value'] = 0
    progress_label.config(text="Iniciando...")

def ocultar_progreso(progress_frame, progress_label):
    """Oculta la barra de progreso."""
    progress_frame.pack_forget()
    progress_label.config(text="")

def read_first_n_cols(path, n, dtype=str):
    """Intenta leer las primeras n columnas; si falla (menos columnas), lee todo y corta."""
    try:
        df = pd.read_excel(path, usecols=list(range(n)), header=0, dtype=dtype)
    except Exception:
        df_full = pd.read_excel(path, header=0, dtype=dtype)
        if df_full.shape[1] < n:
            raise ValueError(f"El archivo {path} tiene menos de {n} columnas.")
        df = df_full.iloc[:, :n]
    return df

def normalize_series(s):
    """Normaliza una serie: rellena NaN, convierte a string, strip y lowercase."""
    return s.fillna("").astype(str).str.strip().str.lower()