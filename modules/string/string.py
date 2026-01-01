#!/usr/bin/env python3
from tkinter import filedialog, messagebox
import os
import pandas as pd
import re
from datetime import datetime
import threading
from modules.utils import (
    mostrar_progreso,
    ocultar_progreso,
    actualizar_progreso,
    actualizar_estado,
    autoajustar_columnas,
    abrir_archivo
)

# =========================
# FUNCIONES STRINGS
# =========================

def limpiar_pv(nombre_archivo):
    # 109 Villa Cruz String Diario-xxxx.xlsx -> 109 Villa Cruz
    nombre = re.sub(r"String.*$", "", nombre_archivo, flags=re.IGNORECASE)
    nombre = re.sub(r"DC ?Box.*$", "", nombre, flags=re.IGNORECASE)
    return nombre.strip()

def limpiar_string(valor):
    if pd.isna(valor):
        return valor

    texto = str(valor)

    # Eliminar [corchetes]
    texto = re.sub(r"\[.*?\]", "", texto).strip()

    # STRING ---------------------------
    if "String" in texto:
        texto = texto.replace("String current (A)", "")
        texto = texto.replace("String", "")
        texto = texto.strip()

        # CB 2.09-09
        m = re.search(r"(CB\s*\d+\.\d+-\d+)", texto)
        if m:
            return m.group(1).strip()

        return texto.strip()

    # DC BOX ---------------------------
    if "DC Box" in texto or "DC box" in texto:
        texto = texto.replace("DC Box current (A)", "")
        texto = texto.replace("DC box current (A)", "")
        texto = texto.replace("DC Box", "")
        texto = texto.replace("DC box", "")
        texto = texto.strip()

        # 1-1-01 formato
        m = re.search(r"(\d+-\d+-\d+)", texto)
        if m:
            return m.group(1).strip()

        return texto.strip()

    return texto.strip()


def detectar_fallas_strings(ventana, estado_label, progress_frame, progress_bar, progress_label):
    """Detecta fallas en archivos de Strings."""
    archivos = filedialog.askopenfilenames(
        title="Seleccionar archivos Excel de Strings",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )

    if not archivos:
        return

    def proceso():
        try:
            mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label)
            actualizar_estado(estado_label, ventana, "Procesando fallas de Strings...")

            # Umbrales
            UMBRAL_SIN_GENERACION = 0.2
            MIN_CASILLAS_SIN_GENERACION = 12
            MIN_CASILLAS_INTERMITENTE = 7
            MAX_CASILLAS_INTERMITENTE = 12
            MIN_CASILLAS_COMUNICACION = 6

            UMBRAL_LIMITACION = 0.4
            UMBRAL_TIEMPO_LIMITACION = 0.5
            UMBRAL_BAJA_LIMITADA = 0.5
            UMBRAL_TIEMPO_BAJA_LIMITADA = 0.25

            fallas_total = []
            total_archivos = len(archivos)

            for idx, archivo in enumerate(archivos):
                progreso = int((idx / total_archivos) * 100)
                actualizar_progreso(progress_bar, progress_label, ventana, progreso, 
                                  f"Procesando archivo {idx+1}/{total_archivos}")

                nombre_archivo = os.path.basename(archivo)

                # =============================
                # LECTURA + LIMPIEZA RÁPIDA
                # =============================
                try:
                    df = pd.read_excel(archivo, index_col=0, na_values=["", " ", "NaN", None])
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo leer {nombre_archivo}: {e}")
                    continue

                df = df.apply(pd.to_numeric, errors="coerce")
                df.index = pd.to_datetime(df.index, errors="coerce")
                df = df[df.index.notna()]

                # Filtrar horas
                df = df.between_time("08:15", "19:30")
                if df.empty:
                    continue

                columnas = df.columns

                # ========================================
                # 1) DETECCIÓN DE LIMITACIÓN (vectorizada)
                # ========================================
                media_global = df.mean(axis=1, skipna=True)       # media por hora
                max_media = media_global.max()

                if pd.notna(max_media) and max_media > 0:
                    horas_bajas = (media_global < UMBRAL_LIMITACION * max_media).sum()
                    limitado = (horas_bajas / len(media_global)) > UMBRAL_TIEMPO_LIMITACION
                else:
                    limitado = False

                # ========================================
                # 2) VECTORIZACIÓN DE FALLAS POR STRING
                # ========================================

                # Conteo de NaN por columna
                n_nulos = df.isna().sum()

                # Conteo valores <= umbral sin generación
                n_sin = (df <= UMBRAL_SIN_GENERACION).sum()

                n_validos = df.notna().sum()

                # ------------- Falla de comunicación -------------
                mask_comunicacion = n_nulos >= MIN_CASILLAS_COMUNICACION

                # ------------- Sin generación -------------
                mask_sin_generacion = n_sin > MIN_CASILLAS_SIN_GENERACION

                # ------------- Generación intermitente -------------
                mask_intermitencia = (n_sin >= MIN_CASILLAS_INTERMITENTE) & (n_sin <= MAX_CASILLAS_INTERMITENTE)

                # ------------- Baja generación (sin limitación) -------------
                if not limitado:
                    # promedio por hora excluyendo ceros
                    promedio_hora = df.mask(df <= 0).mean(axis=1)

                    # matriz booleana de bajas: valor < 30% del promedio
                    bajas_matrix = df.lt(0.3 * promedio_hora, axis=0)

                    # conteo bajas por string
                    n_bajas = bajas_matrix.sum()

                    mask_baja_generacion = n_bajas >= 10

                else:
                    # ------------- Baja generación (con limitación) -------------
                    bajas_lim = df.lt(UMBRAL_BAJA_LIMITADA * media_global, axis=0)
                    propor_bajas = bajas_lim.sum() / n_validos.replace(0, 1)

                    mask_baja_generacion = propor_bajas >= UMBRAL_TIEMPO_BAJA_LIMITADA

                # ========================================
                # 3) CONSTRUIR REPORTE (rápido)
                # ========================================
                for col in columnas:
                    fallas = []

                    if mask_comunicacion[col]:
                        fallas.append("Falla de comunicación")
                    if mask_sin_generacion[col]:
                        fallas.append("Sin generación")
                    if mask_intermitencia[col]:
                        fallas.append("Generación intermitente")
                    if mask_baja_generacion[col]:
                        fallas.append("Baja generación" if not limitado else "Baja generación (en limitación)")

                    if fallas:
                        fallas_total.append([
                            limpiar_pv(nombre_archivo),
                            limpiar_string(col),
                            " | ".join(fallas),
                            "Sí" if limitado else "No"
                        ])

            # ========================================
            # 4) EXPORTAR
            # ========================================
            actualizar_progreso(progress_bar, progress_label, ventana, 100, "Finalizando...")

            df_fallas = pd.DataFrame(
                fallas_total,
                columns=["PV", "String", "Fallas Detectadas", "Limitación"]
            )

            salida = filedialog.asksaveasfilename(
                title="Guardar Reporte Strings",
                defaultextension=".xlsx",
                filetypes=[("Archivos Excel", "*.xlsx")],
                initialfile=f"REPORTE_FALLAS_STRINGS_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )

            if not salida:
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            with pd.ExcelWriter(salida, engine="openpyxl") as writer:
                df_fallas.to_excel(writer, sheet_name="Fallas Strings", index=False)
                autoajustar_columnas(writer.sheets["Fallas Strings"])

            messagebox.showinfo("Éxito", f"Reporte generado:\n{salida}")
            abrir_archivo(salida)

            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)

        except Exception as e:
            messagebox.showerror("Error", f"Error inesperado: {e}")
            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)

    threading.Thread(target=proceso, daemon=True).start()


def comparar_strings(ventana, estado_label, progress_frame, progress_bar, progress_label):
    """Compara archivos de strings histórico vs actual."""
    archivo_semana = filedialog.askopenfilename(
        title="Seleccionar REPORTE DE FALLAS DIARIAS (Strings)",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )
    if not archivo_semana:
        return

    archivo_hist = filedialog.askopenfilename(
        title="Seleccionar archivo Histórico de Strings",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )
    if not archivo_hist:
        return

    def proceso():
        try:
            mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label)
            actualizar_estado(estado_label, ventana, "Comparando Strings...")
            actualizar_progreso(progress_bar, progress_label, ventana, 20, "Leyendo archivos...")

            try:
                df_actual = pd.read_excel(archivo_semana, dtype=str)
                df_hist = pd.read_excel(archivo_hist, dtype=str)
            except Exception as e:
                messagebox.showerror("Error", f"Error cargando archivos:\n{e}")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            actualizar_progreso(progress_bar, progress_label, ventana, 40, "Normalizando datos...")

            # Normalizar nombres columnas (quitar espacios extra)
            df_actual.columns = df_actual.columns.astype(str).str.strip()
            df_hist.columns = df_hist.columns.astype(str).str.strip()

            # Intentar detectar columna PV y columna String
            # PV: primera columna por defecto
            pv_col_actual = df_actual.columns[0]
            pv_col_hist = df_hist.columns[0]

            # String: buscar columna que contenga 'string' en el nombre, si no existe usar la segunda columna si hay
            def find_string_col(df):
                cols = list(df.columns)
                for c in cols:
                    if "string" in str(c).lower():
                        return c
                # fallback: si hay al menos 2 columnas, usar la segunda
                return cols[1] if len(cols) > 1 else None

            string_col_actual = find_string_col(df_actual)
            string_col_hist = find_string_col(df_hist)

            if string_col_actual is None or string_col_hist is None:
                messagebox.showerror("Error", "No se encontró una columna 'String' en uno de los archivos (o no hay columna 2).")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            # Funciones de normalización robustas
            def normalize_text(x):
                if pd.isna(x):
                    return ""
                s = str(x)
                s = re.sub(r"\[.*?\]", "", s)                 # quitar corchetes
                s = s.lower().strip()
                s = re.sub(r"\s*tracker\s*dia\s*", " ", s)   # quitar 'tracker dia'
                s = re.sub(r"[_]+", " ", s)
                # eliminar caracteres no alfanuméricos salvo guiones y espacios (mantiene códigos tipo 1-1-01)
                s = re.sub(r"[^0-9a-záéíóúüñ\- ]+", " ", s)
                s = re.sub(r"\s+", " ", s).strip()
                return s

            # Para strings, aplicamos primero tu limpieza específica y luego normalizamos
            def normalize_string_field(val):
                if pd.isna(val):
                    return ""
                cleaned = limpiar_string(val)  # usa tu función existente para extraer CB o N-N-N
                return normalize_text(cleaned)

            # Para PV usamos limpiar_pv si el valor parece venir de un filename (contiene 'string' o 'dc box'), 
            # sino aplicamos normalize_text directamente.
            def normalize_pv_field(val):
                if pd.isna(val):
                    return ""
                s = str(val).strip()
                # si parece un nombre de archivo (contiene 'string' o 'dc box' o '.xlsx'), usar limpiar_pv
                if re.search(r"(string|dc\s?box|\.xlsx|\.xls)", s, re.IGNORECASE):
                    return normalize_text(limpiar_pv(s))
                return normalize_text(s)

            # Crear columnas normalizadas en ambos dataframes
            df_actual["_pv_norm"] = df_actual[pv_col_actual].apply(normalize_pv_field)
            df_actual["_string_norm"] = df_actual[string_col_actual].apply(normalize_string_field)

            df_hist["_pv_norm"] = df_hist[pv_col_hist].apply(normalize_pv_field)
            df_hist["_string_norm"] = df_hist[string_col_hist].apply(normalize_string_field)

            actualizar_progreso(progress_bar, progress_label, ventana, 60, "Comparando datos...")

            # Construir set de claves históricas (PV, STRING)
            historicos_keys = set(
                df_hist[["_pv_norm", "_string_norm"]]
                .dropna(how="all")
                .apply(lambda r: (r["_pv_norm"], r["_string_norm"]), axis=1)
                .tolist()
            )

            # Construir todas las claves actuales y detectar las NO existentes en histórico
            df_actual["_key_tuple"] = df_actual[["_pv_norm", "_string_norm"]].apply(
                lambda r: (r["_pv_norm"], r["_string_norm"]), axis=1
            )

            mask_nuevos = ~df_actual["_key_tuple"].isin(historicos_keys)
            df_nuevos = df_actual[mask_nuevos].copy()

            actualizar_progreso(progress_bar, progress_label, ventana, 80, "Generando reporte...")

            # Si no hay nuevos, informar
            if df_nuevos.empty:
                messagebox.showinfo("Resultado", "No hay strings nuevos.")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            # Limpiar columnas auxiliares y devolver columnas originales en el resultado
            cols_originales = [c for c in df_actual.columns if not c.startswith("_")]
            resultado = df_nuevos[cols_originales].copy()

            salida = filedialog.asksaveasfilename(
                title="Guardar Strings Nuevos",
                defaultextension=".xlsx",
                filetypes=[("Archivos Excel", "*.xlsx")],
                initialfile=f"Nuevas_Fallas_Strings_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )

            if not salida:
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            try:
                with pd.ExcelWriter(salida, engine="openpyxl") as writer:
                    resultado.to_excel(writer, sheet_name="Strings Nuevos", index=False)
                    autoajustar_columnas(writer.sheets["Strings Nuevos"])
                actualizar_progreso(progress_bar, progress_label, ventana, 100, "Completado")
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo guardar el archivo:\n{e}")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            messagebox.showinfo("Éxito", f"Archivo generado:\n{salida}\nFilas guardadas: {resultado.shape[0]}")
            abrir_archivo(salida)
            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)
            
        except Exception as e:
            messagebox.showerror("Error", f"Error inesperado: {e}")
            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)

    threading.Thread(target=proceso, daemon=True).start()