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
    read_first_n_cols,
    normalize_series,
    abrir_archivo
)
from config.umbrales import (
    UMBRAL_LIMITACION,
    UMBRAL_TIEMPO_LIMITACION,
    UMBRAL_BAJA_LIMITADA,
    UMBRAL_TIEMPO_BAJA_LIMITADA
)


def detectar_fallas_dcbox(ventana, estado_label, progress_frame, progress_bar, progress_label):
    """Detecta fallas en archivos de DC BOX."""
    archivos = filedialog.askopenfilenames(
        title="Seleccionar archivos Excel de DC BOX",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )
    if not archivos:
        return

    def proceso():
        try:
            mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label)
            actualizar_estado(estado_label, ventana, "Procesando fallas DC BOX...")

            fallas_total = []
            limitaciones_globales = []
            apertura_planta = []
            total_archivos = len(archivos)

            for idx, archivo in enumerate(archivos):
                progreso = int((idx / total_archivos) * 100)
                actualizar_progreso(progress_bar, progress_label, ventana, progreso, 
                                  f"Procesando archivo {idx+1}/{total_archivos}")
                
                nombre_archivo = os.path.basename(archivo)
                try:
                    df = pd.read_excel(archivo, index_col=0, na_values=["", " ", "NaN", None])
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo leer {nombre_archivo}: {e}")
                    continue

                # Limpieza de datos
                df = df.map(lambda x: None if isinstance(x, str) and x.strip().replace('\xa0', '') == '' else x)
                df.replace({r'^\s*$': pd.NA, '\xa0': pd.NA}, regex=True, inplace=True)
                df = df.apply(pd.to_numeric, errors='coerce')

                df.index = pd.to_datetime(df.index, errors='coerce')
                df = df[df.index.notna()]

                df_dia = df.between_time("08:15", "19:30")
                if df_dia.empty:
                    continue

                columnas_validas = [col for col in df_dia.columns if str(col).strip() != ""]
                if len(columnas_validas) == 0:
                    continue

                # Apertura de planta
                filas_vacias = df_dia[columnas_validas].isna().all(axis=1)
                if filas_vacias.any():
                    apertura_planta.append([nombre_archivo, filas_vacias.sum()])

                # Limitación global
                media_global = df_dia[columnas_validas].mean(axis=1, skipna=True)
                max_media = media_global.max()

                limitado = False
                if pd.notna(max_media) and max_media > 0:
                    horas_bajas = (media_global < UMBRAL_LIMITACION * max_media).sum()
                    if (horas_bajas / len(media_global)) > UMBRAL_TIEMPO_LIMITACION:
                        limitado = True
                        limitaciones_globales.append(nombre_archivo)

                # Evaluar fallas por DCBox
                for dcbox in columnas_validas:
                    if not dcbox or str(dcbox).strip() == "":
                        continue

                    col = df_dia[dcbox]
                    fallas = []
                    valid_hours_count = col.notna().sum()

                    if col.isna().sum() >= 6 or col.isna().all():
                        fallas.append("Falla de comunicación")

                    ceros = (col == 0).sum()
                    if ceros > 12:
                        fallas.append("Sin generación")
                    elif 7 <= ceros <= 12:
                        fallas.append("Generación intermitente")

                    if not limitado:
                        bajas = sum(
                            valor < 0.3 * df_dia.loc[hora][df_dia.loc[hora] != 0].mean()
                            for hora, valor in col.items() if not pd.isna(valor) and valor != 0
                        )
                        if bajas >= 10:
                            fallas.append("Baja generación")
                    else:
                        mask_for_limit = media_global.notna()
                        if mask_for_limit.any():
                            bajas_limitadas = int((col[mask_for_limit] < (UMBRAL_BAJA_LIMITADA * media_global[mask_for_limit])).sum())
                            propor_bajas_limit = bajas_limitadas / valid_hours_count if valid_hours_count > 0 else 0
                            if propor_bajas_limit >= UMBRAL_TIEMPO_BAJA_LIMITADA:
                                fallas.append("Baja generación (en limitación)")

                    # Extraer PV del nombre del DCBox
                    pv_extraido = extraer_pv(dcbox)
                    dcbox_limpio = extraer_codigo_dcbox(dcbox)

                    if fallas:
                        fallas_total.append([pv_extraido, dcbox_limpio, ", ".join(sorted(set(fallas))), "Sí" if limitado else "No"])

            actualizar_progreso(progress_bar, progress_label, ventana, 100, "Finalizando...")
       
            # Crear DataFrames
            fallas_df = pd.DataFrame(fallas_total, columns=["PV", "DC BOX", "Fallas Detectadas", "Parque Limitado"]) \
                if fallas_total else pd.DataFrame(columns=["PV", "DC BOX", "Fallas Detectadas", "Parque Limitado"])

            limitaciones_df = pd.DataFrame(limitaciones_globales, columns=["Archivos con limitación detectada"]) \
                if limitaciones_globales else pd.DataFrame(columns=["Archivos con limitación detectada"])

            apertura_df = pd.DataFrame(apertura_planta, columns=["Archivo", "Filas completamente vacías"]) \
                if apertura_planta else pd.DataFrame(columns=["Archivo", "Filas completamente vacías"])

            # Guardar archivo
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            salida = filedialog.asksaveasfilename(
                title="Guardar reporte DC BOX",
                defaultextension=".xlsx",
                filetypes=[("Excel files","*.xlsx")],
                initialfile=f"REPORTE_FALLAS_DCBOX_{timestamp}.xlsx"
            )
            if not salida:
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            try:
                with pd.ExcelWriter(salida, engine="openpyxl") as writer:
                    fallas_df.to_excel(writer, sheet_name="Fallas", index=False)
                    limitaciones_df.to_excel(writer, sheet_name="Limitaciones", index=False)
                    apertura_df.to_excel(writer, sheet_name="Apertura", index=False)

                    for sheet_name in ["Fallas", "Limitaciones", "Apertura"]:
                        autoajustar_columnas(writer.sheets[sheet_name])

                messagebox.showinfo("Éxito", f"Reporte DC BOX generado: {salida}")
                abrir_archivo(os.path.abspath(salida))
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo guardar el archivo Excel: {e}")

            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)
        except Exception as e:
            messagebox.showerror("Error", f"Error inesperado: {e}")
            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)

    threading.Thread(target=proceso, daemon=True).start()


def extraer_pv(dcbox):
    """Extrae el nombre del PV desde el nombre del DCBox."""
    if isinstance(dcbox, str):
        match = re.search(r'\[([^\[\]]+)\]', dcbox)
        return match.group(1) if match else None
    return None


def extraer_codigo_dcbox(texto):
    """Extrae el código del DCBox limpiando el texto."""
    if isinstance(texto, str):
        match = re.search(r'DC Box\s+(.+?)\s+DC Box (?:output )?current \(A\)', texto, re.IGNORECASE)
        return match.group(1).strip() if match else texto
    return texto


def comparar_dcbox(url, ventana, estado_label, progress_frame, progress_bar, progress_label):
    """Compara archivos históricos vs nuevos de DC BOX."""
    historico = url
    
    if not historico:
        historico = filedialog.askopenfilename(title="Seleccionar archivo histórico DC BOX",
                                           filetypes=[("Excel", "*.xlsx *.xls")])
    if not historico:
        return
    nuevo = filedialog.askopenfilename(title="Seleccionar archivo nuevo DC BOX",
                                       filetypes=[("Excel", "*.xlsx *.xls")])
    if not nuevo:
        return

    def proceso():
        try:
            mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label)
            actualizar_estado(estado_label, ventana, "Comparando DC BOX...")
            actualizar_progreso(progress_bar, progress_label, ventana, 20, "Leyendo archivos...")

            try:
                # Leer primeras 2 columnas del histórico y primeras 3 del nuevo
                historico_df = read_first_n_cols(historico, 2, dtype=str)
                nuevo_df = read_first_n_cols(nuevo, 3, dtype=str)
            except Exception as e:
                messagebox.showerror("Error", f"Error leyendo archivos: {e}")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            actualizar_progreso(progress_bar, progress_label, ventana, 40, "Normalizando datos...")

            # Normalizar nombres de columnas
            historico_df.columns = ["PV", "DC BOX"]
            nuevo_df.columns = ["PV", "DC BOX", "Falla"]

            # Crear columnas normalizadas para comparación
            historico_df["PV_norm"] = normalize_series(historico_df["PV"])
            historico_df["DC_norm"] = normalize_series(historico_df["DC BOX"])

            nuevo_df["PV_norm"] = normalize_series(nuevo_df["PV"])
            nuevo_df["DC_norm"] = normalize_series(nuevo_df["DC BOX"])

            actualizar_progreso(progress_bar, progress_label, ventana, 60, "Comparando datos...")

            # Merge para detectar nuevas entradas (left_only)
            merged = nuevo_df.merge(
                historico_df[["PV_norm", "DC_norm"]].drop_duplicates(),
                on=["PV_norm", "DC_norm"],
                how="left",
                indicator=True
            )

            nuevas = merged[merged["_merge"] == "left_only"].drop(columns=["_merge"])

            actualizar_progreso(progress_bar, progress_label, ventana, 70, "Generando reporte...")

            if nuevas.empty:
                messagebox.showinfo("Resultado", "No se encontraron nuevas fallas DC BOX.")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            # Recuperar formato original del archivo nuevo
            try:
                nuevo_original = pd.read_excel(nuevo, header=0, dtype=str)
                if nuevo_original.shape[1] < 2:
                    messagebox.showerror("Error", "El archivo nuevo no tiene al menos 2 columnas.")
                    actualizar_estado(estado_label, ventana, "Listo")
                    ocultar_progreso(progress_frame, progress_label)
                    return

                pv_col = nuevo_original.columns[0]
                dc_col = nuevo_original.columns[1]
                nuevo_original["_PV_norm"] = normalize_series(nuevo_original[pv_col])
                nuevo_original["_DC_norm"] = normalize_series(nuevo_original[dc_col])

                # Construir set de claves nuevas
                claves_nuevas = set(zip(nuevas["PV_norm"], nuevas["DC_norm"]))

                # Filtrar el original
                mask = nuevo_original[["_PV_norm", "_DC_norm"]].apply(tuple, axis=1).isin(claves_nuevas)
                resultado = nuevo_original[mask].copy()

                # Limpiar columnas auxiliares
                resultado.drop(columns=["_PV_norm", "_DC_norm"], inplace=True)

            except Exception as e:
                messagebox.showerror("Error", f"Error procesando archivo original: {e}")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            actualizar_progreso(progress_bar, progress_label, ventana, 90, "Guardando archivo...")

            salida = filedialog.asksaveasfilename(
                title="Guardar nuevas fallas DC BOX",
                defaultextension=".xlsx",
                filetypes=[("Excel files","*.xlsx")],
                initialfile=f"Nuevas_Fallas_DCBox_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )
            if not salida:
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            try:
                with pd.ExcelWriter(salida, engine="openpyxl") as writer:
                    resultado.to_excel(writer, sheet_name="Nuevas Fallas", index=False)
                    autoajustar_columnas(writer.sheets["Nuevas Fallas"])
                actualizar_progreso(progress_bar, progress_label, ventana, 100, "Completado")
                messagebox.showinfo("Éxito", f"Archivo guardado: {salida}\nFilas guardadas: {resultado.shape[0]}")
                abrir_archivo(os.path.abspath(salida))
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo guardar el archivo: {e}")

            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)
        except Exception as e:
            messagebox.showerror("Error", f"Error inesperado: {e}")
            actualizar_estado(estado_label, ventana, "Listo")
            ocultar_progreso(progress_frame, progress_label)

    threading.Thread(target=proceso, daemon=True).start()