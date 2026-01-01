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


def detectar_fallas_trackers(ventana, estado_label, progress_frame, progress_bar, progress_label):
    """Detecta fallas en archivos de Trackers."""
    archivos = filedialog.askopenfilenames(
        title="Seleccionar archivos Excel de Trackers",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )
    if not archivos:
        return

    def proceso():
        try:
            mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label)
            actualizar_estado(estado_label, ventana, "Procesando fallas Trackers...")
            
            UMBRAL_PEGADO = 12
            UMBRAL_OSC_BAJA = 60
            MIN_VACIOS = 6
            fallas_total = []
            total_archivos = len(archivos)

            for idx, archivo in enumerate(archivos):
                progreso = int((idx / total_archivos) * 100)
                actualizar_progreso(progress_bar, progress_label, ventana, progreso, 
                                  f"Procesando archivo {idx+1}/{total_archivos}")
                
                nombre_archivo = os.path.basename(archivo)
                pv_nombre = os.path.splitext(nombre_archivo)[0].split(' Tracker')[0]
                
                try:
                    df = pd.read_excel(archivo, index_col=0, na_values=["", " ", "NaN", None])
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo leer {nombre_archivo}: {e}")
                    continue

                df = df.map(lambda x: None if isinstance(x, str) and x.strip().replace('\xa0','') == '' else x)
                df.replace({r'^\s*$': pd.NA, '\xa0': pd.NA}, regex=True, inplace=True)
                df = df.apply(pd.to_numeric, errors='coerce')
                df.index = pd.to_datetime(df.index, errors='coerce')
                df = df[df.index.notna()]
                if df.empty:
                    continue

                df_dia = df.between_time("08:15", "19:30")
                if df_dia.empty:
                    continue

                columnas_validas = [col for col in df_dia.columns if str(col).strip() != ""]
                if not columnas_validas:
                    continue

                for tracker in columnas_validas:
                    col = df_dia[tracker]
                    tracker_limpio = re.sub(r"\[.*?\]", "", str(tracker))
                    tracker_limpio = re.sub(r"\s+", " ", tracker_limpio).strip()

                    if col.isna().sum() >= MIN_VACIOS or col.isna().all():
                        fallas_total.append([pv_nombre, tracker_limpio, "Falla de comunicación"])
                        continue

                    col_min = col.min(skipna=True)
                    col_max = col.max(skipna=True)
                    if pd.isna(col_min) or pd.isna(col_max):
                        continue
                    rango = abs(col_max - col_min)

                    if rango <= UMBRAL_PEGADO:
                        falla = "Tracker pegado"
                    elif rango < UMBRAL_OSC_BAJA:
                        falla = "Tracker oscilación baja"
                    else:
                        continue

                    fallas_total.append([pv_nombre, tracker_limpio, falla])

            actualizar_progreso(progress_bar, progress_label, ventana, 100, "Finalizando...")

            if not fallas_total:
                messagebox.showinfo("Resultado", "No se detectaron fallas en los archivos seleccionados.")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            df_final = pd.DataFrame(fallas_total, columns=["PV", "Tracker", "Falla detectada"])

            salida = filedialog.asksaveasfilename(
                title="Guardar reporte Trackers",
                defaultextension=".xlsx",
                filetypes=[("Excel files","*.xlsx")],
                initialfile=f"REPORTE_FALLAS_TRACKERS_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            )
            if not salida:
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            try:
                with pd.ExcelWriter(salida, engine="openpyxl") as writer:
                    df_final.to_excel(writer, sheet_name="Fallas Trackers", index=False)
                    autoajustar_columnas(writer.sheets["Fallas Trackers"])
                messagebox.showinfo("Éxito", f"Reporte generado: {salida}")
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


def comparar_trackers(ventana, estado_label, progress_frame, progress_bar, progress_label):
    """Compara archivos de trackers histórico vs nuevo."""
    historico = filedialog.askopenfilename(
        title="Seleccionar archivo histórico Trackers",
        filetypes=[("Excel", "*.xlsx *.xls")]
    )
    if not historico:
        return
    
    nuevo = filedialog.askopenfilename(
        title="Seleccionar archivo nuevo Trackers",
        filetypes=[("Excel", "*.xlsx *.xls")]
    )
    if not nuevo:
        return

    def proceso():
        try:
            mostrar_progreso(progress_frame, progress_bar, progress_label, estado_label)
            actualizar_estado(estado_label, ventana, "Comparando Trackers...")
            actualizar_progreso(progress_bar, progress_label, ventana, 20, "Leyendo archivos...")

            try:
                df_hist = pd.read_excel(historico)
                df_nuevo = pd.read_excel(nuevo)
            except Exception as e:
                messagebox.showerror("Error", f"Error leyendo archivos: {e}")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            actualizar_progreso(progress_bar, progress_label, ventana, 40, "Normalizando datos...")

            def limpiar_pv_tracker(x):
                if isinstance(x, str):
                    x = x.lower().strip()
                    x = re.sub(r'\s*tracker\s*dia\s*', '', x)
                    return x
                return str(x).lower().strip()

            df_hist['PV_clean'] = df_hist.iloc[:,0].apply(limpiar_pv_tracker)
            df_hist['Tracker_clean'] = df_hist.iloc[:,1].apply(limpiar_pv_tracker)
            df_nuevo['PV_clean'] = df_nuevo.iloc[:,0].apply(limpiar_pv_tracker)
            df_nuevo['Tracker_clean'] = df_nuevo.iloc[:,1].apply(limpiar_pv_tracker)

            actualizar_progreso(progress_bar, progress_label, ventana, 60, "Comparando datos...")

            merged = df_nuevo.merge(
                df_hist[['PV_clean','Tracker_clean']],
                on=['PV_clean','Tracker_clean'],
                how='left',
                indicator=True
            )

            nuevas = merged[merged['_merge'] == 'left_only'].copy()
            
            actualizar_progreso(progress_bar, progress_label, ventana, 80, "Generando reporte...")
            
            if nuevas.empty:
                messagebox.showinfo("Resultado", "No se encontraron nuevas fallas Trackers.")
                actualizar_estado(estado_label, ventana, "Listo")
                ocultar_progreso(progress_frame, progress_label)
                return

            columnas_originales = df_nuevo.columns.tolist()
            resultado = nuevas[columnas_originales]

            salida = filedialog.asksaveasfilename(
                title="Guardar nuevas fallas Trackers",
                defaultextension=".xlsx",
                filetypes=[("Excel files","*.xlsx")],
                initialfile=f"Nuevas_Fallas_Trackers_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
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

def detectar_trackers_arreglados(ventana, estado_label, progress_frame, progress_bar, progress_label):
        file1 = filedialog.askopenfilename(title="Seleccione Historico")
        file2 = filedialog.askopenfilename(title="Seleccione Reporte Fallas")

        df1 = pd.read_excel(file1, sheet_name=0).iloc[:, :3]
        df2 = pd.read_excel(file2, sheet_name=0).iloc[:, :3]

        actualizar_progreso(progress_bar, progress_label, ventana, 50, "analizando...")

        df3 = df1.merge(df2.drop_duplicates(),
                        how="left",
                        indicator=True)

        df3 = df3[df3["_merge"] == "left_only"].drop(columns="_merge")


        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")]
        )

        actualizar_progreso(progress_bar, progress_label, ventana, 100, "Guardando archivo...")
        df3.to_excel(save_path, index=False)

