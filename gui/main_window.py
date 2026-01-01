#!/usr/bin/env python3
import tkinter as tk
from tkinter import ttk
from PIL import Image, ImageTk
import os

def crear_ventana():
    ventana = tk.Tk()
    width= ventana.winfo_screenwidth() 
    height= ventana.winfo_screenheight()
    ventana.geometry("%dx%d" % (width, height -50))
    ventana.title("Analizador Solar - Trackers, DC BOX & Strings")
    # ventana.geometry("700x600")
    ventana.configure(bg="#0d1117")

    # Logo automático
    try:
        logo_path = "C:\\Users\\FabianAranda\\OneDrive - NovaSource Power Services\\Desktop\\FABIAN ARANDA\\assets\\ha.png"
        if logo_path:
            logo_img = Image.open(logo_path)
            logo_img = logo_img.resize((220, 60), Image.LANCZOS)
            logo_tk = ImageTk.PhotoImage(logo_img)
            logo_label = tk.Label(ventana, image=logo_tk, bg="#0d1117")
            logo_label.image = logo_tk  
            logo_label.pack(pady=8)
    except Exception:
        pass

    # Título
    tk.Label(ventana, text="ANALIZADOR DE FALLAS", fg="#b8e2f4", bg="#0d1117",
             font=("Consolas", 18, "bold")).pack(pady=8)

    # Frame principal para contenido
    contenido_frame = tk.Frame(ventana, bg="#0d1117")
    contenido_frame.pack(fill="both", expand=True, padx=10, pady=10)

    # Frame para barra de progreso
    progress_frame = tk.Frame(contenido_frame, bg="#0d1117")

    progress_label = tk.Label(progress_frame, text="", fg="#b8e2f4", bg="#0d1117",
                             font=("Consolas", 10))
    progress_label.pack()

    progress_bar = ttk.Progressbar(progress_frame, orient="horizontal", length=600, mode="determinate")
    progress_bar.pack(pady=5)

    # Estilo para la barra de progreso
    style = ttk.Style()
    style.theme_use('default')
    style.configure("TProgressbar",
                    thickness=20,
                    troughcolor='#0d1117',
                    background='#b8e2f4',
                    bordercolor='#b8e2f4',
                    lightcolor='#b8e2f4',
                    darkcolor='#b8e2f4')

    # Estado
    estado_label = tk.Label(contenido_frame, text="Listo", fg="#b8e2f4", bg="#0d1117",
                            font=("Consolas", 12, "bold"))
    estado_label.pack(pady=8)

    # Almacenar widgets en un diccionario
    widgets = {
        'ventana': ventana,
        'estado_label': estado_label,
        'progress_frame': progress_frame,
        'progress_bar': progress_bar,
        'progress_label': progress_label
    }

    # Funciones wrapper que importan bajo demanda
    def cmd_detectar_trackers():
        from modules.trackers.trackers import detectar_fallas_trackers
        detectar_fallas_trackers(**widgets)

    def cmd_comparar_trackers():
        from modules.trackers.trackers import comparar_trackers
        comparar_trackers(**widgets)
    
    def cmd_detectar_trackers_arreglados():
        from modules.trackers.trackers import detectar_trackers_arreglados
        detectar_trackers_arreglados(**widgets)

    def cmd_detectar_dcbox():
        from modules.combiner.combiner import detectar_fallas_dcbox
        detectar_fallas_dcbox(**widgets)

    def cmd_comparar_dcbox():
        from modules.combiner.combiner import comparar_dcbox
        comparar_dcbox( **widgets)

    def cmd_detectar_strings():
        from modules.string.string import detectar_fallas_strings
        detectar_fallas_strings(**widgets)

    def cmd_comparar_strings():
        from modules.string.string import comparar_strings
        comparar_strings(**widgets)

    # Funciones para hover effect
    def on_enter(e):
        e.widget['background'] = '#b8e2f4'
        e.widget['foreground'] = '#0d1117'
    
    def on_leave(e):
        e.widget['background'] = '#0d1117'
        e.widget['foreground'] = '#b8e2f4'

    # NOTEBOOK (Pestañas) - NO pegado al pie
    style.configure('Custom.TNotebook', background='#0d1117', borderwidth=0)
    style.configure('Custom.TNotebook.Tab', 
                    background='#0d1117', 
                    foreground='#b8e2f4',
                    padding=[20, 10],
                    font=('Consolas', 11, 'bold'))
    style.map('Custom.TNotebook.Tab',
              background=[('selected', '#b8e2f4')],
              foreground=[('selected', '#0d1117')])

    notebook = ttk.Notebook(contenido_frame, style='Custom.TNotebook')
    notebook.pack(fill="both", expand=True, padx=10, pady=20)

    # Frame para cada pestaña
    tab_trackers = tk.Frame(notebook, bg="#0d1117")
    tab_combiner = tk.Frame(notebook, bg="#0d1117")
    tab_strings = tk.Frame(notebook, bg="#0d1117")

    notebook.add(tab_trackers, text="TRACKERS")
    notebook.add(tab_combiner, text="COMBINER BOX")
    notebook.add(tab_strings, text="STRINGS")

    # --- Contenido TRACKERS ---
    ruta_var_trackers = tk.StringVar(value="C:/ruta/por/defecto/historial.txt")

    ruta_historial_trackers_frame = tk.Frame(tab_trackers, bg="#0d1117")
    ruta_historial_trackers_frame.pack(pady=5)

    tk.Label(
        ruta_historial_trackers_frame,
        text='Ruta del Historial de trackers:',
        fg="#b8e2f4",
        bg="#0d1117",
        font=("Consolas", 10, "bold")
    ).pack(pady=2)

    ruta_historial_trackers = ttk.Entry(
        ruta_historial_trackers_frame,
        width=30,
        textvariable=ruta_var_trackers
    )
    ruta_historial_trackers.pack(pady=1)
    # Separador visual
    ttk.Separator(tab_trackers, orient='horizontal').pack(fill='x', padx=20, pady=10)

    botones_trackers = [
        ("Detectar Fallas Trackers", cmd_detectar_trackers),
        ("Comparar Trackers", cmd_comparar_trackers),
        ("Detectar Trackers Arreglados", cmd_detectar_trackers_arreglados),
    ]

    for texto, cmd in botones_trackers:
        btn = tk.Button(tab_trackers, text=texto, command=cmd,
                        font=("Consolas", 13), bg="#0d1117", fg="#b8e2f4", 
                        width=34, relief="raised", bd=3)
        btn.pack(pady=6, padx=10)
        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)

    # --- Contenido DC BOX (COMBINER) ---
    # Inputs de umbral en DC BOX
    umbral_frame = tk.Frame(tab_combiner, bg="#0d1117")
    umbral_frame.pack(pady=15)

    tk.Label(umbral_frame, text='UMBRAL_OSC_BAJA:', fg="#b8e2f4", bg="#0d1117",
             font=("Consolas", 10, "bold")).pack(pady=2)
    
    name_entry = ttk.Entry(umbral_frame, width=30)
    name_entry.pack(pady=3)

    name_entry_UMBRAL_OSC_BAJA = ttk.Entry(umbral_frame, width=30)
    name_entry_UMBRAL_OSC_BAJA.pack(pady=3)

    # Separador visual
    ttk.Separator(tab_combiner, orient='horizontal').pack(fill='x', padx=20, pady=10)

    # Botones de DC BOX
    botones_combiner = [
        ("Detectar Fallas DC BOX", cmd_detectar_dcbox),
        ("Comparar DC BOX", cmd_comparar_dcbox),
    ]

    for texto, cmd in botones_combiner:
        btn = tk.Button(tab_combiner, text=texto, command=cmd,
                        font=("Consolas", 13), bg="#0d1117", fg="#b8e2f4", 
                        width=34, relief="raised", bd=3)
        btn.pack(pady=6, padx=10)
        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)

    # --- Contenido STRINGS ---

    umbral_frame_strings = tk.Frame(tab_strings, bg="#0d1117")
    umbral_frame_strings.pack(pady=15)

    tk.Label(umbral_frame_strings, text='UMBRAL_OSC_BAJA:', fg="#b8e2f4", bg="#0d1117",
             font=("Consolas", 10, "bold")).pack(pady=2)
    
    name_entry = ttk.Entry(umbral_frame_strings, width=30)
    name_entry.pack(pady=1)


    ruta_var = tk.StringVar(value="C:/ruta/por/defecto/historial.txt")

    ruta_historial_strings_frame = tk.Frame(tab_strings, bg="#0d1117")
    ruta_historial_strings_frame.pack(pady=10)

    tk.Label(
        ruta_historial_strings_frame,
        text='Ruta del Historial de strings:',
        fg="#b8e2f4",
        bg="#0d1117",
        font=("Consolas", 10, "bold")
    ).pack(pady=2)

    ruta_historial_strings = ttk.Entry(
        ruta_historial_strings_frame,
        width=30,
        textvariable=ruta_var
    )
    ruta_historial_strings.pack(pady=1)

    # Separador visual
    ttk.Separator(tab_strings, orient='horizontal').pack(fill='x', padx=20, pady=10)

    botones_strings = [
        ("Detectar Fallas Strings", cmd_detectar_strings),
        ("Comparar Strings", cmd_comparar_strings),
    ]

    for texto, cmd in botones_strings:
        btn = tk.Button(tab_strings, text=texto, command=cmd,
                        font=("Consolas", 13), bg="#0d1117", fg="#b8e2f4", 
                        width=34, relief="raised", bd=3)
        btn.pack(pady=6, padx=10)
        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)

    # Botón Salir (en la parte superior, fuera de las pestañas)
    btn_salir = tk.Button(contenido_frame, text="Salir", command=ventana.destroy,
                    font=("Consolas", 11), bg="#0d1117", fg="#ff4444", 
                    width=15, relief="raised", bd=2)
    btn_salir.pack(side="bottom", pady=15)

    return ventana