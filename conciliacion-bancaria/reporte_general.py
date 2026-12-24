"""
Sistema de Conciliación Bancaria con GUI (Tkinter)
--------------------------------------------------
Archivo: reporte_general.py

Propósito:
    - Ingerir archivos de cabeceras/movimientos (Multicash y otros)
    - Consolidar en un Excel Multicash_YYYYMMDD.xlsx
    - Comparar con Contable y Fiduciario (+ opcional Referencia)
    - Clasificar cuentas (en ambos/solo uno), detectar diferencias
    - Generar 5 reportes Excel y mostrar resultados en la GUI

Autor original: WSMC
Documentación y comentarios: 2025-11-07
Python: 3.9+
SO recomendado: Windows 10/11
"""

import os
import gzip
import json
import pandas as pd
from io import StringIO
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import hashlib
from tkcalendar import DateEntry
from collections import defaultdict
from PIL import Image, ImageTk
import traceback
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import sys
import ctypes


# =============================
# Ocultar consola en Windows
# =============================
def hide_console():
    """
    Oculta la ventana de consola en Windows para dar apariencia de aplicación de escritorio.
    - No hace nada en otros SO.
    - Cualquier excepción se ignora para no interrumpir la GUI.
    """
    if sys.platform == "win32":
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except:
            pass


CARPETA_RECURSOS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "recursos")

with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json"), encoding="utf-8") as _f:
    CFG = json.load(_f)

# Banco cuyas cuentas llegan con un prefijo que se debe recortar
BANCO_CON_PREFIJO = CFG["banco_con_prefijo"]


class BankingSystem:
    """
    Clase principal de la aplicación.
    - Crea y controla la GUI (Tkinter)
    - Orquesta el flujo: lectura → comparación → reportes → exportación
    - Mantiene en memoria los resultados (self.results)
    """

    def __init__(self, root):
        # ---------- Config de ventana ----------
        self.root = root
        self.root.title("Sistema de Conciliación Bancaria")
        self.root.geometry("1100x750")
        self.root.state('zoomed')          # Maximiza la ventana al abrir
        self.root.resizable(True, True)    # Permite redimensionar

        # ---------- Contenedor de resultados en memoria ----------
        # Se actualiza tras process_files()
        self.results = {
            'multicash_file': None,   # Ruta del Excel Multicash generado
            'mov_finan': None,        # DF con cuentas con movimiento (Contable)
            'mov_multi': None,        # DF con cuentas con movimiento (Multicash)
            'sin_mov': None,          # DF conciliadas (dif=0), con/sin movimiento
            'resumen': None,          # Dict con totales/estadísticas clave
            'detalle': None,          # [DF en ambos, DF solo inventario, DF solo multicash]
            'diferencias': None,      # DF de cuentas con diferencia
            'report_files': []        # Rutas de los 5 reportes generados
        }

        # ---------- Recursos gráficos ----------
        self.load_images()          # Intenta cargar imágenes; tolera fallas
        self.configure_styles()     # Estilos ttk (tema clam + paleta)

        # ---------- Construcción de GUI ----------
        self.create_main_frame()    # Marco base (fondo)
        self.create_header()        # Encabezado con logo/títulos/fecha
        self.create_navigation_panel()  # Menú lateral con botones
        self.create_content_area()      # Área dinámica (muestra show_processing por defecto)

    # ------------- Carga de imágenes -------------
    def load_images(self):
        """Carga imágenes (fondo, logo, íconos) y las ajusta de tamaño. Si falla, continúa sin imágenes."""
        try:
            # Imágenes opcionales en la carpeta "recursos"
            self.background_image = self.load_and_resize_image(
                os.path.join(CARPETA_RECURSOS, "Background.png"),
                (1100, 750)
            )
            self.logo_image = self.load_and_resize_image(
                os.path.join(CARPETA_RECURSOS, "Icono2.png"),
                (180, 50)
            )

            # Íconos para el menú lateral
            self.button_images = {
                'process': self.load_and_resize_image(
                    os.path.join(CARPETA_RECURSOS, "Process.jfif"), (32, 32)),
                'reports': self.load_and_resize_image(
                    os.path.join(CARPETA_RECURSOS, "Reports.jfif"), (32, 32)),
                'compare': self.load_and_resize_image(
                    os.path.join(CARPETA_RECURSOS, "Compare.jfif"), (32, 32)),
                'export': self.load_and_resize_image(
                    os.path.join(CARPETA_RECURSOS, "Export.jfif"), (32, 32))
            }
        except Exception as e:
            # Falla tolerada: la app puede funcionar sin imágenes
            print(f"Error cargando imágenes: {e}")
            self.background_image = None
            self.logo_image = None
            self.button_images = {}

    def load_and_resize_image(self, path, size):
        """
        Abre una imagen desde 'path' y devuelve un PhotoImage redimensionado a 'size' (ancho, alto).
        Si la ruta no existe, retorna None.
        """
        if os.path.exists(path):
            img = Image.open(path)
            img = img.resize(size, Image.LANCZOS)
            return ImageTk.PhotoImage(img)
        return None

    # ------------- Estilos visuales -------------
    def configure_styles(self):
        """Define tema y estilos ttk reutilizados en toda la GUI."""
        style = ttk.Style()
        style.theme_use('clam')

        # Colores base de Frames
        style.configure('.', background='#f5f7fa')
        style.configure('Header.TFrame', background='#2c3e50')
        style.configure('Nav.TFrame', background='#34495e')
        style.configure('Content.TFrame', background='#ffffff')

        # Botones menú lateral
        style.configure('Nav.TButton',
                        background='#3498db',
                        foreground='white',
                        font=('Arial', 10, 'bold'),
                        padding=10)
        style.map('Nav.TButton', background=[('active', '#2980b9')])

        # Botones de acción principal (verde)
        style.configure('Accent.TButton',
                        background='#27ae60',
                        foreground='white',
                        font=('Arial', 10, 'bold'),
                        padding=10)
        style.map('Accent.TButton', background=[('active', '#2ecc71')])

        # Estilos de etiquetas
        style.configure('Header.TLabel',
                        font=('Arial', 16, 'bold'),
                        foreground='#2c3e50',
                        background='#ffffff')
        style.configure('Subheader.TLabel',
                        font=('Arial', 12),
                        foreground='#7f8c8d',
                        background='#ffffff')

    # ------------- Marcos base (fondo) -------------
    def create_main_frame(self):
        """Crea el marco principal (padre de header, panel lateral, contenido) y aplica fondo si existe."""
        self.main_frame = ttk.Frame(self.root)
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # Si hay imagen de fondo, se pinta ocupando todo el frame
        if self.background_image:
            self.bg_label = tk.Label(self.main_frame, image=self.background_image)
            self.bg_label.place(x=0, y=0, relwidth=1, relheight=1)

    # ------------- Encabezado superior -------------
    def create_header(self):
        """Construye el header con logo, títulos y metadatos."""
        header_frame = ttk.Frame(self.main_frame, style='Header.TFrame')
        header_frame.pack(fill=tk.X, padx=10, pady=10)

        # Logo (si existe)
        if self.logo_image:
            logo_label = tk.Label(header_frame, image=self.logo_image, bg='#2c3e50')
            logo_label.pack(side=tk.LEFT, padx=20)

        # Títulos
        title_frame = ttk.Frame(header_frame, style='Header.TFrame')
        title_frame.pack(side=tk.LEFT, expand=True)

        ttk.Label(title_frame,
                  text=CFG["nombre_entidad"],
                  style='Header.TLabel',
                  background='#2c3e50',
                  foreground='white').pack(pady=5)

        ttk.Label(title_frame,
                  text="Sistema De Conciliación Bancario",
                  style='Subheader.TLabel',
                  background='#2c3e50',
                  foreground='#bdc3c7').pack()

        # Panel derecho (autor y fecha)
        user_frame = ttk.Frame(header_frame, style='Header.TFrame')
        user_frame.pack(side=tk.RIGHT, padx=20)

        ttk.Label(user_frame,
                  text="Create by: WSMC",
                  style='Subheader.TLabel',
                  background='#2c3e50',
                  foreground='white').pack(side=tk.TOP)

        ttk.Label(user_frame,
                  text="Último acceso: " + datetime.now().strftime("%d/%m/%Y"),
                  style='Subheader.TLabel',
                  background='#2c3e50',
                  foreground='#bdc3c7').pack(side=tk.TOP)

    # ------------- Menú lateral (navegación) -------------
    def create_navigation_panel(self):
        """Crea el panel lateral con botones que cambian la vista principal."""
        nav_frame = ttk.Frame(self.main_frame, width=220, style='Nav.TFrame')
        nav_frame.pack(side=tk.LEFT, fill=tk.Y, padx=10, pady=10)

        # Definición de botones: (texto, clave_imagen, función)
        buttons = [
            ("Procesar Archivos", 'process', self.show_processing),
            ("Comparar Datos", 'compare', self.show_comparison),
            ("Generar Reportes", 'reports', self.show_reports),
            ("Exportar Conjunto de Resultados", 'export', self.export_results)
        ]

        # Render dinámico de cada botón (con ícono si existe)
        for text, img_key, command in buttons:
            btn_frame = ttk.Frame(nav_frame, style='Nav.TFrame')
            btn_frame.pack(fill=tk.X, pady=5)

            if img_key in self.button_images:
                icon_label = tk.Label(btn_frame,
                                      image=self.button_images[img_key],
                                      bg='#34495e')
                icon_label.pack(side=tk.LEFT, padx=10)

            btn = ttk.Button(btn_frame,
                             text=text,
                             command=command,
                             style='Nav.TButton')
            btn.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # ------------- Área de contenido dinámico -------------
    def create_content_area(self):
        """
        Crea el contenedor donde se insertan las vistas (procesamiento, comparación, reportes).
        Al iniciar, muestra la vista de procesamiento.
        """
        self.content_frame = ttk.Frame(self.main_frame, style='Content.TFrame')
        self.content_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Vista inicial por defecto
        self.show_processing()

    def clear_content(self):
        """Elimina todos los widgets de la vista actual antes de pintar otra."""
        for widget in self.content_frame.winfo_children():
            widget.destroy()

    # ------------- Vista: procesamiento de archivos -------------
    def show_processing(self):
        """Construye el formulario para seleccionar carpetas/archivos/fechas y lanzar el proceso."""
        self.clear_content()

        # Título de la vista
        title_frame = ttk.Frame(self.content_frame, style='Content.TFrame')
        title_frame.pack(fill=tk.X, pady=(10, 20))

        ttk.Label(title_frame,
                  text="PROCESAMIENTO DE ARCHIVOS BANCARIOS",
                  style='Header.TLabel').pack(side=tk.LEFT)

        # Formulario con campos
        form_frame = ttk.Frame(self.content_frame, style='Content.TFrame')
        form_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # Definición de filas: (etiqueta, atributo_entry, función_selector)
        fields = [
            ("Directorios con archivos Cabecero Multicash:", "entry_directorios", self.select_directory),
            ("Carpeta de salida:", "entry_output", self.select_output_folder),
            ("Archivo Contable:", "entry_contable", self.select_contable),
            ("Archivo Fiduciario:", "entry_fiduciario", self.select_fiduciario),
            ("Archivo de referencia:", "entry_reference", self.select_reference)
        ]

        # Render dinámico por fila
        for i, (label_text, attr_name, cmd) in enumerate(fields):
            frame = ttk.Frame(form_frame, style='Content.TFrame')
            frame.grid(row=i, column=0, sticky='ew', pady=8)

            ttk.Label(frame,
                      text=label_text,
                      width=20,
                      style='Subheader.TLabel').pack(side=tk.LEFT)

            # Entrada de texto donde se mostrará la ruta elegida
            entry = ttk.Entry(frame, width=50, font=('Arial', 10))
            entry.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)
            setattr(self, attr_name, entry)  # Crea self.entry_XXX

            # Botón que abre el diálogo correspondiente
            ttk.Button(frame,
                       text="Seleccionar",
                       command=cmd,
                       style='Accent.TButton').pack(side=tk.LEFT)

        # Bloque de fechas (opcional)
        date_frame = ttk.Frame(form_frame, style='Content.TFrame')
        date_frame.grid(row=len(fields), column=0, sticky='ew', pady=15)

        self.usar_fechas = tk.BooleanVar(value=False)
        ttk.Checkbutton(date_frame,
                        text="Filtrar por fecha:",
                        variable=self.usar_fechas).pack(side=tk.LEFT)

        # Calendario fecha inicial
        self.start_date = DateEntry(date_frame,
                                    width=12,
                                    background='darkblue',
                                    foreground='white',
                                    borderwidth=2,
                                    date_pattern='dd/mm/yyyy',
                                    font=('Arial', 10))
        self.start_date.pack(side=tk.LEFT, padx=5)

        ttk.Label(date_frame,
                  text="a",
                  style='Subheader.TLabel').pack(side=tk.LEFT)

        # Calendario fecha final
        self.end_date = DateEntry(date_frame,
                                  width=12,
                                  background='darkblue',
                                  foreground='white',
                                  borderwidth=2,
                                  date_pattern='dd/mm/yyyy',
                                  font=('Arial', 10))
        self.end_date.pack(side=tk.LEFT, padx=5)

        # Botón principal para iniciar el flujo E2E
        btn_frame = ttk.Frame(form_frame, style='Content.TFrame')
        btn_frame.grid(row=len(fields) + 1, column=0, pady=20)

        ttk.Button(btn_frame,
                   text="INICIAR PROCESAMIENTO",
                   command=self.process_files,
                   style='Accent.TButton').pack(pady=10)

    # ------------- Vista: generación de reportes -------------
    def show_reports(self):
        """Muestra botones para abrir cada uno de los 5 reportes generados y/o la carpeta."""
        self.clear_content()

        title_frame = ttk.Frame(self.content_frame, style='Content.TFrame')
        title_frame.pack(fill=tk.X, pady=(10, 20))

        ttk.Label(title_frame,
                  text="GENERACIÓN DE REPORTES",
                  style='Header.TLabel').pack(side=tk.LEFT)

        # Validación: se requieren resultados previos
        if not self.results.get('report_files'):
            ttk.Label(self.content_frame,
                      text="No hay datos procesados. Realice primero un procesamiento.",
                      style='Subheader.TLabel').pack(expand=True)
            return

        content_frame = ttk.Frame(self.content_frame, style='Content.TFrame')
        content_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        # Opciones para abrir cada archivo específico
        report_options = [
            ("Reporte de Movimientos Contable", lambda: self.open_report_file(0)),
            ("Reporte de Movimientos Multicash", lambda: self.open_report_file(1)),
            ("Reporte Cuentas Conciliadas", lambda: self.open_report_file(2)),
            ("Reporte Cuentas por Conciliar", lambda: self.open_report_file(3)),
            ("Reporte Detalle de Cuentas", lambda: self.open_report_file(4)),
            ("Abrir Carpeta de Reportes", self.open_reports_folder)
        ]

        for i, (report_name, command) in enumerate(report_options):
            btn = ttk.Button(content_frame,
                             text=report_name,
                             command=command,
                             style='Nav.TButton')
            btn.pack(fill=tk.X, pady=5)

    def open_report_file(self, index):
        """
        Abre el archivo de reporte según su índice en self.results['report_files'].
        - Usa os.startfile (Windows). En otros SO se debería adaptar.
        """
        try:
            if index < len(self.results['report_files']):
                os.startfile(self.results['report_files'][index])
            else:
                messagebox.showwarning("Advertencia", "El reporte solicitado no está disponible")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el archivo: {str(e)}")

    def open_reports_folder(self):
        """Abre la carpeta que contiene los reportes (basado en el primer archivo guardado)."""
        try:
            if self.results.get('report_files'):
                folder_path = os.path.dirname(self.results['report_files'][0])
                os.startfile(folder_path)
            else:
                messagebox.showwarning("Advertencia", "No hay carpeta de reportes disponible")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir la carpeta: {str(e)}")

    # ------------- Vista: comparación de datos -------------
    def show_comparison(self):
        """
        Muestra el resumen y 3–4 pestañas con tablas:
        - Movimientos Contable
        - Movimientos Multicash
        - Cuentas Conciliadas (sin dif)
        - Cuentas por Conciliar (si existen diferencias)
        """
        self.clear_content()

        title_frame = ttk.Frame(self.content_frame, style='Content.TFrame')
        title_frame.pack(fill=tk.X, pady=(10, 20))

        ttk.Label(title_frame,
                  text="COMPARACIÓN DE DATOS",
                  style='Header.TLabel').pack(side=tk.LEFT)

        # Verificaciones de existencia/emptiness de DFs (robusto)
        mov_finan_empty = self.results['mov_finan'] is None or self.results['mov_finan'].empty
        mov_multi_empty = self.results['mov_multi'] is None or self.results['mov_multi'].empty
        sin_mov_empty = self.results['sin_mov'] is None or self.results['sin_mov'].empty

        if mov_finan_empty and mov_multi_empty and sin_mov_empty:
            ttk.Label(self.content_frame,
                      text="No hay resultados de comparación disponibles.\nRealice primero un procesamiento.",
                      style='Subheader.TLabel').pack(expand=True)
            return

        # ----- Resumen compacto (clave: valor) -----
        summary_frame = ttk.Frame(self.content_frame, style='Content.TFrame')
        summary_frame.pack(fill=tk.X, padx=20, pady=10)

        ttk.Label(summary_frame,
                  text="RESUMEN DE COMPARACIÓN",
                  style='Header.TLabel').pack(anchor='w')

        if self.results['resumen']:
            for key, value in self.results['resumen'].items():
                frame = ttk.Frame(summary_frame, style='Content.TFrame')
                frame.pack(fill=tk.X, pady=2)

                ttk.Label(frame,
                          text=f"{key}:",
                          width=50,
                          style='Subheader.TLabel').pack(side=tk.LEFT)
                ttk.Label(frame,
                          text=value,
                          style='Subheader.TLabel').pack(side=tk.LEFT)

        # ----- Contenedor con scroll -----
        container = ttk.Frame(self.content_frame)
        container.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(container)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Scrollbars
        y_scroll = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        x_scroll = ttk.Scrollbar(container, orient="horizontal", command=canvas.xview)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)

        canvas.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        canvas.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        # Frame interno
        notebook_frame = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=notebook_frame, anchor="nw")

        # Notebook con pestañas
        notebook = ttk.Notebook(notebook_frame)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Pestañas según disponibilidad
        if not mov_finan_empty:
            tab1 = ttk.Frame(notebook)
            notebook.add(tab1, text="Movimientos Contable")
            self.create_results_table(tab1, self.results['mov_finan'])

        if not mov_multi_empty:
            tab2 = ttk.Frame(notebook)
            notebook.add(tab2, text="Movimientos Multicash")
            self.create_results_table(tab2, self.results['mov_multi'])

        if not sin_mov_empty:
            tab3 = ttk.Frame(notebook)
            notebook.add(tab3, text="Cuentas Conciliadas")
            self.create_results_table(tab3, self.results['sin_mov'])

        if self.results['diferencias'] is not None and not self.results['diferencias'].empty:
            tab4 = ttk.Frame(notebook)
            notebook.add(tab4, text="Cuentas por Conciliar")
            self.create_results_table(tab4, self.results['diferencias'])

    def create_results_table(self, parent, dataframe):
        """
        Renderiza un DataFrame en un Treeview con scroll horizontal/vertical.
        - Columnas dinámicas basadas en dataframe.columns
        - Inserta fila por fila con iterrows()
        """
        table_frame = ttk.Frame(parent)
        table_frame.pack(fill=tk.BOTH, expand=True)

        # Scrollbars
        y_scroll = ttk.Scrollbar(table_frame)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        x_scroll = ttk.Scrollbar(table_frame, orient='horizontal')
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)

        # Treeview (tabla)
        tree = ttk.Treeview(table_frame,
                            yscrollcommand=y_scroll.set,
                            xscrollcommand=x_scroll.set)
        tree.pack(fill=tk.BOTH, expand=True)

        y_scroll.config(command=tree.yview)
        x_scroll.config(command=tree.xview)

        # Definición de columnas/encabezados
        tree['columns'] = list(dataframe.columns)
        tree['show'] = 'headings'

        for col in dataframe.columns:
            tree.heading(col, text=col)
            tree.column(col, width=120, anchor='center', stretch=True)

        # Inserción de datos
        for _, row in dataframe.iterrows():
            tree.insert('', 'end', values=list(row))

    # ------------- Exportar conjunto de resultados -------------
    def export_results(self):
        """
        Permite guardar un único Excel consolidado con:
        - Mov_Contable, Mov_Multicash, Sin_Movimientos, Diferencias,
        - En_Inventario_Multicash, Solo_Inventario, Solo_Multicash (si existen)
        """
        if not self.results['multicash_file']:
            messagebox.showwarning("Exportar", "No hay resultados para exportar")
            return

        # Diálogo para elegir destino
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Guardar resultados"
        )

        if file_path:
            try:
                with pd.ExcelWriter(file_path) as writer:
                    # Hojas principales si existen datos
                    if self.results['mov_finan'] is not None and not self.results['mov_finan'].empty:
                        self.results['mov_finan'].to_excel(writer, sheet_name="Mov_Contable", index=False)

                    if self.results['mov_multi'] is not None and not self.results['mov_multi'].empty:
                        self.results['mov_multi'].to_excel(writer, sheet_name="Mov_Multicash", index=False)

                    if self.results['sin_mov'] is not None and not self.results['sin_mov'].empty:
                        self.results['sin_mov'].to_excel(writer, sheet_name="Sin_Movimientos", index=False)

                    if self.results['diferencias'] is not None and not self.results['diferencias'].empty:
                        self.results['diferencias'].to_excel(writer, sheet_name="Diferencias", index=False)

                    # Hojas de detalle (lista de 3 dataframes)
                    if self.results['detalle'] is not None:
                        for i, df in enumerate(self.results['detalle']):
                            if df is not None and not df.empty:
                                sheet_name = ["En_Inventario_Multicash", "Solo_Inventario", "Solo_Multicash"][i]
                                df.to_excel(writer, sheet_name=sheet_name, index=False)

                messagebox.showinfo("Éxito", f"Resultados exportados a:\n{file_path}")
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo exportar:\n{str(e)}")
                print(traceback.format_exc())

    # ------------- Selectores de rutas/archivos -------------
    def select_directory(self):
        """Abre un diálogo para seleccionar carpeta(s) con archivos fuente (Multicash)."""
        dir_path = filedialog.askdirectory()
        if dir_path:
            # Permite seleccionar varias separándolas luego con ';' manualmente si el usuario desea
            self.entry_directorios.delete(0, tk.END)
            self.entry_directorios.insert(0, dir_path)

    def select_output_folder(self):
        """Carpeta de salida donde se guardarán los reportes y el Multicash."""
        dir_path = filedialog.askdirectory()
        if dir_path:
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, dir_path)

    def select_contable(self):
        """Selecciona el archivo Excel de Contable (xlsx/xls)."""
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if file_path:
            self.entry_contable.delete(0, tk.END)
            self.entry_contable.insert(0, file_path)

    def select_fiduciario(self):
        """Selecciona el archivo Excel de Fiduciario (xlsx/xls)."""
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if file_path:
            self.entry_fiduciario.delete(0, tk.END)
            self.entry_fiduciario.insert(0, file_path)

    def select_reference(self):
        """Selecciona el archivo Excel de Referencia (opcional)."""
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if file_path:
            self.entry_reference.delete(0, tk.END)
            self.entry_reference.insert(0, file_path)

    # ------------- Orquestación del flujo (E2E) -------------
    def process_files(self):
        """
        Dispara el flujo end-to-end:
        - Valida entradas obligatorias
        - Muestra progress bar
        - Genera Excel Multicash leyendo carpetas (leer_archivos)
        - Realiza comparación/conciliación (realizar_comparacion)
        - Persiste resultados en self.results
        - Exporta automáticamente los 5 reportes individuales
        """
        # Validaciones básicas de rutas
        if not self.entry_directorios.get() or not self.entry_output.get():
            messagebox.showerror("Error", "Debe seleccionar directorios y carpeta de salida")
            return

        if not self.entry_contable.get() or not self.entry_fiduciario.get():
            messagebox.showerror("Error", "Debe seleccionar archivos Contable y Fiduciario")
            return

        try:
            # Barra de progreso indeterminada
            progress = ttk.Progressbar(self.content_frame, mode='indeterminate')
            progress.pack(fill=tk.X, padx=20, pady=10)
            progress.start()
            self.root.update()

            # Recolección de parámetros desde GUI
            directorios = self.entry_directorios.get().split(";")
            output_folder = self.entry_output.get()
            archivo_contable = self.entry_contable.get()
            archivo_fiduciario = self.entry_fiduciario.get()
            archivo_referencia = self.entry_reference.get() if self.entry_reference.get() else None

            # Fechas (opcionales)
            fecha_inicio = self.start_date.get_date() if self.usar_fechas.get() else None
            fecha_fin = self.end_date.get_date() if self.usar_fechas.get() else None

            # 1) Ingesta/consolidación Multicash
            archivo_multicash = self.leer_archivos(directorios, output_folder)
            if not archivo_multicash:
                messagebox.showerror("Error", "No se pudo generar el archivo Multicash")
                return

            # 2) Comparación y armado de resultados
            (df_mov_finan, df_mov_multicash, df_sin_mov,
             resumen, df_detalle_cuentas, df_cuentas_dif) = self.realizar_comparacion(
                archivo_contable,
                archivo_fiduciario,
                archivo_multicash,
                archivo_referencia,
                fecha_inicio,
                fecha_fin
            )

            # 3) Guardar resultados en memoria para la app
            self.results = {
                'multicash_file': archivo_multicash,
                'mov_finan': df_mov_finan,
                'mov_multi': df_mov_multicash,
                'sin_mov': df_sin_mov,
                'resumen': resumen,
                'detalle': df_detalle_cuentas,
                'diferencias': df_cuentas_dif,
                'report_files': []  # se llena al exportar los 5 reportes abajo
            }

            # 4) Generar los 5 reportes individuales (si hay datos)
            directorio_salida = output_folder

            # 4.1 Movimientos en Contable
            if df_mov_finan is not None and not df_mov_finan.empty:
                archivo_mov_finan = os.path.join(directorio_salida, "Movimientos_Contable.xlsx")
                df_mov_finan.to_excel(archivo_mov_finan, index=False)
                self.results['report_files'].append(archivo_mov_finan)

            # 4.2 Movimientos en Multicash
            if df_mov_multicash is not None and not df_mov_multicash.empty:
                archivo_mov_multicash = os.path.join(directorio_salida, "Movimientos_Multicash.xlsx")
                df_mov_multicash.to_excel(archivo_mov_multicash, index=False)
                self.results['report_files'].append(archivo_mov_multicash)

            # 4.3 Conciliadas (dif=0) con/sin movimiento
            if df_sin_mov is not None and not df_sin_mov.empty:
                archivo_sin_mov = os.path.join(directorio_salida, "Cuentas_Conciliadas.xlsx")
                df_sin_mov.to_excel(archivo_sin_mov, index=False)
                self.results['report_files'].append(archivo_sin_mov)

            # 4.4 Cuentas con diferencias
            if df_cuentas_dif is not None and not df_cuentas_dif.empty:
                archivo_cuentas_dif = os.path.join(directorio_salida, "Cuentas_por_Conciliar.xlsx")
                df_cuentas_dif.to_excel(archivo_cuentas_dif, index=False)
                self.results['report_files'].append(archivo_cuentas_dif)

            # 4.5 Detalle (3 hojas) En ambos / Solo inventario / Solo multicash
            if df_detalle_cuentas and any(df is not None and not df.empty for df in df_detalle_cuentas):
                archivo_detalle = os.path.join(directorio_salida, "Detalle_Cuentas_Inventario_Multicash.xlsx")
                with pd.ExcelWriter(archivo_detalle) as writer:
                    if df_detalle_cuentas[0] is not None and not df_detalle_cuentas[0].empty:
                        df_detalle_cuentas[0].to_excel(writer, sheet_name="En Inventario y Multicash", index=False)
                    if df_detalle_cuentas[1] is not None and not df_detalle_cuentas[1].empty:
                        df_detalle_cuentas[1].to_excel(writer, sheet_name="Solo en Inventario", index=False)
                    if df_detalle_cuentas[2] is not None and not df_detalle_cuentas[2].empty:
                        df_detalle_cuentas[2].to_excel(writer, sheet_name="Solo en Multicash", index=False)
                self.results['report_files'].append(archivo_detalle)

            # Cierre de progreso y notificación
            progress.stop()
            progress.destroy()

            messagebox.showinfo("Éxito", "Procesamiento completado correctamente. Se generaron los 5 reportes.")

        except Exception as e:
            # En caso de error, asegurar cierre de la progress bar
            if 'progress' in locals():
                progress.stop()
                progress.destroy()

            messagebox.showerror("Error", f"Ocurrió un error durante el procesamiento:\n{str(e)}")
            print(traceback.format_exc())

    # ------------- Ingesta y consolidación Multicash -------------
    def leer_archivos(self, directorios, output_folder):
        """
        Recorre múltiples carpetas de entrada, lee archivos de texto (.txt, .gz, .ums, .aus),
        deduplica por hash MD5 y consolida registros Multicash en un Excel.

        Retorna:
            ruta del Excel Multicash_YYYYMMDD.xlsx o None si no hubo datos.
        """
        reporte_archivos = []   # Lista de dicts: archivo con error → luego CSV
        datos_multicash = []    # Acumulador de filas (dicts) para construir DataFrame
        processed_hashes = set()  # Conjunto de hashes ya procesados (evita duplicados)

        # Fecha por defecto para nombre del Excel (se intenta actualizar desde el archivo)
        fecha_documento = datetime.now().strftime("%Y%m%d")

        # Recorre cada carpeta indicada por el usuario
        for folder_path in directorios:
            if not os.path.exists(folder_path):
                print(f"La carpeta {folder_path} no existe. Omitiendo...")
                continue

            # Flag si el folder es de MULTICASH (controla renombres)
            es_multicash = "MULTICASH" in folder_path.upper()

            # Itera archivos de la carpeta
            for filename in os.listdir(folder_path):
                # Filtra extensiones de interés
                if filename.lower().endswith(('.txt', '.gz', '.ums', '.aus', '_')):
                    file_path = os.path.join(folder_path, filename)

                    # ---- Deduplicación por hash ----
                    file_hash = self.calcular_hash_archivo(file_path)
                    if file_hash in processed_hashes:
                        print(f"Archivo duplicado omitido: {filename}")
                        continue
                    processed_hashes.add(file_hash)

                    try:
                        # ---- Lectura del contenido (gz o texto plano) ----
                        if filename.endswith('.gz'):
                            with gzip.open(file_path, 'rt', encoding='utf-8') as file:
                                file_content = file.read().strip()
                        else:
                            with open(file_path, 'r', encoding='utf-8') as file:
                                file_content = file.read().strip()

                        # Si tiene contenido, parsear con pandas
                        if file_content:
                            df = pd.read_csv(StringIO(file_content), sep=';', header=None)

                            if es_multicash:
                                # Intento de inferir la fecha YYYYMMDD de la 1a fila, col 3
                                try:
                                    primera_fecha = df.iloc[0, 3]
                                    if isinstance(primera_fecha, str) and len(primera_fecha) >= 8:
                                        fecha_documento = primera_fecha[:8]
                                except:
                                    # Falla tolerada: mantiene fecha del sistema
                                    pass

                                # ---- Renombre de columnas por índice → nombre semántico ----
                                dicc_columnas = {
                                    0: "ClvBco",
                                    1: "CtaBancaria",
                                    2: "ConsecutivoExtracto",
                                    3: "FechaEfeMovimiento",
                                    4: "ClvMoneda",
                                    5: "SldoInicialCta",
                                    6: "Debitos",
                                    7: "Creditos",
                                    8: "SldoFinalCta",
                                    9: "TipoCta",
                                    17: "NroMovDetalle"
                                }
                                df.rename(columns=dicc_columnas, inplace=True)

                                # Forzar cuenta como string (evita pérdida de ceros a la izquierda)
                                df["CtaBancaria"] = df["CtaBancaria"].astype(str)

                                # Regla de negocio específica: ClvBco==BANCO_CON_PREFIJO recorta prefijo de 3 chars
                                df.loc[df['ClvBco'] == BANCO_CON_PREFIJO, 'CtaBancaria'] = df.loc[df['ClvBco'] == BANCO_CON_PREFIJO, 'CtaBancaria'].str[CFG['largo_prefijo']:]

                                # Agregar cada fila del df a la bolsa general
                                for _, row in df.iterrows():
                                    datos_multicash.append(row.to_dict())

                    except Exception as e:
                        # Errores de lectura/formato quedan registrados en reporte_archivos
                        print(f"Error al procesar el archivo {filename}: {str(e)}")
                        reporte_archivos.append({'archivo': filename, 'Carpeta': file_path, 'Error': str(e)})

        # ---- Al finalizar, si hubo datos, crear el Excel Multicash ----
        archivo_multicash = None
        if datos_multicash:
            df_multicash = pd.DataFrame(datos_multicash)
            archivo_multicash = os.path.join(output_folder, f"Multicash_{fecha_documento}.xlsx")
            df_multicash.to_excel(archivo_multicash, index=False)
            print(f'Archivo Multicash generado como: {archivo_multicash}')
        else:
            print('Advertencia: No se generó archivo Multicash porque no se encontraron datos')

        # Exportar CSV con errores de archivos (si hubo)
        if reporte_archivos:
            reporte = pd.DataFrame(reporte_archivos)
            reporte_path = os.path.join(output_folder, "reporte_archivos.csv")
            reporte.to_csv(reporte_path, index=False)
            print(f'Archivo Reporte archivos guardado como: {reporte_path}')

        return archivo_multicash

    def calcular_hash_archivo(self, file_path):
        """
        Calcula un hash MD5 del contenido de 'file_path' (compatible con .gz en binario).
        - Sirve para omitir archivos duplicados entre carpetas.
        - Si falla, usa 'tamaño_archivo + nombre' como identificador alternativo.
        """
        hash_md5 = hashlib.md5()
        try:
            if file_path.endswith('.gz'):
                with gzip.open(file_path, 'rb') as f:
                    for chunk in iter(lambda: f.read(4096), b""):
                        hash_md5.update(chunk)
            else:
                with open(file_path, 'rb') as f:
                    for chunk in iter(lambda: f.read(4096), b""):
                        hash_md5.update(chunk)
            return hash_md5.hexdigest()
        except Exception:
            return f"{os.path.getsize(file_path)}_{os.path.basename(file_path)}"

    # ------------- Comparación/conciliación -------------
    def realizar_comparacion(self, archivo_contable, archivo_fiduciario, archivo_multicash,
                              archivo_referencia=None, fecha_inicio=None, fecha_fin=None):
        """
        Núcleo de la conciliación:
        - Lee Contable, Fiduciario y Multicash
        - Renombra columnas a un esquema común
        - (Opcional) filtra por rango de fechas
        - Detecta movimientos
        - Compara saldos y calcula diferencias
        - Clasifica cuentas con/ sin dif, solo en inv / solo en multicash / en ambos
        - Retorna: 6 objetos (ver abajo)
        """
        try:
            if archivo_multicash is None:
                messagebox.showerror("Error", "No se pudo generar el archivo Multicash automáticamente")
                return None, None, None, None, None, None

            # ---- Referencia (opcional) ----
            df_referencia = None
            if archivo_referencia:
                try:
                    df_referencia = pd.read_excel(archivo_referencia)
                    columnas_referencia = ['BANCO', 'Nro Cuenta', 'T.C', 'NIT', 'Negocio', 'NITNegocio']
                    df_referencia = df_referencia[columnas_referencia]
                except Exception as e:
                    messagebox.showwarning("Advertencia", f"No se pudo leer el archivo de referencia: {str(e)}")
                    df_referencia = None

            # ---- Lectura de las 3 fuentes principales ----
            df_contable = pd.read_excel(archivo_contable)
            df_fiduciario = pd.read_excel(archivo_fiduciario)
            df_multicash = pd.read_excel(archivo_multicash)

            # ---- Renombres a esquema común ----
            df_contable = df_contable.rename(columns={
                CFG['contable']['cuenta']: 'Nro Cuenta',
                CFG['contable']['saldo']: 'Nuevo Saldo'
            })
            df_fiduciario = df_fiduciario.rename(columns={
                CFG['fiduciario']['cuenta']: 'Nro Cuenta',
                CFG['fiduciario']['saldo']: 'Nuevo Saldo'
            })
            df_multicash = df_multicash.rename(columns={
                'CtaBancaria': 'Nro Cuenta',
                'SldoFinalCta': 'Nuevo Saldo',
                'Debitos': 'Debitos',
                'Creditos': 'Creditos',
                'FechaEfeMovimiento': 'FechaEfeMovimiento'
            })

            # ---- Fecha Multicash (llega como AAAAMMDD) ----
            df_multicash['FechaEfeMovimiento'] = pd.to_datetime(
                df_multicash['FechaEfeMovimiento'].astype(str).str[:8],
                format='%Y%m%d', errors='coerce')

            # ---- Filtro de fecha (opcional) ----
            if fecha_inicio and fecha_fin:
                inicio, fin = pd.to_datetime(fecha_inicio), pd.to_datetime(fecha_fin)

                def filtrar(df):
                    if 'FechaEfeMovimiento' not in df.columns:
                        return df
                    fechas = pd.to_datetime(df['FechaEfeMovimiento'], dayfirst=True)
                    return df[fechas.between(inicio, fin)].copy()

                df_contable, df_fiduciario, df_multicash = map(
                    filtrar, (df_contable, df_fiduciario, df_multicash))

            # ---- Detección de movimientos ----
            columnas_mov_contable = CFG['contable']['columnas_movimiento']

            # Contable: 'Tiene_Movimientos' si alguna columna de movimiento ≠ 0
            df_mov_finan = df_contable.copy()
            df_mov_finan['Tiene_Movimientos'] = False
            for col in columnas_mov_contable:
                if col in df_mov_finan.columns:
                    df_mov_finan['Tiene_Movimientos'] = df_mov_finan['Tiene_Movimientos'] | (df_mov_finan[col] != 0)
            df_mov_finan = df_mov_finan[df_mov_finan['Tiene_Movimientos']]

            # Multicash: movimiento si Debitos != 0 o Creditos != 0
            df_mov_multicash = df_multicash.copy()
            df_mov_multicash['Tiene_Movimientos'] = (df_mov_multicash['Debitos'] != 0) | (df_mov_multicash['Creditos'] != 0)
            df_mov_multicash = df_mov_multicash[df_mov_multicash['Tiene_Movimientos']]

            # ---- Comparación de saldos (Contable+Fiduciario) vs Multicash ----
            df_combinado = pd.concat([
                df_contable[['Nro Cuenta', 'Nuevo Saldo']],
                df_fiduciario[['Nro Cuenta', 'Nuevo Saldo']]
            ])

            df_comparacion = pd.merge(
                df_combinado,
                df_multicash[['Nro Cuenta', 'Nuevo Saldo', 'FechaEfeMovimiento']],
                on='Nro Cuenta',
                how='outer',
                suffixes=('_origen', '_multicash'),
                indicator=True  # agrega columna _merge con procedencia
            )

            # ---- Clasificación con Referencia (si existe) ----
            if df_referencia is not None:
                df_validacion = pd.merge(
                    df_referencia,
                    df_multicash[['Nro Cuenta']],
                    on='Nro Cuenta',
                    how='outer',
                    suffixes=('_origen', '_multicash'),
                    indicator=True
                )

                df_cuentas_comparadas = df_validacion.copy()
                df_cuentas_comparadas['Tipo'] = df_cuentas_comparadas['_merge'].map({
                    'left_only': 'Solo en Inventario',
                    'right_only': 'Solo en Multicash',
                    'both': 'En Inventario y Multicash'
                })

                df_detalle_cuentas = df_cuentas_comparadas[['Nro Cuenta', 'Tipo']].copy()
                df_detalle_cuentas = pd.merge(
                    df_detalle_cuentas,
                    df_referencia,
                    on='Nro Cuenta',
                    how='left'
                )
            else:
                df_detalle_cuentas = pd.DataFrame(columns=['Nro Cuenta', 'Tipo'])

            # ---- Determinar en qué sistema está cada cuenta (texto informativo) ----
            cuentas_contable = set(df_contable['Nro Cuenta'].unique())
            cuentas_fiduciario = set(df_fiduciario['Nro Cuenta'].unique())

            def determinar_sistema(cuenta):
                en_contable = cuenta in cuentas_contable
                en_fiduciario = cuenta in cuentas_fiduciario
                if en_contable and en_fiduciario:
                    return "En Contable y Fiduciario"
                elif en_contable:
                    return "En Contable"
                elif en_fiduciario:
                    return "En Fiduciario"
                else:
                    return "No encontrada"

            if df_referencia is not None:
                df_solo_multicash = df_detalle_cuentas[df_detalle_cuentas['Tipo'] == 'Solo en Multicash'].copy()
                df_solo_multicash['En_Sistema'] = df_solo_multicash['Nro Cuenta'].apply(determinar_sistema)

                df_en_ambos = df_detalle_cuentas[df_detalle_cuentas['Tipo'] == 'En Inventario y Multicash']
                df_solo_inventario = df_detalle_cuentas[df_detalle_cuentas['Tipo'] == 'Solo en Inventario']
            else:
                df_solo_multicash = pd.DataFrame()
                df_en_ambos = pd.DataFrame()
                df_solo_inventario = pd.DataFrame()

            # ---- Cálculo de diferencias de saldo ----
            df_comparacion['diferencia_saldos'] = df_comparacion['Nuevo Saldo_origen'] - df_comparacion['Nuevo Saldo_multicash']
            df_comparacion = df_comparacion.drop(columns=['_merge'])

            # ---- Cuentas conciliadas (dif=0) sin movimientos ----
            cuentas_sin_mov = set(df_comparacion['Nro Cuenta']) - set(df_mov_finan['Nro Cuenta']) - set(df_mov_multicash['Nro Cuenta'])
            df_sin_movimientos = df_comparacion[
                df_comparacion['Nro Cuenta'].isin(cuentas_sin_mov) &
                (df_comparacion['diferencia_saldos'] == 0)
            ]

            # ---- Cuentas conciliadas (dif=0) con movimientos ----
            cuentas_con_mov = set(df_mov_finan['Nro Cuenta']) | set(df_mov_multicash['Nro Cuenta'])
            df_con_mov_dif0 = df_comparacion[
                df_comparacion['Nro Cuenta'].isin(cuentas_con_mov) &
                (df_comparacion['diferencia_saldos'] == 0)
            ]

            # ---- Unión de ambos subconjuntos conciliados ----
            df_final_sin_dif = pd.concat([df_sin_movimientos, df_con_mov_dif0])
            df_final_sin_dif['Tuvo_Movimientos'] = df_final_sin_dif['Nro Cuenta'].isin(cuentas_con_mov)

            # ---- Agregar día/mes/año si la fecha existe ----
            if 'FechaEfeMovimiento' in df_final_sin_dif.columns:
                df_final_sin_dif['FechaEfeMovimiento'] = pd.to_datetime(df_final_sin_dif['FechaEfeMovimiento'], dayfirst=True)
                df_final_sin_dif['Dia'] = df_final_sin_dif['FechaEfeMovimiento'].dt.day
                meses = {
                    1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo', 6: 'Junio',
                    7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
                }
                df_final_sin_dif['Mes'] = df_final_sin_dif['FechaEfeMovimiento'].dt.month.map(meses)
                df_final_sin_dif['Año'] = df_final_sin_dif['FechaEfeMovimiento'].dt.year

            # ---- Limpieza general de nulos ----
            # TODO: Podría ser muy agresivo. Se recomienda limitar a columnas críticas.
            df_final_sin_dif = df_final_sin_dif.dropna()

            # ---- Enriquecimiento con Referencia (si existe) ----
            if df_referencia is not None and not df_final_sin_dif.empty:
                df_final_sin_dif = pd.merge(
                    df_final_sin_dif,
                    df_referencia,
                    on='Nro Cuenta',
                    how='left'
                )
                # TODO: Otra limpieza agresiva de nulos; revisar según columnas críticas
                df_final_sin_dif = df_final_sin_dif.dropna()

            # ---- Construcción DF de diferencias (no conciliadas) ----
            df_cuentas_con_diferencias = None
            if df_referencia is not None:
                # Cuentas de referencia presentes en Multicash
                df_dif_cont = df_referencia[df_referencia['Nro Cuenta'].isin(df_multicash['Nro Cuenta'])]
                # Excluir las ya conciliadas (dif=0)
                df_extrac_dat_dif = df_dif_cont[~df_dif_cont['Nro Cuenta'].isin(df_final_sin_dif['Nro Cuenta'])]
                df_val_dif_cont = df_referencia[df_referencia['Nro Cuenta'].isin(df_extrac_dat_dif['Nro Cuenta'])]

                # Traer los registros desde Multicash
                df_cuentas_con_diferencias = df_multicash[df_multicash['Nro Cuenta'].isin(df_val_dif_cont['Nro Cuenta'])]

                # Unir con detalle de referencia si hay
                if not df_cuentas_con_diferencias.empty:
                    df_cuentas_con_diferencias = pd.merge(
                        df_cuentas_con_diferencias,
                        df_referencia,
                        on='Nro Cuenta',
                        how='left'
                    )

            # ---- Cálculo del resumen agregado ----
            total_referencia_multicash = len(set(df_referencia['Nro Cuenta']) & set(df_multicash['Nro Cuenta'])) if df_referencia is not None else 0
            total_referencia = len(df_referencia['Nro Cuenta'].unique()) if df_referencia is not None else 0
            total_multicash = len(df_multicash['Nro Cuenta'].unique())

            total_con_diferencias = len(df_cuentas_con_diferencias) if df_cuentas_con_diferencias is not None else 0
            total_sin_diferencias = len(df_final_sin_dif) if df_final_sin_dif is not None else 0

            con_dif_con_mov = len(
                df_cuentas_con_diferencias[df_cuentas_con_diferencias['Nro Cuenta'].isin(cuentas_con_mov)]
            ) if df_cuentas_con_diferencias is not None else 0
            con_dif_sin_mov = total_con_diferencias - con_dif_con_mov

            sin_dif_con_mov = len(
                df_final_sin_dif[df_final_sin_dif['Tuvo_Movimientos'] == True]
            ) if df_final_sin_dif is not None else 0
            sin_dif_sin_mov = total_sin_diferencias - sin_dif_con_mov

            solo_referencia = len(df_solo_inventario)
            solo_multicash = len(df_solo_multicash)

            resumen_compacto = {
                '1) Referencia y Multicash | Referencia | Multicash':
                    f"{total_referencia_multicash} | {total_referencia} | {total_multicash}",

                '2) Total Cuentas: [Con dif] Con mov | Sin mov | [Sin dif] Con mov | Sin mov':
                    f"{con_dif_con_mov} | {con_dif_sin_mov} | {sin_dif_con_mov} | {sin_dif_sin_mov}",

                '3) Solo Referencia | Solo Multicash':
                    f"{solo_referencia} | {solo_multicash}"
            }

            # ---- Retornos (6 objetos) ----
            return (
                df_mov_finan,                       # 1: movimientos en Contable
                df_mov_multicash,                   # 2: movimientos en Multicash
                df_final_sin_dif,                   # 3: conciliadas (dif=0) con/sin movimiento
                resumen_compacto,                   # 4: diccionario resumen
                [df_en_ambos, df_solo_inventario, df_solo_multicash],  # 5: detalle por presencia
                df_cuentas_con_diferencias          # 6: cuentas con diferencias (no conciliadas)
            )

        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error en la comparación: {str(e)}")
            print(traceback.format_exc())
            return None, None, None, None, None, None


# ------------- Punto de entrada de la app -------------
if __name__ == "__main__":
    # Crea la ventana raíz, oculta la consola en Windows, instancia la app y ejecuta el loop de eventos
    root = tk.Tk()
    hide_console()
    app = BankingSystem(root)
    root.mainloop()
