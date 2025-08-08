import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import shutil
from pathlib import Path
from docx import Document
from docx.shared import Inches
import zipfile
import tempfile
import xml.etree.ElementTree as ET
from PIL import Image, ImageTk
import time

class ImeditApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Imedit - Editor de Imágenes en Documentos Word")
        self.root.geometry("900x700")
        self.root.configure(bg='#f0f0f0')
        
        # Variables
        self.selected_files = []
        self.old_image_name = tk.StringVar()
        self.new_image_path = tk.StringVar()
        self.output_folder = "VIAMTEK-MODIFICATED"
        self.change_title_color = tk.BooleanVar(value=False)
        self.title_color = tk.StringVar(value="#000000")
        self.standardize_sizes = tk.BooleanVar(value=False)
        self.header_size = tk.StringVar(value="12")
        self.footer_size = tk.StringVar(value="11")
        self.change_font = tk.BooleanVar(value=False)
        self.selected_font = tk.StringVar(value="Arial")
        self.create_inventory = tk.BooleanVar(value=True)
        self.inventory_file = "VIAMTEK-INVENTARIO.txt"
        
        self.setup_ui()
        
    def setup_ui(self):
        # Título principal
        title_label = tk.Label(
            self.root, 
            text="🔥 IMEDIT - Editor de Imágenes en Word 🔥",
            font=("Arial", 16, "bold"),
            bg='#f0f0f0',
            fg='#2c3e50'
        )
        title_label.pack(pady=20)
        
        # Crear canvas con scrollbar
        canvas = tk.Canvas(self.root, bg='#f0f0f0', highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.root, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Frame principal
        main_frame = ttk.Frame(scrollable_frame, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # Sección 1: Selección de archivos
        files_frame = ttk.LabelFrame(main_frame, text="📁 Seleccionar Archivos .docx", padding="10")
        files_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Lista de archivos seleccionados
        self.files_listbox = tk.Listbox(
            files_frame, 
            height=6, 
            selectmode=tk.EXTENDED,
            font=("Consolas", 9)
        )
        self.files_listbox.pack(fill=tk.X, pady=(0, 10))
        
        # Botones para archivos
        files_buttons_frame = ttk.Frame(files_frame)
        files_buttons_frame.pack(fill=tk.X)
        
        ttk.Button(
            files_buttons_frame,
            text="📂 Seleccionar Archivos",
            command=self.select_files
        ).pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(
            files_buttons_frame,
            text="📁 Seleccionar Carpeta",
            command=self.select_folder
        ).pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(
            files_buttons_frame,
            text="🗑️ Limpiar Lista",
            command=self.clear_files
        ).pack(side=tk.LEFT)
        
        # Sección 2: Configuración de imagen
        image_frame = ttk.LabelFrame(main_frame, text="🖼️ Configuración de Imagen", padding="10")
        image_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Nombre de imagen a reemplazar
        ttk.Label(image_frame, text="Nombre de imagen a reemplazar:").pack(anchor=tk.W)
        old_image_frame = ttk.Frame(image_frame)
        old_image_frame.pack(fill=tk.X, pady=(0, 10))
        
        old_image_entry = ttk.Entry(
            old_image_frame, 
            textvariable=self.old_image_name,
            font=("Arial", 10)
        )
        old_image_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        old_image_entry.insert(0, "image1.png")
        
        ttk.Button(
            old_image_frame,
            text="🔍 Buscar en Archivo",
            command=self.select_old_image
        ).pack(side=tk.RIGHT, padx=(10, 0))
        
        # Nueva imagen
        ttk.Label(image_frame, text="Nueva imagen:").pack(anchor=tk.W)
        new_image_frame = ttk.Frame(image_frame)
        new_image_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.new_image_entry = ttk.Entry(
            new_image_frame, 
            textvariable=self.new_image_path,
            font=("Arial", 10)
        )
        self.new_image_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        ttk.Button(
            new_image_frame,
            text="📷 Buscar Imagen",
            command=self.select_new_image
        ).pack(side=tk.RIGHT, padx=(10, 0))
        
        # Botón de previsualización
        preview_frame = ttk.Frame(image_frame)
        preview_frame.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(
            preview_frame,
            text="👁️ Previsualizar Imágenes",
            command=self.show_image_preview
        ).pack(side=tk.LEFT)
        
        # Sección 3: Configuración de color de títulos
        title_color_frame = ttk.LabelFrame(main_frame, text="🎨 Configuración de Color y Tamaño de Texto", padding="10")
        title_color_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Checkbox para activar cambio de color
        color_check_frame = ttk.Frame(title_color_frame)
        color_check_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Checkbutton(
            color_check_frame,
            text="Cambiar color y estandarizar tamaño (11-15 → 12)",
            variable=self.change_title_color
        ).pack(side=tk.LEFT)
        
        # Selector de color
        color_selector_frame = ttk.Frame(title_color_frame)
        color_selector_frame.pack(fill=tk.X)
        
        ttk.Label(color_selector_frame, text="Color:").pack(side=tk.LEFT)
        
        # Botón de color con preview
        self.color_preview = tk.Label(
            color_selector_frame,
            text="  ",
            bg="#000000",
            relief=tk.SUNKEN,
            width=3
        )
        self.color_preview.pack(side=tk.LEFT, padx=(5, 10))
        
        ttk.Button(
            color_selector_frame,
            text="🎨 Seleccionar Color",
            command=self.select_title_color
        ).pack(side=tk.LEFT)
        
        # Sección 4: Configuración de tamaños estándar
        size_frame = ttk.LabelFrame(main_frame, text="📏 Configuración de Tamaños Estándar", padding="10")
        size_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Checkbox para activar estandarización de tamaños
        size_check_frame = ttk.Frame(size_frame)
        size_check_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Checkbutton(
            size_check_frame,
            text="FORZAR tamaños de encabezados y pies de página",
            variable=self.standardize_sizes
        ).pack(side=tk.LEFT)
        
        # Selectores de tamaño
        size_selector_frame = ttk.Frame(size_frame)
        size_selector_frame.pack(fill=tk.X)
        
        # Tamaño de encabezado
        header_frame = ttk.Frame(size_selector_frame)
        header_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(header_frame, text="Tamaño encabezado:").pack(side=tk.LEFT)
        
        header_size_combobox = ttk.Combobox(
            header_frame,
            textvariable=self.header_size,
            values=["8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28", "36", "48", "72"],
            state="readonly",
            width=10
        )
        header_size_combobox.pack(side=tk.LEFT, padx=(5, 20))
        
        # Tamaño de pie de página
        footer_frame = ttk.Frame(size_selector_frame)
        footer_frame.pack(fill=tk.X)
        
        ttk.Label(footer_frame, text="Tamaño pie de página:").pack(side=tk.LEFT)
        
        footer_size_combobox = ttk.Combobox(
            footer_frame,
            textvariable=self.footer_size,
            values=["8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28", "36", "48", "72"],
            state="readonly",
            width=10
        )
        footer_size_combobox.pack(side=tk.LEFT, padx=(5, 0))
        
        # Sección 5: Configuración de tipografía
        font_frame = ttk.LabelFrame(main_frame, text="🔤 Configuración de Tipografía", padding="10")
        font_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Checkbox para activar cambio de tipografía
        font_check_frame = ttk.Frame(font_frame)
        font_check_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Checkbutton(
            font_check_frame,
            text="Cambiar tipografía de todo el documento",
            variable=self.change_font
        ).pack(side=tk.LEFT)
        
        # Selector de fuente
        font_selector_frame = ttk.Frame(font_frame)
        font_selector_frame.pack(fill=tk.X)
        
        ttk.Label(font_selector_frame, text="Fuente:").pack(side=tk.LEFT)
        
        # Lista de fuentes comunes
        common_fonts = [
            "Arial", "Calibri", "Times New Roman", "Helvetica", "Verdana", 
            "Georgia", "Tahoma", "Trebuchet MS", "Lucida Sans", "Comic Sans MS",
            "Impact", "Courier New", "Bookman Old Style", "Garamond", "Palatino"
        ]
        
        font_combobox = ttk.Combobox(
            font_selector_frame,
            textvariable=self.selected_font,
            values=common_fonts,
            state="readonly",
            width=20
        )
        font_combobox.pack(side=tk.LEFT, padx=(5, 10))
        
        # Botón para cargar fuentes del sistema
        ttk.Button(
            font_selector_frame,
            text="🔍 Cargar Fuentes del Sistema",
            command=self.load_system_fonts
        ).pack(side=tk.LEFT)
        
        # Sección 6: Configuración de inventario
        inventory_frame = ttk.LabelFrame(main_frame, text="📋 Configuración de Inventario", padding="10")
        inventory_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Checkbox para crear inventario
        inventory_check_frame = ttk.Frame(inventory_frame)
        inventory_check_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Checkbutton(
            inventory_check_frame,
            text="Crear inventario de códigos de documentos",
            variable=self.create_inventory
        ).pack(side=tk.LEFT)
        
        # Información sobre el inventario
        info_frame = ttk.Frame(inventory_frame)
        info_frame.pack(fill=tk.X)
        
        info_label = tk.Label(
            info_frame,
            text="📝 Se extraerán códigos como 'VIAMTEK-CA-MC-002' del encabezado de cada documento\n"
                 "📄 Se creará un archivo 'VIAMTEK-INVENTARIO.txt' con la lista completa",
            font=("Arial", 9),
            fg='#666666',
            justify=tk.LEFT,
            bg='#f0f0f0'
        )
        info_label.pack(anchor=tk.W)
        
        # Sección 7: Progreso
        progress_frame = ttk.LabelFrame(main_frame, text="⚡ Progreso", padding="10")
        progress_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.progress_var = tk.StringVar(value="Listo para procesar")
        self.progress_label = ttk.Label(
            progress_frame, 
            textvariable=self.progress_var,
            font=("Arial", 10)
        )
        self.progress_label.pack(anchor=tk.W)
        
        self.progress_bar = ttk.Progressbar(
            progress_frame,
            mode='determinate',
            length=300
        )
        self.progress_bar.pack(fill=tk.X, pady=(5, 0))
        
        # Sección 8: Botón principal
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X, pady=(10, 0))
        
        self.process_button = ttk.Button(
            action_frame,
            text="🚀 PROCESAR ARCHIVOS",
            command=self.process_files,
            style='Accent.TButton'
        )
        self.process_button.pack(pady=10)
        
        # Configurar estilo para botón principal
        style = ttk.Style()
        style.configure('Accent.TButton', font=('Arial', 12, 'bold'))
        
        # Empaquetar canvas y scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Configurar scroll con mouse
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        
    def select_files(self):
        """Seleccionar múltiples archivos .docx"""
        files = filedialog.askopenfilenames(
            title="Seleccionar archivos .docx",
            filetypes=[("Documentos Word", "*.docx"), ("Todos los archivos", "*.*")]
        )
        
        if files:
            self.selected_files.extend(files)
            self.update_files_list()
            
    def select_folder(self):
        """Seleccionar carpeta completa con archivos .docx"""
        folder = filedialog.askdirectory(
            title="Seleccionar carpeta con archivos .docx"
        )
        
        if folder:
            # Buscar todos los archivos .docx en la carpeta y subcarpetas
            docx_files = []
            for root, dirs, files in os.walk(folder):
                for file in files:
                    if file.lower().endswith('.docx'):
                        docx_files.append(os.path.join(root, file))
            
            if docx_files:
                self.selected_files.extend(docx_files)
                self.update_files_list()
                messagebox.showinfo(
                    "Archivos encontrados", 
                    f"Se encontraron {len(docx_files)} archivos .docx en la carpeta seleccionada"
                )
            else:
                messagebox.showwarning(
                    "Sin archivos", 
                    "No se encontraron archivos .docx en la carpeta seleccionada"
                )
            
    def clear_files(self):
        """Limpiar lista de archivos"""
        self.selected_files.clear()
        self.files_listbox.delete(0, tk.END)
        
    def update_files_list(self):
        """Actualizar lista visual de archivos"""
        self.files_listbox.delete(0, tk.END)
        for file_path in self.selected_files:
            # Mostrar solo el nombre del archivo y su carpeta
            path = Path(file_path)
            display_name = f"{path.parent.name}/{path.name}"
            self.files_listbox.insert(tk.END, display_name)
            
    def select_new_image(self):
        """Seleccionar nueva imagen"""
        image_path = filedialog.askopenfilename(
            title="Seleccionar nueva imagen",
            filetypes=[
                ("Imágenes", "*.png *.jpg *.jpeg *.gif *.bmp"),
                ("Todos los archivos", "*.*")
            ]
        )
        
        if image_path:
            self.new_image_path.set(image_path)
            # Mostrar mensaje de confirmación
            messagebox.showinfo(
                "Imagen seleccionada", 
                f"Imagen seleccionada: {Path(image_path).name}\n\n"
                "Haz clic en '👁️ Previsualizar Imágenes' para ver la comparación"
            )
            
    def select_old_image(self):
        """Seleccionar imagen a reemplazar desde el explorador"""
        # Primero necesitamos un archivo .docx para extraer las imágenes
        if not self.selected_files:
            messagebox.showwarning(
                "Sin archivos", 
                "Primero selecciona al menos un archivo .docx para ver las imágenes disponibles"
            )
            return
            
        # Usar el primer archivo para mostrar las imágenes disponibles
        docx_file = self.selected_files[0]
        
        try:
            # Extraer temporalmente el archivo para ver las imágenes
            with tempfile.TemporaryDirectory() as temp_dir:
                with zipfile.ZipFile(docx_file, 'r') as zip_ref:
                    zip_ref.extractall(temp_dir)
                
                media_dir = os.path.join(temp_dir, 'word', 'media')
                if os.path.exists(media_dir):
                    image_files = [f for f in os.listdir(media_dir) 
                                 if f.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp'))]
                    
                    if image_files:
                        # Crear ventana de selección
                        self.show_image_selector(image_files)
                    else:
                        messagebox.showinfo(
                            "Sin imágenes", 
                            "No se encontraron imágenes en el archivo seleccionado"
                        )
                else:
                    messagebox.showinfo(
                        "Sin imágenes", 
                        "No se encontraron imágenes en el archivo seleccionado"
                    )
        except Exception as e:
            messagebox.showerror(
                "Error", 
                f"No se pudo leer el archivo: {str(e)}"
            )
            
    def show_image_selector(self, image_files):
        """Mostrar ventana para seleccionar imagen a reemplazar"""
        # Crear ventana de selección
        selector_window = tk.Toplevel(self.root)
        selector_window.title("Seleccionar Imagen a Reemplazar")
        selector_window.geometry("400x300")
        selector_window.configure(bg='#f0f0f0')
        
        # Centrar ventana
        selector_window.transient(self.root)
        selector_window.grab_set()
        
        # Título
        title_label = tk.Label(
            selector_window,
            text="🖼️ Selecciona la imagen a reemplazar:",
            font=("Arial", 12, "bold"),
            bg='#f0f0f0',
            fg='#2c3e50'
        )
        title_label.pack(pady=15)
        
        # Instrucciones
        instructions_label = tk.Label(
            selector_window,
            text="1. Selecciona una imagen de la lista\n2. Haz clic en '✅ Aceptar' para confirmar",
            font=("Arial", 9),
            bg='#f0f0f0',
            fg='#666666'
        )
        instructions_label.pack(pady=(0, 10))
        
        # Lista de imágenes
        listbox_frame = ttk.Frame(selector_window)
        listbox_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        image_listbox = tk.Listbox(
            listbox_frame,
            font=("Consolas", 10),
            selectmode=tk.SINGLE
        )
        image_listbox.pack(fill=tk.BOTH, expand=True)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(listbox_frame, orient=tk.VERTICAL, command=image_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        image_listbox.configure(yscrollcommand=scrollbar.set)
        
        # Llenar lista
        for img_file in sorted(image_files):
            image_listbox.insert(tk.END, img_file)
        
        # Botones
        button_frame = ttk.Frame(selector_window)
        button_frame.pack(fill=tk.X, padx=20, pady=15)
        
        def select_image():
            selection = image_listbox.curselection()
            if selection:
                selected_image = image_listbox.get(selection[0])
                self.old_image_name.set(selected_image)
                selector_window.destroy()
                messagebox.showinfo(
                    "Imagen seleccionada", 
                    f"Imagen seleccionada: {selected_image}\n\n"
                    "Haz clic en '👁️ Previsualizar Imágenes' para ver la comparación"
                )
            else:
                messagebox.showwarning("Advertencia", "Por favor selecciona una imagen")
        
        def accept_selection():
            selection = image_listbox.curselection()
            if selection:
                selected_image = image_listbox.get(selection[0])
                self.old_image_name.set(selected_image)
                selector_window.destroy()
                messagebox.showinfo(
                    "✅ Imagen Aceptada", 
                    f"Imagen aceptada: {selected_image}\n\n"
                    "Ahora puedes:\n"
                    "1. Seleccionar la nueva imagen\n"
                    "2. Usar '👁️ Previsualizar Imágenes' para ver la comparación\n"
                    "3. Configurar otras opciones y procesar"
                )
            else:
                messagebox.showwarning("Advertencia", "Por favor selecciona una imagen primero")
        
        def cancel_selection():
            selector_window.destroy()
        
        ttk.Button(
            button_frame,
            text="✅ Aceptar",
            command=accept_selection
        ).pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(
            button_frame,
            text="❌ Cancelar",
            command=cancel_selection
        ).pack(side=tk.LEFT)
            
    def show_image_preview(self):
        """Mostrar previsualización de imágenes actual y nueva"""
        # Verificar que tenemos la información necesaria
        if not self.old_image_name.get().strip():
            messagebox.showwarning(
                "Advertencia", 
                "Por favor especifica primero el nombre de la imagen a reemplazar"
            )
            return
            
        if not self.new_image_path.get().strip():
            messagebox.showwarning(
                "Advertencia", 
                "Por favor selecciona primero la nueva imagen"
            )
            return
            
        if not os.path.exists(self.new_image_path.get()):
            messagebox.showerror("Error", "La nueva imagen no existe")
            return
            
        # Crear ventana de previsualización
        preview_window = tk.Toplevel(self.root)
        preview_window.title("👁️ Previsualización de Imágenes")
        preview_window.geometry("800x600")
        preview_window.configure(bg='#f0f0f0')
        
        # Centrar ventana
        preview_window.transient(self.root)
        preview_window.grab_set()
        
        # Título
        title_label = tk.Label(
            preview_window,
            text="👁️ Previsualización de Imágenes",
            font=("Arial", 16, "bold"),
            bg='#f0f0f0',
            fg='#2c3e50'
        )
        title_label.pack(pady=15)
        
        # Frame principal
        main_preview_frame = ttk.Frame(preview_window, padding="20")
        main_preview_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # Frame para las imágenes
        images_frame = ttk.Frame(main_preview_frame)
        images_frame.pack(fill=tk.BOTH, expand=True)
        
        # Columna izquierda - Imagen actual
        left_frame = ttk.LabelFrame(images_frame, text="🖼️ Imagen Actual", padding="10")
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        
        self.current_image_label = tk.Label(
            left_frame,
            text="No se puede previsualizar\nla imagen del documento",
            font=("Arial", 12),
            fg='#666666',
            bg='#f0f0f0'
        )
        self.current_image_label.pack(fill=tk.BOTH, expand=True)
        
        # Información de la imagen actual
        current_info_label = tk.Label(
            left_frame,
            text=f"Nombre: {self.old_image_name.get()}",
            font=("Arial", 10),
            fg='#333333',
            bg='#f0f0f0'
        )
        current_info_label.pack(pady=(10, 0))
        
        # Columna derecha - Nueva imagen
        right_frame = ttk.LabelFrame(images_frame, text="🆕 Nueva Imagen", padding="10")
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0))
        
        self.new_image_label = tk.Label(
            right_frame,
            text="Cargando imagen...",
            font=("Arial", 12),
            fg='#666666',
            bg='#f0f0f0'
        )
        self.new_image_label.pack(fill=tk.BOTH, expand=True)
        
        # Información de la nueva imagen
        new_info_label = tk.Label(
            right_frame,
            text=f"Ruta: {Path(self.new_image_path.get()).name}",
            font=("Arial", 10),
            fg='#333333',
            bg='#f0f0f0'
        )
        new_info_label.pack(pady=(10, 0))
        
        # Botones
        button_frame = ttk.Frame(main_preview_frame)
        button_frame.pack(fill=tk.X, pady=(20, 0))
        
        ttk.Button(
            button_frame,
            text="✅ Aceptar",
            command=preview_window.destroy
        ).pack(side=tk.RIGHT, padx=(10, 0))
        
        ttk.Button(
            button_frame,
            text="🔄 Actualizar",
            command=lambda: self.update_image_preview(preview_window)
        ).pack(side=tk.RIGHT)
        
        # Cargar la nueva imagen
        self.load_new_image_preview()
        
        # Intentar cargar la imagen actual si tenemos un documento seleccionado
        if self.selected_files:
            self.load_current_image_preview()
            
    def load_new_image_preview(self):
        """Cargar previsualización de la nueva imagen"""
        try:
            # Cargar imagen con PIL
            image_path = self.new_image_path.get()
            image = Image.open(image_path)
            
            # Redimensionar imagen para previsualización (máximo 300x300)
            max_size = (300, 300)
            image.thumbnail(max_size, Image.Resampling.LANCZOS)
            
            # Convertir a PhotoImage para tkinter
            photo = ImageTk.PhotoImage(image)
            
            # Actualizar label
            self.new_image_label.configure(image=photo, text="")
            self.new_image_label.image = photo  # Mantener referencia
            
            # Mostrar información adicional
            original_size = Image.open(image_path).size
            info_text = f"Tamaño original: {original_size[0]}x{original_size[1]} px\n"
            info_text += f"Tamaño preview: {image.size[0]}x{image.size[1]} px"
            
            # Buscar y actualizar el label de información
            for widget in self.new_image_label.master.winfo_children():
                if isinstance(widget, tk.Label) and "Ruta:" in widget.cget("text"):
                    widget.configure(text=info_text)
                    break
                    
        except Exception as e:
            self.new_image_label.configure(
                text=f"Error cargando imagen:\n{str(e)}",
                image=""
            )
            
    def load_current_image_preview(self):
        """Intentar cargar previsualización de la imagen actual del documento"""
        try:
            # Usar el primer archivo seleccionado
            docx_file = self.selected_files[0]
            old_image_name = self.old_image_name.get().strip()
            
            # Extraer temporalmente el archivo para obtener la imagen
            with tempfile.TemporaryDirectory() as temp_dir:
                with zipfile.ZipFile(docx_file, 'r') as zip_ref:
                    zip_ref.extractall(temp_dir)
                
                media_dir = os.path.join(temp_dir, 'word', 'media')
                if os.path.exists(media_dir):
                    # Buscar la imagen actual
                    for filename in os.listdir(media_dir):
                        if filename.lower() == old_image_name.lower() or filename.startswith(old_image_name.split('.')[0]):
                            current_image_path = os.path.join(media_dir, filename)
                            
                            # Cargar imagen con PIL
                            image = Image.open(current_image_path)
                            
                            # Redimensionar imagen para previsualización
                            max_size = (300, 300)
                            image.thumbnail(max_size, Image.Resampling.LANCZOS)
                            
                            # Convertir a PhotoImage para tkinter
                            photo = ImageTk.PhotoImage(image)
                            
                            # Actualizar label
                            self.current_image_label.configure(image=photo, text="")
                            self.current_image_label.image = photo  # Mantener referencia
                            
                            # Mostrar información adicional
                            original_size = Image.open(current_image_path).size
                            info_text = f"Tamaño: {original_size[0]}x{original_size[1]} px"
                            
                            # Buscar y actualizar el label de información
                            for widget in self.current_image_label.master.winfo_children():
                                if isinstance(widget, tk.Label) and "Nombre:" in widget.cget("text"):
                                    widget.configure(text=f"Nombre: {filename}\n{info_text}")
                                    break
                            break
                    else:
                        self.current_image_label.configure(
                            text=f"No se encontró la imagen:\n{old_image_name}",
                            image=""
                        )
                else:
                    self.current_image_label.configure(
                        text="No se encontraron imágenes\nen el documento",
                        image=""
                    )
        except Exception as e:
            self.current_image_label.configure(
                text=f"Error cargando imagen actual:\n{str(e)}",
                image=""
            )
            
    def update_image_preview(self, preview_window):
        """Actualizar la previsualización de imágenes"""
        self.load_new_image_preview()
        if self.selected_files:
            self.load_current_image_preview()
            
    def select_title_color(self):
        """Seleccionar color para títulos"""
        from tkinter import colorchooser
        
        color = colorchooser.askcolor(
            title="Seleccionar color para títulos",
            color=self.title_color.get()
        )
        
        if color[1]:  # Si se seleccionó un color
            self.title_color.set(color[1])
            self.color_preview.configure(bg=color[1])
            
    def load_system_fonts(self):
        """Cargar fuentes disponibles del sistema"""
        try:
            import tkinter.font as tkFont
            
            # Obtener todas las fuentes disponibles
            available_fonts = list(tkFont.families())
            
            # Filtrar fuentes que no sean símbolos o especiales
            filtered_fonts = []
            for font in available_fonts:
                if not any(skip in font.lower() for skip in ['symbol', 'dingbats', 'wingdings', 'webdings']):
                    filtered_fonts.append(font)
            
            # Ordenar alfabéticamente
            filtered_fonts.sort()
            
            # Crear ventana de selección
            font_window = tk.Toplevel(self.root)
            font_window.title("🔍 Seleccionar Fuente del Sistema")
            font_window.geometry("500x400")
            font_window.configure(bg='#f0f0f0')
            
            # Centrar ventana
            font_window.transient(self.root)
            font_window.grab_set()
            
            # Título
            title_label = tk.Label(
                font_window,
                text="🔍 Fuentes Disponibles en el Sistema:",
                font=("Arial", 12, "bold"),
                bg='#f0f0f0',
                fg='#2c3e50'
            )
            title_label.pack(pady=15)
            
            # Frame para lista y scrollbar
            list_frame = ttk.Frame(font_window)
            list_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
            
            # Lista de fuentes
            font_listbox = tk.Listbox(
                list_frame,
                font=("Consolas", 10),
                selectmode=tk.SINGLE
            )
            font_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            
            # Scrollbar
            scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=font_listbox.yview)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            font_listbox.configure(yscrollcommand=scrollbar.set)
            
            # Llenar lista
            for font in filtered_fonts:
                font_listbox.insert(tk.END, font)
            
            # Botones
            button_frame = ttk.Frame(font_window)
            button_frame.pack(fill=tk.X, padx=20, pady=15)
            
            def select_font():
                selection = font_listbox.curselection()
                if selection:
                    selected_font = font_listbox.get(selection[0])
                    self.selected_font.set(selected_font)
                    font_window.destroy()
                    messagebox.showinfo(
                        "Fuente seleccionada", 
                        f"Fuente seleccionada: {selected_font}"
                    )
                else:
                    messagebox.showwarning("Advertencia", "Por favor selecciona una fuente")
            
            def cancel_selection():
                font_window.destroy()
            
            ttk.Button(
                button_frame,
                text="✅ Seleccionar",
                command=select_font
            ).pack(side=tk.LEFT, padx=(0, 10))
            
            ttk.Button(
                button_frame,
                text="❌ Cancelar",
                command=cancel_selection
            ).pack(side=tk.LEFT)
            
        except Exception as e:
            messagebox.showerror(
                "Error", 
                f"No se pudieron cargar las fuentes del sistema: {str(e)}"
            )
            
    def process_files(self):
        """Procesar todos los archivos seleccionados"""
        if not self.selected_files:
            messagebox.showwarning("Advertencia", "Por favor selecciona al menos un archivo .docx")
            return
            
        if not self.old_image_name.get().strip():
            messagebox.showwarning("Advertencia", "Por favor especifica el nombre de la imagen a reemplazar")
            return
            
        if not self.new_image_path.get().strip():
            messagebox.showwarning("Advertencia", "Por favor selecciona la nueva imagen")
            return
            
        if not os.path.exists(self.new_image_path.get()):
            messagebox.showerror("Error", "La nueva imagen no existe")
            return
            
        # Crear carpeta principal
        if not os.path.exists(self.output_folder):
            os.makedirs(self.output_folder)
            
        # Procesar archivos
        self.progress_bar['maximum'] = len(self.selected_files)
        self.progress_bar['value'] = 0
        
        success_count = 0
        error_count = 0
        processed_files = []
        
        for i, file_path in enumerate(self.selected_files):
            try:
                file_name = Path(file_path).name
                print(f"\n{'='*60}")
                print(f"🔄 PROCESANDO ARCHIVO {i+1}/{len(self.selected_files)}: {file_name}")
                print(f"{'='*60}")
                
                self.progress_var.set(f"Procesando: {file_name}")
                self.root.update()
                
                # Pausa inicial para estabilizar el sistema
                self.safe_delay(0.2, f"Iniciando procesamiento de {file_name}")
                
                # Extraer código del documento original
                code = None
                if self.create_inventory.get():
                    print(f"🔍 Extrayendo código de {file_name}...")
                    code = self.extract_code_from_document(file_path)
                    if code:
                        print(f"✅ Código encontrado: {code}")
                    else:
                        print(f"ℹ️ No se encontró código en {file_name}")
                    self.safe_delay(0.1, "Código extraído")
                
                # Procesar el archivo con más tiempo
                print(f"🔄 Iniciando reemplazo de imagen en {file_name}...")
                if self.replace_image_in_docx(file_path):
                    success_count += 1
                    print(f"✅ {file_name} procesado exitosamente")
                    
                    # Verificar integridad del documento procesado
                    original_path = Path(file_path)
                    modified_path = Path(self.output_folder) / original_path.relative_to(original_path.anchor).parent / f"{original_path.stem}_modificado{original_path.suffix}"
                    
                    if modified_path.exists():
                        print(f"🔍 Verificando integridad del documento procesado...")
                        if self.verify_document_integrity(str(modified_path)):
                            print(f"✅ Integridad confirmada para {file_name}")
                        else:
                            print(f"⚠️ Problemas de integridad detectados en {file_name}")
                    
                    # Agregar información del archivo procesado
                    if self.create_inventory.get():
                        processed_files.append({
                            'original_path': str(file_path),
                            'modified_path': str(modified_path),
                            'code': code
                        })
                else:
                    error_count += 1
                    print(f"❌ Error procesando archivo: {file_name}")
                    
                # Pausa entre archivos para estabilizar el sistema
                self.safe_delay(0.3, f"Completado {file_name}, preparando siguiente archivo...")
                    
            except Exception as e:
                error_count += 1
                file_name = Path(file_path).name
                print(f"❌ Error procesando archivo: {file_name}")
                print(f"   Detalle del error: {str(e)}")
                import traceback
                traceback.print_exc()
                
            self.progress_bar['value'] = i + 1
            self.root.update()
        
        # Pausa final antes de crear inventario
        self.safe_delay(0.5, "Procesamiento completado, preparando inventario...")
        
        # Crear inventario si está activado
        if self.create_inventory.get() and processed_files:
            self.progress_var.set("Creando inventario...")
            self.root.update()
            print(f"\n📋 Creando archivo de inventario...")
            inventory_path = self.create_inventory_file(processed_files)
            self.safe_delay(0.2, "Inventario creado")
            
        # Verificación final de todos los archivos procesados
        if success_count > 0:
            print(f"\n🔍 Verificación final de integridad...")
            self.progress_var.set("Verificando integridad final...")
            self.root.update()
            
            verified_count = 0
            for file_info in processed_files:
                if Path(file_info['modified_path']).exists():
                    if self.verify_document_integrity(file_info['modified_path']):
                        verified_count += 1
                    self.safe_delay(0.05, f"Verificando {Path(file_info['modified_path']).name}")
            
            print(f"✅ Verificación final: {verified_count}/{success_count} archivos verificados correctamente")
            
        # Mostrar resultado
        self.progress_var.set(f"¡Completado! {success_count} exitosos, {error_count} errores")
        
        if success_count > 0:
            message = f"✅ {success_count} archivos procesados exitosamente\n"
            message += f"❌ {error_count} archivos con errores\n\n"
            message += f"Los archivos modificados se guardaron en:\n{os.path.abspath(self.output_folder)}"
            
            if self.create_inventory.get() and processed_files:
                codes_found = len([f for f in processed_files if f['code']])
                message += f"\n\n📋 Inventario creado:\n"
                message += f"🔸 Códigos encontrados: {codes_found}\n"
                message += f"📄 Archivo: {self.inventory_file}"
            
            messagebox.showinfo("Proceso Completado", message)
        else:
            messagebox.showerror(
                "Error", 
                "No se pudo procesar ningún archivo. Revisa los errores en la consola."
            )
            
    def replace_image_in_docx(self, docx_path):
        """Reemplazar imagen específica en un archivo .docx"""
        try:
            # Crear estructura de carpetas
            original_path = Path(docx_path)
            relative_path = original_path.relative_to(original_path.anchor)
            
            # Crear carpeta de destino
            dest_folder = Path(self.output_folder) / relative_path.parent
            dest_folder.mkdir(parents=True, exist_ok=True)
            
            # Nombre del archivo de salida
            dest_file = dest_folder / f"{original_path.stem}_modificado{original_path.suffix}"
            
            # Copiar archivo original
            shutil.copy2(docx_path, dest_file)
            
            # Reemplazar imagen en el archivo copiado
            print(f"🖼️ Iniciando reemplazo de imagen...")
            self.safe_delay(0.2, "Preparando reemplazo de imagen")
            self.replace_image_in_docx_file(dest_file)
            self.safe_delay(0.1, "Imagen reemplazada")
            
            # Estandarizar tamaños si está activado
            print(f"\n🔧 Verificando opciones de procesamiento:")
            print(f"   📏 Estandarizar tamaños: {self.standardize_sizes.get()}")
            print(f"   🎨 Cambiar color: {self.change_title_color.get()}")
            print(f"   🔤 Cambiar tipografía: {self.change_font.get()}")
            
            # Verificar que las opciones estén realmente activadas
            standardize_enabled = self.standardize_sizes.get()
            color_enabled = self.change_title_color.get()
            font_enabled = self.change_font.get()
            
            print(f"   🔍 Estado real de las opciones:")
            print(f"      📏 Estandarizar tamaños (bool): {standardize_enabled}")
            print(f"      🎨 Cambiar color (bool): {color_enabled}")
            print(f"      🔤 Cambiar tipografía (bool): {font_enabled}")
            
            if standardize_enabled:
                print(f"   ✅ Ejecutando estandarización de tamaños...")
                
                # Primero verificar si el documento tiene encabezados/pies de página
                print(f"   🔍 Verificando estructura del documento antes de procesar...")
                has_headers, has_footers = self.check_document_headers_footers(dest_file)
                
                if has_headers or has_footers:
                    self.safe_delay(0.2, "Iniciando estandarización de tamaños")
                    self.standardize_sizes_in_docx(dest_file)
                    self.safe_delay(0.1, "Tamaños estandarizados")
                else:
                    print(f"   ⚠️ El documento NO tiene encabezados ni pies de página definidos")
                    print(f"   💡 Para que funcione la estandarización, el documento debe tener:")
                    print(f"      - Encabezados de página (Insertar > Encabezado)")
                    print(f"      - Pies de página (Insertar > Pie de página)")
            else:
                print(f"   ❌ Estandarización de tamaños NO está activada")
            
            # Cambiar color de títulos si está activado
            if color_enabled:
                print(f"   ✅ Ejecutando cambio de color...")
                self.safe_delay(0.2, "Iniciando cambio de color")
                self.change_title_colors_in_docx(dest_file)
                self.safe_delay(0.1, "Color aplicado")
            else:
                print(f"   ❌ Cambio de color NO está activado")
            
            # Cambiar tipografía si está activado
            if font_enabled:
                print(f"   ✅ Ejecutando cambio de tipografía...")
                self.safe_delay(0.2, "Iniciando cambio de tipografía")
                self.change_font_in_docx(dest_file)
                self.safe_delay(0.1, "Tipografía aplicada")
            else:
                print(f"   ❌ Cambio de tipografía NO está activado")
            
            return True
            
        except Exception as e:
            print(f"Error reemplazando imagen en {docx_path}: {str(e)}")
            return False
            
    def replace_image_in_docx_file(self, docx_file):
        """Reemplazar imagen específica dentro del archivo .docx"""
        try:
            # Crear directorio temporal
            with tempfile.TemporaryDirectory() as temp_dir:
                # Extraer contenido del .docx
                with zipfile.ZipFile(docx_file, 'r') as zip_ref:
                    zip_ref.extractall(temp_dir)
                
                # Buscar y reemplazar la imagen
                media_dir = os.path.join(temp_dir, 'word', 'media')
                if os.path.exists(media_dir):
                    old_image_name = self.old_image_name.get().strip()
                    
                    # Buscar archivo con nombre similar
                    for filename in os.listdir(media_dir):
                        if filename.lower() == old_image_name.lower() or filename.startswith(old_image_name.split('.')[0]):
                            old_image_path = os.path.join(media_dir, filename)
                            
                            # Copiar nueva imagen con el mismo nombre
                            new_image_path = self.new_image_path.get()
                            shutil.copy2(new_image_path, old_image_path)
                            print(f"Imagen reemplazada: {filename}")
                            break
                
                # Recrear el archivo .docx
                with zipfile.ZipFile(docx_file, 'w', zipfile.ZIP_DEFLATED) as zip_ref:
                    for root, dirs, files in os.walk(temp_dir):
                        for file in files:
                            file_path = os.path.join(root, file)
                            arcname = os.path.relpath(file_path, temp_dir)
                            zip_ref.write(file_path, arcname)
                            
        except Exception as e:
            print(f"Error en replace_image_in_docx_file: {str(e)}")
            raise
             
    def standardize_sizes_in_docx(self, docx_file):
        """Estandarizar tamaños de encabezados y pies de página - FORZAR CAMBIO"""
        try:
            print(f"\n🔧 INICIANDO estandarización de tamaños en: {Path(docx_file).name}")
            
            # Abrir el documento
            doc = Document(docx_file)
            
            # Obtener los tamaños seleccionados
            header_size = int(self.header_size.get())
            footer_size = int(self.footer_size.get())
            
            # Importar Pt para los tamaños
            from docx.shared import Pt
            
            # Contador de cambios
            changes_made = 0
            sections_found = 0
            headers_found = 0
            footers_found = 0
            
            print(f"   📏 Configuración: Encabezados={header_size}pt, Pies de página={footer_size}pt")
            
            # Función auxiliar para procesar un run
            def process_header_footer_run(run, target_size, location=""):
                nonlocal changes_made
                if not run.text.strip():  # Solo si hay texto
                    return
                
                old_size = "desconocido"
                if hasattr(run.font, 'size') and run.font.size is not None:
                    try:
                        if hasattr(run.font.size, 'pt'):
                            old_size = f"{run.font.size.pt}pt"
                        else:
                            old_size = f"{run.font.size.emu / 12700:.1f}pt"
                    except:
                        old_size = "error"
                
                # FORZAR el cambio sin verificar si es diferente
                run.font.size = Pt(target_size)
                changes_made += 1
                print(f"   ✅ {location} FORZADO: '{run.text[:30]}...' ({old_size} → {target_size}pt)")
            
            # FORZAR estandarización de encabezados y pies de página - CAMBIAR TODOS SIN EXCEPCIÓN
            print(f"   🔍 Analizando estructura del documento...")
            print(f"   📄 Total de secciones encontradas: {len(doc.sections)}")
            
            for section_idx, section in enumerate(doc.sections):
                sections_found += 1
                print(f"   🔍 Procesando sección {section_idx + 1}...")
                self.safe_delay(0.05, "Procesando sección")
                
                # Procesar encabezados
                if hasattr(section, 'header') and section.header is not None:
                    headers_found += 1
                    print(f"   📄 Procesando encabezados de sección {section_idx + 1}...")
                    print(f"      📝 Párrafos en encabezado: {len(section.header.paragraphs)}")
                    
                    for paragraph_idx, paragraph in enumerate(section.header.paragraphs):
                        print(f"      📝 Párrafo {paragraph_idx + 1}: '{paragraph.text[:50]}...'")
                        print(f"      📝 Runs en párrafo: {len(paragraph.runs)}")
                        
                        for run_idx, run in enumerate(paragraph.runs):
                            print(f"      🔍 Run {run_idx + 1}: '{run.text[:30]}...'")
                            process_header_footer_run(run, header_size, f"Encabezado sección {section_idx + 1}, párrafo {paragraph_idx + 1}, run {run_idx + 1}")
                else:
                    print(f"   ❌ Sección {section_idx + 1} NO tiene encabezado")
                
                # Procesar pies de página
                if hasattr(section, 'footer') and section.footer is not None:
                    footers_found += 1
                    print(f"   📄 Procesando pies de página de sección {section_idx + 1}...")
                    print(f"      📝 Párrafos en pie de página: {len(section.footer.paragraphs)}")
                    
                    for paragraph_idx, paragraph in enumerate(section.footer.paragraphs):
                        print(f"      📝 Párrafo {paragraph_idx + 1}: '{paragraph.text[:50]}...'")
                        print(f"      📝 Runs en párrafo: {len(paragraph.runs)}")
                        
                        for run_idx, run in enumerate(paragraph.runs):
                            print(f"      🔍 Run {run_idx + 1}: '{run.text[:30]}...'")
                            process_header_footer_run(run, footer_size, f"Pie de página sección {section_idx + 1}, párrafo {paragraph_idx + 1}, run {run_idx + 1}")
                else:
                    print(f"   ❌ Sección {section_idx + 1} NO tiene pie de página")
            
            # Resumen detallado
            print(f"\n📊 RESUMEN DE ANÁLISIS:")
            print(f"   📄 Secciones encontradas: {sections_found}")
            print(f"   📄 Encabezados encontrados: {headers_found}")
            print(f"   📄 Pies de página encontrados: {footers_found}")
            print(f"   ✅ Cambios realizados: {changes_made}")
            
            # Guardar el documento
            print(f"💾 Guardando documento con cambios de tamaño...")
            doc.save(docx_file)
            self.safe_delay(0.1, "Documento guardado")
            
            if changes_made > 0:
                print(f"✅ Tamaños FORZADOS en {changes_made} elementos de encabezados y pies de página")
            else:
                print("ℹ️ No se encontraron encabezados o pies de página para estandarizar")
                print("💡 Posibles causas:")
                print("   - El documento no tiene encabezados/pies de página definidos")
                print("   - Los encabezados/pies de página están vacíos")
                print("   - El documento usa un formato especial de encabezados")
                
        except Exception as e:
            print(f"❌ Error estandarizando tamaños: {str(e)}")
            import traceback
            traceback.print_exc()
            # No lanzar excepción para no interrumpir el proceso principal
             
    def change_title_colors_in_docx(self, docx_file):
        """Cambiar color y estandarizar tamaño de texto con tamaño 11-15"""
        try:
            print(f"\n🎨 INICIANDO cambio de color y tamaño en: {Path(docx_file).name}")
            
            # Abrir el documento
            doc = Document(docx_file)
            
            # Convertir color hex a RGB
            hex_color = self.title_color.get().lstrip('#')
            rgb_color = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
            
            # Importar RGBColor y Pt para el color y tamaño
            from docx.shared import RGBColor, Pt
            color_obj = RGBColor(rgb_color[0], rgb_color[1], rgb_color[2])
            
            print(f"   🎨 Color seleccionado: {self.title_color.get()} (RGB: {rgb_color})")
            
            # Contador de cambios
            changes_made = 0
            
            # CAMBIAR TODO EL TEXTO CON TAMAÑO 11-15
            print(f"   🔍 Buscando texto con tamaño 11-15...")
            
            # Función auxiliar para procesar un run - MEJORADA
            def process_run(run, location=""):
                nonlocal changes_made
                if not run.text.strip():  # Solo procesar runs con texto
                    return
                
                # Solo mostrar logging detallado para los primeros elementos
                if changes_made < 5:
                    print(f"   🔍 Analizando run en {location}: '{run.text[:20]}...'")
                
                # Verificar si tiene atributo de tamaño
                if not hasattr(run.font, 'size'):
                    if changes_made < 5:
                        print(f"      ❌ No tiene atributo size")
                    return
                
                if run.font.size is None:
                    if changes_made < 5:
                        print(f"      ❌ run.font.size es None")
                    return
                
                try:
                    # Obtener el tamaño de fuente con manejo más robusto
                    font_size = None
                    if hasattr(run.font.size, 'pt'):
                        font_size = run.font.size.pt
                        if changes_made < 5:
                            print(f"      📏 Tamaño en pt: {font_size}")
                    elif hasattr(run.font.size, 'emu'):
                        # Convertir desde EMU si es necesario
                        font_size = run.font.size.emu / 12700
                        if changes_made < 5:
                            print(f"      📏 Tamaño convertido desde EMU: {font_size}")
                    else:
                        # Intentar obtener el tamaño como valor directo
                        try:
                            font_size = float(run.font.size)
                            if changes_made < 5:
                                print(f"      📏 Tamaño como valor directo: {font_size}")
                        except:
                            if changes_made < 5:
                                print(f"      ❌ No se pudo obtener el tamaño de fuente")
                            return
                    
                    # Redondear el tamaño para evitar problemas de precisión
                    if font_size is not None:
                        font_size = round(font_size, 1)
                        if changes_made < 5:
                            print(f"      📏 Tamaño redondeado: {font_size}")
                    
                    # Si el tamaño está en el rango 11-15, cambiar el color y estandarizar a 12
                    if font_size is not None and 11 <= font_size <= 15:
                        if changes_made < 5:
                            print(f"      🎯 Tamaño {font_size} está en rango 11-15, aplicando cambios...")
                        
                        # FORZAR la aplicación del color
                        run.font.color.rgb = color_obj
                        
                        # Verificar que el color se aplicó correctamente
                        if hasattr(run.font.color, 'rgb') and run.font.color.rgb is not None:
                            applied_color = run.font.color.rgb
                            if changes_made < 5:
                                print(f"      🎨 Color aplicado: RGB({applied_color})")
                        else:
                            if changes_made < 5:
                                print(f"      ⚠️ No se pudo verificar el color aplicado")
                        
                        # Si el tamaño es mayor a 12, cambiarlo a 12
                        if font_size > 12:
                            run.font.size = Pt(12)
                            print(f"   ✅ Cambiado: '{run.text[:30]}...' (tamaño {font_size}→12, color aplicado)")
                        else:
                            print(f"   ✅ Cambiado: '{run.text[:30]}...' (tamaño {font_size}, color aplicado)")
                        changes_made += 1
                    else:
                        if changes_made < 5:
                            print(f"      ❌ Tamaño {font_size} NO está en rango 11-15")
                except Exception as e:
                    if changes_made < 5:
                        print(f"   ⚠️ Error procesando run: {str(e)}")
                    return
            
            # Recorrer TODOS los elementos del documento
            print(f"   🔍 Procesando TODOS los elementos del documento...")
            
            # 1. Párrafos del documento principal
            print(f"   📄 Procesando párrafos del documento principal...")
            for i, paragraph in enumerate(doc.paragraphs):
                for run in paragraph.runs:
                    if changes_made % 10 == 0:
                        self.safe_delay(0.01, f"Procesando elemento {changes_made}")
                    process_run(run, f"párrafo principal {i+1}")
            
            # 2. Encabezados y pies de página
            print(f"   📄 Procesando encabezados y pies de página...")
            for section_idx, section in enumerate(doc.sections):
                # Encabezados
                if hasattr(section, 'header') and section.header is not None:
                    for para_idx, paragraph in enumerate(section.header.paragraphs):
                        for run in paragraph.runs:
                            process_run(run, f"encabezado sección {section_idx+1}, párrafo {para_idx+1}")
                
                # Pies de página
                if hasattr(section, 'footer') and section.footer is not None:
                    for para_idx, paragraph in enumerate(section.footer.paragraphs):
                        for run in paragraph.runs:
                            process_run(run, f"pie de página sección {section_idx+1}, párrafo {para_idx+1}")
            
            # 3. Tablas
            print(f"   📄 Procesando tablas...")
            for table_idx, table in enumerate(doc.tables):
                for row_idx, row in enumerate(table.rows):
                    for cell_idx, cell in enumerate(row.cells):
                        for para_idx, paragraph in enumerate(cell.paragraphs):
                            for run in paragraph.runs:
                                process_run(run, f"tabla {table_idx+1}, celda ({row_idx+1},{cell_idx+1}), párrafo {para_idx+1}")
            
            # 4. Texto en formas y otros elementos
            print(f"   📄 Procesando otros elementos...")
            for shape in doc.inline_shapes:
                if hasattr(shape, 'text_frame') and shape.text_frame is not None:
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            process_run(run, f"forma inline")
            
            # 5. Elementos de dibujo
            for shape in doc.part.inline_shapes:
                if hasattr(shape, 'text_frame') and shape.text_frame is not None:
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            process_run(run, f"dibujo inline")
            
            # Guardar el documento
            print(f"💾 Guardando documento con cambios...")
            doc.save(docx_file)
            self.safe_delay(0.1, "Documento guardado")
            
            # Resumen final detallado
            print(f"\n📊 RESUMEN DE CAMBIO DE COLOR:")
            print(f"   🎨 Color aplicado: {self.title_color.get()} (RGB: {rgb_color})")
            print(f"   ✅ Elementos modificados: {changes_made}")
            
            if changes_made > 0:
                print(f"   📝 Se procesaron TODOS los elementos del documento:")
                print(f"      - Párrafos del documento principal")
                print(f"      - Encabezados y pies de página")
                print(f"      - Tablas y celdas")
                print(f"      - Formas y elementos de dibujo")
                print(f"   🎯 Solo se modificaron elementos con tamaño de fuente 11-15pt")
            else:
                print("   ⚠️ No se encontró texto con tamaño 11-15 para cambiar")
                print("   💡 Posibles causas:")
                print("      - El documento no tiene texto con tamaño 11-15pt")
                print("      - El texto está en un formato especial")
                print("      - Los tamaños están definidos de manera diferente")
                
        except Exception as e:
            print(f"❌ Error cambiando color y tamaño: {str(e)}")
            import traceback
            traceback.print_exc()
            # No lanzar excepción para no interrumpir el proceso principal
            
    def change_font_in_docx(self, docx_file):
        """Cambiar tipografía de todo el documento"""
        try:
            # Abrir el documento
            doc = Document(docx_file)
            
            # Obtener la fuente seleccionada
            selected_font = self.selected_font.get()
            
            # Contador de cambios
            changes_made = 0
            
            # Cambiar fuente en todos los párrafos
            for paragraph in doc.paragraphs:
                for run in paragraph.runs:
                    if run.font.name != selected_font:
                        run.font.name = selected_font
                        changes_made += 1
            
            # Cambiar fuente en tablas
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                if run.font.name != selected_font:
                                    run.font.name = selected_font
                                    changes_made += 1
            
            # Cambiar fuente en encabezados y pies de página
            for section in doc.sections:
                # Encabezados
                if section.header.paragraphs:
                    for paragraph in section.header.paragraphs:
                        for run in paragraph.runs:
                            if run.font.name != selected_font:
                                run.font.name = selected_font
                                changes_made += 1
                
                # Pies de página
                if section.footer.paragraphs:
                    for paragraph in section.footer.paragraphs:
                        for run in paragraph.runs:
                            if run.font.name != selected_font:
                                run.font.name = selected_font
                                changes_made += 1
            
            # Guardar el documento
            doc.save(docx_file)
            
            if changes_made > 0:
                print(f"✅ Tipografía cambiada a '{selected_font}' en {changes_made} elementos")
            else:
                print(f"ℹ️ No se encontraron elementos para cambiar a '{selected_font}'")
                
        except Exception as e:
            print(f"❌ Error cambiando tipografía: {str(e)}")
            # No lanzar excepción para no interrumpir el proceso principal
            
    def extract_code_from_document(self, docx_file):
        """Extraer código del documento (formato: VIAMTEK-XX-XX-XXX)"""
        try:
            doc = Document(docx_file)
            
            # Buscar en los primeros párrafos (encabezado)
            search_texts = []
            
            # Agregar texto de los primeros 10 párrafos
            for i, paragraph in enumerate(doc.paragraphs[:10]):
                if paragraph.text.strip():
                    search_texts.append(paragraph.text)
            
            # Buscar en encabezados si existen
            for section in doc.sections:
                if section.header.paragraphs:
                    for paragraph in section.header.paragraphs:
                        if paragraph.text.strip():
                            search_texts.append(paragraph.text)
            
            # Buscar el patrón de código
            import re
            pattern = r'VIAMTEK-[A-Z]{2}-[A-Z]{2}-\d{3}'
            
            for text in search_texts:
                match = re.search(pattern, text)
                if match:
                    return match.group()
            
            return None
            
        except Exception as e:
            print(f"Error extrayendo código de {docx_file}: {str(e)}")
            return None
            
    def create_inventory_file(self, processed_files):
        """Crear archivo de inventario con los códigos extraídos"""
        try:
            inventory_path = os.path.join(self.output_folder, self.inventory_file)
            
            with open(inventory_path, 'w', encoding='utf-8') as f:
                f.write("📋 INVENTARIO DE CÓDIGOS VIAMTEK\n")
                f.write("=" * 50 + "\n")
                f.write(f"Fecha: {self.get_current_datetime()}\n")
                f.write(f"Total procesados: {len(processed_files)}\n\n")
                
                # Agrupar por carpetas
                folders_dict = {}
                no_code_files = []
                
                for file_info in processed_files:
                    file_path = file_info['original_path']
                    code = file_info['code']
                    folder_path = Path(file_info['modified_path']).parent
                    folder_name = folder_path.name
                    
                    if code:
                        if folder_name not in folders_dict:
                            folders_dict[folder_name] = []
                        folders_dict[folder_name].append(code)
                    else:
                        no_code_files.append(file_info)
                
                # Escribir códigos organizados por carpetas
                if folders_dict:
                    for folder_name in sorted(folders_dict.keys()):
                        f.write(f"📂 CARPETA: {folder_name}\n")
                        f.write("-" * 30 + "\n")
                        
                        # Contar códigos únicos en esta carpeta
                        unique_codes = list(set(folders_dict[folder_name]))
                        for code in sorted(unique_codes):
                            count = folders_dict[folder_name].count(code)
                            f.write(f"🔸 {code} ({count} archivos)\n")
                        
                        f.write("\n")
                
                # Escribir archivos sin códigos
                if no_code_files:
                    f.write("❓ ARCHIVOS SIN CÓDIGO:\n")
                    f.write("-" * 30 + "\n")
                    
                    for file_info in no_code_files:
                        file_name = Path(file_info['original_path']).name
                        folder_name = Path(file_info['modified_path']).parent.name
                        f.write(f"📄 {file_name} (carpeta: {folder_name})\n")
                    
                    f.write("\n")
                
                # Resumen final
                f.write("=" * 50 + "\n")
                f.write("📊 RESUMEN\n")
                f.write("=" * 50 + "\n")
                f.write(f"📁 Carpetas procesadas: {len(folders_dict)}\n")
                f.write(f"🔸 Códigos únicos: {len(set([code for codes in folders_dict.values() for code in codes]))}\n")
                f.write(f"❓ Sin código: {len(no_code_files)}\n")
                f.write(f"📄 Total archivos: {len(processed_files)}\n")
            
            print(f"✅ Inventario simplificado creado: {inventory_path}")
            return inventory_path
            
        except Exception as e:
            print(f"❌ Error creando inventario: {str(e)}")
            return None
            
    def get_current_datetime(self):
        """Obtener fecha y hora actual formateada"""
        from datetime import datetime
        return datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    
    def safe_delay(self, seconds=0.1, message=""):
        """Pausa segura con mensaje opcional"""
        if message:
            print(f"⏳ {message}")
        time.sleep(seconds)
    
    def verify_document_integrity(self, docx_file):
        """Verificar la integridad del documento después de modificaciones"""
        try:
            print(f"🔍 Verificando integridad del documento: {Path(docx_file).name}")
            doc = Document(docx_file)
            
            # Verificar que el documento se puede abrir y tiene contenido
            if len(doc.paragraphs) == 0 and len(doc.tables) == 0:
                print(f"⚠️ Advertencia: Documento {Path(docx_file).name} parece estar vacío")
                return False
            
            # Verificar que se puede guardar
            doc.save(docx_file)
            print(f"✅ Integridad verificada: {Path(docx_file).name}")
            return True
            
        except Exception as e:
            print(f"❌ Error verificando integridad: {str(e)}")
            return False
    
    def check_document_headers_footers(self, docx_file):
        """Verificar si un documento tiene encabezados y pies de página"""
        try:
            doc = Document(docx_file)
            file_name = Path(docx_file).name
            
            print(f"\n🔍 ANALIZANDO ESTRUCTURA DE ENCABEZADOS/PIES DE PÁGINA: {file_name}")
            print(f"   📄 Total de secciones: {len(doc.sections)}")
            
            has_headers = False
            has_footers = False
            header_content = []
            footer_content = []
            
            for section_idx, section in enumerate(doc.sections):
                print(f"   🔍 Sección {section_idx + 1}:")
                
                # Verificar encabezados
                if hasattr(section, 'header') and section.header is not None:
                    has_headers = True
                    print(f"      ✅ Tiene encabezado")
                    print(f"      📝 Párrafos en encabezado: {len(section.header.paragraphs)}")
                    
                    for para_idx, paragraph in enumerate(section.header.paragraphs):
                        if paragraph.text.strip():
                            header_content.append(paragraph.text.strip())
                            print(f"      📝 Párrafo {para_idx + 1}: '{paragraph.text[:50]}...'")
                        else:
                            print(f"      📝 Párrafo {para_idx + 1}: (vacío)")
                else:
                    print(f"      ❌ NO tiene encabezado")
                
                # Verificar pies de página
                if hasattr(section, 'footer') and section.footer is not None:
                    has_footers = True
                    print(f"      ✅ Tiene pie de página")
                    print(f"      📝 Párrafos en pie de página: {len(section.footer.paragraphs)}")
                    
                    for para_idx, paragraph in enumerate(section.footer.paragraphs):
                        if paragraph.text.strip():
                            footer_content.append(paragraph.text.strip())
                            print(f"      📝 Párrafo {para_idx + 1}: '{paragraph.text[:50]}...'")
                        else:
                            print(f"      📝 Párrafo {para_idx + 1}: (vacío)")
                else:
                    print(f"      ❌ NO tiene pie de página")
            
            # Resumen
            print(f"\n📊 RESUMEN PARA {file_name}:")
            print(f"   📄 Encabezados: {'✅ SÍ' if has_headers else '❌ NO'}")
            print(f"   📄 Pies de página: {'✅ SÍ' if has_footers else '❌ NO'}")
            
            if has_headers:
                print(f"   📝 Contenido de encabezados: {len(header_content)} elementos")
                for i, content in enumerate(header_content[:3]):  # Mostrar solo los primeros 3
                    print(f"      {i+1}. '{content[:50]}...'")
            
            if has_footers:
                print(f"   📝 Contenido de pies de página: {len(footer_content)} elementos")
                for i, content in enumerate(footer_content[:3]):  # Mostrar solo los primeros 3
                    print(f"      {i+1}. '{content[:50]}...'")
            
            return has_headers, has_footers
            
        except Exception as e:
            print(f"❌ Error analizando estructura: {str(e)}")
            return False, False

def main():
    root = tk.Tk()
    app = ImeditApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
