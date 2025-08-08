# 🔥 IMEDIT - Editor de Imágenes en Documentos Word

Una aplicación con interfaz gráfica que te permite reemplazar imágenes específicas en múltiples archivos .docx de manera fácil y rápida.

## ✨ Características

- 🖥️ **Interfaz gráfica amigable** con tkinter
- 📁 **Selección múltiple** de archivos .docx
- 🖼️ **Reemplazo de imágenes** específicas por nuevas
- 🎨 **Cambio de color** de títulos y subtítulos
- 📋 **Inventario automático** de códigos de documentos
- 📂 **Preservación de estructura** de carpetas original
- 🚀 **Procesamiento en lote** con barra de progreso
- ✅ **Validación de archivos** y manejo de errores

## 🛠️ Instalación

### **Opción 1: Instalación Automática (Recomendada)**

1. **Ejecutar el instalador automático**:
   ```bash
   # En PowerShell:
   .\install_python.ps1
   
   # O en CMD:
   install_python.bat
   ```

### **Opción 2: Instalación Manual**

1. **Descargar Python** desde: https://www.python.org/downloads/
   - ✅ **IMPORTANTE**: Marcar "Add Python to PATH" durante la instalación
2. **Instalar dependencias**:
   ```bash
   python -m pip install -r requirements.txt
   ```

## 🚀 Uso

1. **Ejecutar la aplicación**:
   ```bash
   python Imedit.py
   ```

2. **Seleccionar archivos**:
   - **Opción A**: Haz clic en "📂 Seleccionar Archivos" para elegir archivos individuales
   - **Opción B**: Haz clic en "📁 Seleccionar Carpeta" para procesar todos los .docx de una carpeta completa
   - Puedes combinar ambas opciones

3. **Configurar imagen**:
   - **Opción A**: Escribe manualmente el nombre de la imagen a reemplazar (ej: "image1.png")
   - **Opción B**: Haz clic en "🔍 Buscar en Archivo" para ver y seleccionar las imágenes disponibles
   - Haz clic en "📷 Buscar Imagen" para seleccionar la nueva imagen

4. **Configurar color de títulos** (Opcional):
   - Marca la casilla "Cambiar color de títulos y subtítulos"
   - Haz clic en "🎨 Seleccionar Color" para elegir el color deseado
   - Solo afecta a títulos y subtítulos (Title, Heading 1-9)

5. **Configurar inventario** (Opcional):
   - Marca la casilla "Crear inventario de códigos de documentos"
   - Se extraerán códigos como "VIAMTEK-CA-MC-002" del encabezado
   - Se creará un archivo `VIAMTEK-INVENTARIO.txt` con la lista completa

6. **Procesar**:
   - Haz clic en "🚀 PROCESAR ARCHIVOS"
   - Los archivos modificados se guardarán en la carpeta `VIAMTEK-MODIFICATED`

## 📁 Estructura de Salida

```
VIAMTEK-MODIFICATED/
├── Carpeta1/
│   ├── documento1_modificado.docx
│   └── documento2_modificado.docx
├── Carpeta2/
│   └── documento3_modificado.docx
├── VIAMTEK-INVENTARIO.txt
└── ...
```

### 📋 Archivo de Inventario

El archivo `VIAMTEK-INVENTARIO.txt` contiene:
- 📅 Fecha y hora de generación
- 📊 Resumen de documentos procesados
- 🔸 Códigos encontrados agrupados
- 📄 Lista detallada de archivos por código
- 📂 Ubicación de archivos modificados
- ❓ Documentos sin códigos identificados

## 🔧 Funcionamiento Técnico

1. **Detección de rutas**: La app detecta automáticamente la estructura de carpetas original
2. **Copia segura**: Crea copias modificadas sin afectar los archivos originales
3. **Reemplazo de imágenes**: Busca y reemplaza imágenes específicas dentro de los archivos .docx
4. **Cambio de color**: Modifica el color de títulos y subtítulos manteniendo tipografía y tamaño
5. **Extracción de códigos**: Busca códigos VIAMTEK-XX-XX-XXX en encabezados y primeros párrafos
6. **Preservación de formato**: Mantiene todo el formato y contenido original del documento

## ⚠️ Notas Importantes

- Los archivos originales **NO se modifican**
- La app busca imágenes por nombre (exacto o similar)
- Soporta formatos: PNG, JPG, JPEG, GIF, BMP
- Requiere permisos de escritura en el directorio de trabajo

## 🐛 Solución de Problemas

- **Error de dependencias**: Ejecuta `pip install -r requirements.txt`
- **Archivo no encontrado**: Verifica que la imagen existe y el nombre es correcto
- **Error de permisos**: Asegúrate de tener permisos de escritura en la carpeta

## 📝 Licencia

Este proyecto es de uso libre para fines educativos y comerciales. 