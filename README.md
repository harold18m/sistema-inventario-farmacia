# Sistema de Control de Inventarios para Farmacia

Este programa permite gestionar el inventario de una farmacia pequeña, registrando entradas y salidas de productos, mostrando el inventario actual y generando reportes en Excel.

## Características

- Registro de entrada de productos (aumenta existencias)
- Registro de salida de productos (disminuye existencias)
- Visualización del inventario actual
- Generación de reportes en Excel
- Validaciones para evitar errores (cantidades negativas, límites de productos)
- Interfaz gráfica intuitiva con Tkinter

## Requisitos

- Python 3.6 o superior
- Biblioteca openpyxl (para manejo de archivos Excel)
- Tkinter (para la interfaz gráfica)

## Instalación en Windows

1. **Instalar Python**:
   - Descarga Python desde [python.org](https://www.python.org/downloads/windows/)
   - Durante la instalación, asegúrate de marcar la opción "Add Python to PATH"
   - Completa la instalación siguiendo las instrucciones del instalador

2. **Crear un entorno virtual** (recomendado):
   - Abre el Símbolo del sistema (CMD) o PowerShell
   - Descarga el proyecto:
     ```
     git clone https://github.com/harold18m/sistema-inventario-farmacia.git
     ```
   - Navega hasta la carpeta del proyecto:
     ```
     cd sistema-inventario-farmacia
     ```
   - Crea un entorno virtual:
     ```
     python -m venv venv
     ```
   - Activa el entorno virtual:
     ```
     venv\Scripts\activate
     ```

3. **Instalar dependencias**:
   - Con el entorno virtual activado, instala las dependencias:
     ```
     pip install openpyxl
     ```
   - Tkinter viene incluido con la instalación estándar de Python en Windows

## Ejecución

1. Asegúrate de tener el entorno virtual activado:
   ```
   venv\Scripts\activate
   ```

2. Ejecuta el programa:
   ```
   python sistema_inventario_farmacia.py
   ```

3. Se abrirá la ventana principal del sistema de inventario, desde donde podrás:
   - Registrar entradas de productos
   - Registrar salidas de productos
   - Visualizar el inventario actual
   - Generar reportes

## Limitaciones

- Máximo 300 productos diferentes
- Máximo 10,000 unidades por producto

## Estructura del proyecto

- `sistema_inventario_farmacia.py`: Archivo principal del programa
- `inventario.xlsx`: Base de datos en formato Excel (se crea automáticamente si no existe)
- `README.md`: Este archivo de documentación

## Notas adicionales

- Si el archivo Excel no existe, el programa lo creará automáticamente
- Los datos se guardan inmediatamente después de cada operación
- El programa valida que no se registren salidas de productos inexistentes o en cantidades mayores a las disponibles