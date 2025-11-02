# Importación de librerías necesarias
import os
import openpyxl
from openpyxl import Workbook
from datetime import datetime

# Constantes del programa
ARCHIVO_EXCEL = "inventario.xlsx"
MAX_PRODUCTOS = 300
MAX_UNIDADES_POR_PRODUCTO = 10000

def verificar_archivo_excel():
    """
    Verifica si el archivo Excel existe, y si no, lo crea con las columnas necesarias.
    """
    if not os.path.exists(ARCHIVO_EXCEL):
        # Crear un nuevo libro de Excel
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Inventario"
        
        # Añadir encabezados
        hoja['A1'] = "Producto"
        hoja['B1'] = "Cantidad"
        
        # Guardar el archivo
        libro.save(ARCHIVO_EXCEL)
        print(f"Archivo {ARCHIVO_EXCEL} creado correctamente.")
    else:
        print(f"Archivo {ARCHIVO_EXCEL} ya existe.")

def obtener_inventario():
    """
    Lee el archivo Excel y devuelve un diccionario con los productos y sus cantidades.
    
    Returns:
        dict: Diccionario con productos como claves y cantidades como valores.
    """
    verificar_archivo_excel()
    inventario = {}
    
    # Abrir el archivo Excel
    libro = openpyxl.load_workbook(ARCHIVO_EXCEL)
    hoja = libro.active
    
    # Leer datos desde la fila 2 (después de los encabezados)
    for fila in range(2, hoja.max_row + 1):
        producto = hoja.cell(row=fila, column=1).value
        cantidad = hoja.cell(row=fila, column=2).value
        
        if producto and cantidad is not None:
            inventario[producto] = int(cantidad)
    
    return inventario

def guardar_en_excel(inventario):
    """
    Guarda el inventario actualizado en el archivo Excel.
    
    Args:
        inventario (dict): Diccionario con productos y cantidades.
    """
    # Crear un nuevo libro y hoja
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Inventario"
    
    # Añadir encabezados
    hoja['A1'] = "Producto"
    hoja['B1'] = "Cantidad"
    
    # Añadir datos del inventario
    fila = 2
    for producto, cantidad in inventario.items():
        hoja.cell(row=fila, column=1, value=producto)
        hoja.cell(row=fila, column=2, value=cantidad)
        fila += 1
    
    # Guardar el archivo
    libro.save(ARCHIVO_EXCEL)
    print("Inventario guardado correctamente en Excel.")

def limpiar_pantalla():
    """
    Limpia la pantalla de la consola.
    """
    os.system('clear' if os.name != 'nt' else 'cls')

def pausar():
    """
    Pausa la ejecución hasta que el usuario presione Enter.
    """
    input("\nPresione Enter para continuar...")

def registrar_entrada():
    """
    Registra la entrada de productos al inventario.
    
    Returns:
        bool: True si la operación fue exitosa, False en caso contrario.
    """
    limpiar_pantalla()
    print("=" * 50)
    print("REGISTRAR ENTRADA DE PRODUCTOS")
    print("=" * 50)
    
    # Solicitar nombre del producto
    producto = input("\nIngrese el nombre del producto: ").strip()
    
    if not producto:
        print("\n❌ Error: Debe ingresar un nombre de producto.")
        pausar()
        return False
    
    # Solicitar cantidad
    cantidad_str = input("Ingrese la cantidad: ").strip()
    
    # Validar cantidad
    try:
        cantidad = int(cantidad_str)
        if cantidad <= 0:
            print("\n❌ Error: La cantidad debe ser un número positivo.")
            pausar()
            return False
    except ValueError:
        print("\n❌ Error: La cantidad debe ser un número entero.")
        pausar()
        return False
    
    # Obtener inventario actual
    inventario = obtener_inventario()
    
    # Verificar límite de productos
    if producto not in inventario and len(inventario) >= MAX_PRODUCTOS:
        print(f"\n❌ Error: No se pueden registrar más de {MAX_PRODUCTOS} productos diferentes.")
        pausar()
        return False
    
    # Actualizar o añadir producto
    nueva_cantidad = inventario.get(producto, 0) + cantidad
    
    # Verificar límite de unidades por producto
    if nueva_cantidad > MAX_UNIDADES_POR_PRODUCTO:
        print(f"\n❌ Error: No se pueden tener más de {MAX_UNIDADES_POR_PRODUCTO} unidades por producto.")
        pausar()
        return False
    
    # Actualizar inventario
    inventario[producto] = nueva_cantidad
    
    # Guardar cambios
    guardar_en_excel(inventario)
    
    print(f"\n✓ Éxito: Se han registrado {cantidad} unidades de '{producto}'.")
    pausar()
    
    return True

def registrar_salida():
    """
    Registra la salida de productos del inventario.
    
    Returns:
        bool: True si la operación fue exitosa, False en caso contrario.
    """
    limpiar_pantalla()
    print("=" * 50)
    print("REGISTRAR SALIDA DE PRODUCTOS")
    print("=" * 50)
    
    # Solicitar nombre del producto
    producto = input("\nIngrese el nombre del producto: ").strip()
    
    if not producto:
        print("\n❌ Error: Debe ingresar un nombre de producto.")
        pausar()
        return False
    
    # Solicitar cantidad
    cantidad_str = input("Ingrese la cantidad: ").strip()
    
    # Validar cantidad
    try:
        cantidad = int(cantidad_str)
        if cantidad <= 0:
            print("\n❌ Error: La cantidad debe ser un número positivo.")
            pausar()
            return False
    except ValueError:
        print("\n❌ Error: La cantidad debe ser un número entero.")
        pausar()
        return False
    
    # Obtener inventario actual
    inventario = obtener_inventario()
    
    # Verificar si el producto existe
    if producto not in inventario:
        print(f"\n❌ Error: El producto '{producto}' no existe en el inventario.")
        pausar()
        return False
    
    # Verificar si hay suficiente cantidad
    if inventario[producto] < cantidad:
        print(f"\n❌ Error: No hay suficientes unidades de '{producto}'. Disponibles: {inventario[producto]}")
        pausar()
        return False
    
    # Actualizar inventario
    inventario[producto] -= cantidad
    
    # Si la cantidad llega a cero, preguntar si eliminar el producto
    if inventario[producto] == 0:
        respuesta = input(f"\nEl producto '{producto}' ha quedado con 0 unidades. ¿Desea eliminarlo del inventario? (s/n): ").strip().lower()
        if respuesta == 's':
            del inventario[producto]
    
    # Guardar cambios
    guardar_en_excel(inventario)
    
    print(f"\n✓ Éxito: Se ha registrado la salida de {cantidad} unidades de '{producto}'.")
    pausar()
    
    return True

def mostrar_inventario():
    """
    Muestra el inventario actual en la consola.
    """
    limpiar_pantalla()
    
    # Obtener inventario actual
    inventario = obtener_inventario()
    
    print("=" * 70)
    print("INVENTARIO ACTUAL")
    print("=" * 70)
    
    if not inventario:
        print("\n⚠ El inventario está vacío.")
    else:
        print(f"\n{'PRODUCTO':<40} {'CANTIDAD':>15}")
        print("-" * 70)
        
        for producto, cantidad in sorted(inventario.items()):
            print(f"{producto:<40} {cantidad:>15}")
        
        print("-" * 70)
        print(f"\nTotal de productos diferentes: {len(inventario)}")
    
    pausar()

def generar_reporte():
    """
    Genera un reporte del inventario actual en un archivo Excel.
    """
    try:
        # Obtener inventario actual
        inventario = obtener_inventario()
        
        # Nombre del archivo de reporte
        fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_archivo = f"reporte_inventario_{fecha_actual}.xlsx"
        
        # Crear un nuevo libro y hoja
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Reporte de Inventario"
        
        # Añadir encabezados con formato
        hoja['A1'] = "Producto"
        hoja['B1'] = "Cantidad"
        
        # Añadir datos del inventario
        fila = 2
        for producto, cantidad in inventario.items():
            hoja.cell(row=fila, column=1, value=producto)
            hoja.cell(row=fila, column=2, value=cantidad)
            fila += 1
        
        # Añadir información adicional
        hoja.cell(row=fila + 1, column=1, value="Fecha de generación:")
        hoja.cell(row=fila + 1, column=2, value=datetime.now().strftime("%d/%m/%Y %H:%M:%S"))
        
        hoja.cell(row=fila + 2, column=1, value="Total de productos:")
        hoja.cell(row=fila + 2, column=2, value=len(inventario))
        
        # Guardar el archivo
        libro.save(nombre_archivo)
        
        print(f"\n✓ Éxito: Reporte generado correctamente: {nombre_archivo}")
        pausar()
        return True
    except Exception as e:
        print(f"\n❌ Error al generar el reporte: {str(e)}")
        pausar()
        return False

def mostrar_menu():
    """
    Muestra el menú principal del sistema.
    """
    limpiar_pantalla()
    print("=" * 70)
    print(" " * 15 + "SISTEMA DE CONTROL DE INVENTARIOS")
    print(" " * 25 + "FARMACIA")
    print("=" * 70)
    print("\nMENÚ PRINCIPAL:")
    print("\n1. Registrar Entrada de Productos")
    print("2. Registrar Salida de Productos")
    print("3. Mostrar Inventario Actual")
    print("4. Generar Reporte en Excel")
    print("5. Salir")
    print("\n" + "-" * 70)

def main():
    """
    Función principal que inicia la aplicación.
    """
    # Verificar que el archivo Excel exista
    verificar_archivo_excel()
    
    # Bucle principal del programa
    while True:
        mostrar_menu()
        
        opcion = input("\nSeleccione una opción (1-5): ").strip()
        
        if opcion == "1":
            registrar_entrada()
        elif opcion == "2":
            registrar_salida()  
        elif opcion == "3":
            mostrar_inventario()
        elif opcion == "4":
            generar_reporte()
        elif opcion == "5":
            limpiar_pantalla()
            print("\n¡Gracias por usar el Sistema de Control de Inventarios!")
            print("Desarrollado para curso de Introducción a la Programación\n")
            break
        else:
            print("\n❌ Opción inválida. Por favor, seleccione una opción del 1 al 5.")
            pausar()

if __name__ == "__main__":
    main()