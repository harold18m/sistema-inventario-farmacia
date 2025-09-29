#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Sistema de Control de Inventarios para Farmacia
----------------------------------------------
Este programa permite gestionar el inventario de una farmacia pequeña,
registrando entradas y salidas de productos, mostrando el inventario
actual y generando reportes en Excel.

Desarrollado para un curso de Introducción a la Programación.
"""

# Importación de librerías necesarias
import os
import tkinter as tk
from tkinter import ttk, messagebox
import openpyxl
from openpyxl import Workbook

# Constantes del programa
ARCHIVO_EXCEL = "inventario.xlsx"
MAX_PRODUCTOS = 300
MAX_UNIDADES_POR_PRODUCTO = 10000

def centrar_ventana(ventana):
    """
    Centra una ventana en la pantalla.
    
    Args:
        ventana (Tk o Toplevel): Ventana a centrar.
    """
    # Actualizar la ventana para asegurar que tiene el tamaño correcto
    ventana.update_idletasks()
    
    # Obtener ancho y alto de la pantalla
    ancho_pantalla = ventana.winfo_screenwidth()
    alto_pantalla = ventana.winfo_screenheight()
    
    # Obtener ancho y alto de la ventana
    ancho_ventana = ventana.winfo_width()
    alto_ventana = ventana.winfo_height()
    
    # Calcular posición x, y para centrar la ventana
    pos_x = (ancho_pantalla // 2) - (ancho_ventana // 2)
    pos_y = (alto_pantalla // 2) - (alto_ventana // 2)
    
    # Establecer la geometría de la ventana
    ventana.geometry(f"{ancho_ventana}x{alto_ventana}+{pos_x}+{pos_y}")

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

def registrar_entrada(producto, cantidad, ventana=None):
    """
    Registra la entrada de productos al inventario.
    
    Args:
        producto (str): Nombre del producto.
        cantidad (int): Cantidad a añadir.
        ventana (Toplevel, optional): Ventana a cerrar después de la operación.
    
    Returns:
        bool: True si la operación fue exitosa, False en caso contrario.
    """
    # Validar entrada
    if not producto or not cantidad:
        messagebox.showerror("Error", "Debe ingresar un producto y una cantidad válida.")
        return False
    
    try:
        cantidad = int(cantidad)
        if cantidad <= 0:
            messagebox.showerror("Error", "La cantidad debe ser un número positivo.")
            return False
    except ValueError:
        messagebox.showerror("Error", "La cantidad debe ser un número entero.")
        return False
    
    # Obtener inventario actual
    inventario = obtener_inventario()
    
    # Verificar límite de productos
    if producto not in inventario and len(inventario) >= MAX_PRODUCTOS:
        messagebox.showerror("Error", f"No se pueden registrar más de {MAX_PRODUCTOS} productos diferentes.")
        return False
    
    # Actualizar o añadir producto
    nueva_cantidad = inventario.get(producto, 0) + cantidad
    
    # Verificar límite de unidades por producto
    if nueva_cantidad > MAX_UNIDADES_POR_PRODUCTO:
        messagebox.showerror("Error", f"No se pueden tener más de {MAX_UNIDADES_POR_PRODUCTO} unidades por producto.")
        return False
    
    # Actualizar inventario
    inventario[producto] = nueva_cantidad
    
    # Guardar cambios
    guardar_en_excel(inventario)
    
    messagebox.showinfo("Éxito", f"Se han registrado {cantidad} unidades de {producto}.")
    
    # Cerrar ventana si se proporcionó
    if ventana:
        ventana.destroy()
    
    return True

def registrar_salida(producto, cantidad, ventana=None):
    """
    Registra la salida de productos del inventario.
    
    Args:
        producto (str): Nombre del producto.
        cantidad (int): Cantidad a restar.
        ventana (Toplevel, optional): Ventana a cerrar después de la operación.
    
    Returns:
        bool: True si la operación fue exitosa, False en caso contrario.
    """
    # Validar entrada
    if not producto or not cantidad:
        messagebox.showerror("Error", "Debe ingresar un producto y una cantidad válida.")
        return False
    
    try:
        cantidad = int(cantidad)
        if cantidad <= 0:
            messagebox.showerror("Error", "La cantidad debe ser un número positivo.")
            return False
    except ValueError:
        messagebox.showerror("Error", "La cantidad debe ser un número entero.")
        return False
    
    # Obtener inventario actual
    inventario = obtener_inventario()
    
    # Verificar si el producto existe
    if producto not in inventario:
        messagebox.showerror("Error", f"El producto '{producto}' no existe en el inventario.")
        return False
    
    # Verificar si hay suficiente cantidad
    if inventario[producto] < cantidad:
        messagebox.showerror("Error", f"No hay suficientes unidades de '{producto}'. Disponibles: {inventario[producto]}")
        return False
    
    # Actualizar inventario
    inventario[producto] -= cantidad
    
    # Si la cantidad llega a cero, considerar eliminar el producto
    if inventario[producto] == 0:
        respuesta = messagebox.askyesno("Confirmar", f"El producto '{producto}' ha quedado con 0 unidades. ¿Desea eliminarlo del inventario?")
        if respuesta:
            del inventario[producto]
    
    # Guardar cambios
    guardar_en_excel(inventario)
    
    messagebox.showinfo("Éxito", f"Se han registrado la salida de {cantidad} unidades de {producto}.")
    
    # Cerrar ventana si se proporcionó
    if ventana:
        ventana.destroy()
    
    return True

def mostrar_inventario():
    """
    Muestra el inventario actual en una nueva ventana.
    """
    # Obtener inventario actual
    inventario = obtener_inventario()
    
    # Crear ventana para mostrar inventario
    ventana_inventario = tk.Toplevel()
    ventana_inventario.title("Inventario Actual")
    ventana_inventario.geometry("500x400")
    ventana_inventario.resizable(False, False)
    # Centrar la ventana en la pantalla
    centrar_ventana(ventana_inventario)
    
    # Crear frame para la tabla
    frame = ttk.Frame(ventana_inventario)
    frame.pack(fill="both", expand=True, padx=10, pady=10)
    
    # Crear scrollbar
    scrollbar = ttk.Scrollbar(frame)
    scrollbar.pack(side="right", fill="y")
    
    # Crear tabla (Treeview)
    tabla = ttk.Treeview(frame, yscrollcommand=scrollbar.set)
    
    # Configurar columnas
    tabla["columns"] = ("Producto", "Cantidad")
    tabla.column("#0", width=0, stretch=tk.NO)  # Columna oculta
    tabla.column("Producto", anchor=tk.W, width=300)
    tabla.column("Cantidad", anchor=tk.CENTER, width=150)
    
    # Configurar encabezados
    tabla.heading("#0", text="", anchor=tk.W)
    tabla.heading("Producto", text="Producto", anchor=tk.W)
    tabla.heading("Cantidad", text="Cantidad", anchor=tk.CENTER)
    
    # Insertar datos
    for i, (producto, cantidad) in enumerate(inventario.items()):
        tabla.insert(parent="", index="end", iid=i, text="", values=(producto, cantidad))
    
    # Empaquetar tabla y configurar scrollbar
    tabla.pack(side="left", fill="both", expand=True)
    scrollbar.config(command=tabla.yview)
    
    # Etiqueta con el total de productos
    ttk.Label(ventana_inventario, text=f"Total de productos diferentes: {len(inventario)}").pack(pady=5)
    
    # Botón para cerrar
    ttk.Button(ventana_inventario, text="Cerrar", command=ventana_inventario.destroy).pack(pady=10)

def generar_reporte():
    """
    Genera un reporte del inventario actual en un archivo Excel.
    """
    try:
        # Obtener inventario actual
        inventario = obtener_inventario()
        
        # Nombre del archivo de reporte
        from datetime import datetime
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
        
        messagebox.showinfo("Éxito", f"Reporte generado correctamente: {nombre_archivo}")
        return True
    except Exception as e:
        messagebox.showerror("Error", f"Error al generar el reporte: {str(e)}")
        return False

def abrir_ventana_entrada():
    """
    Abre una ventana para registrar la entrada de productos.
    """
    ventana_entrada = tk.Toplevel()
    ventana_entrada.title("Registrar Entrada")
    ventana_entrada.geometry("400x200")
    ventana_entrada.resizable(False, False)
    # Centrar la ventana en la pantalla
    centrar_ventana(ventana_entrada)
    
    # Crear y colocar widgets
    ttk.Label(ventana_entrada, text="Producto:").grid(row=0, column=0, padx=10, pady=10, sticky="w")
    ttk.Label(ventana_entrada, text="Cantidad:").grid(row=1, column=0, padx=10, pady=10, sticky="w")
    
    entrada_producto = ttk.Entry(ventana_entrada, width=30)
    entrada_producto.grid(row=0, column=1, padx=10, pady=10)
    entrada_producto.focus()
    
    entrada_cantidad = ttk.Entry(ventana_entrada, width=30)
    entrada_cantidad.grid(row=1, column=1, padx=10, pady=10)
    
    # Botones
    frame_botones = ttk.Frame(ventana_entrada)
    frame_botones.grid(row=2, column=0, columnspan=2, pady=20)
    
    ttk.Button(frame_botones, text="Registrar", 
               command=lambda: registrar_entrada(entrada_producto.get(), entrada_cantidad.get(), ventana_entrada)
              ).pack(side="left", padx=10)
    
    ttk.Button(frame_botones, text="Cancelar", 
               command=ventana_entrada.destroy
              ).pack(side="left", padx=10)

def abrir_ventana_salida():
    """
    Abre una ventana para registrar la salida de productos.
    """
    ventana_salida = tk.Toplevel()
    ventana_salida.title("Registrar Salida")
    ventana_salida.geometry("400x200")
    ventana_salida.resizable(False, False)
    # Centrar la ventana en la pantalla
    centrar_ventana(ventana_salida)
    
    # Crear y colocar widgets
    ttk.Label(ventana_salida, text="Producto:").grid(row=0, column=0, padx=10, pady=10, sticky="w")
    ttk.Label(ventana_salida, text="Cantidad:").grid(row=1, column=0, padx=10, pady=10, sticky="w")
    
    entrada_producto = ttk.Entry(ventana_salida, width=30)
    entrada_producto.grid(row=0, column=1, padx=10, pady=10)
    entrada_producto.focus()
    
    entrada_cantidad = ttk.Entry(ventana_salida, width=30)
    entrada_cantidad.grid(row=1, column=1, padx=10, pady=10)
    
    # Botones
    frame_botones = ttk.Frame(ventana_salida)
    frame_botones.grid(row=2, column=0, columnspan=2, pady=20)
    
    ttk.Button(frame_botones, text="Registrar", 
               command=lambda: registrar_salida(entrada_producto.get(), entrada_cantidad.get(), ventana_salida)
              ).pack(side="left", padx=10)
    
    ttk.Button(frame_botones, text="Cancelar", 
               command=ventana_salida.destroy
              ).pack(side="left", padx=10)

def main():
    """
    Función principal que inicia la aplicación.
    """
    # Verificar que el archivo Excel exista
    verificar_archivo_excel()
    
    # Crear ventana principal
    ventana_principal = tk.Tk()
    ventana_principal.title("Sistema de Control de Inventarios - Farmacia")
    ventana_principal.geometry("600x400")
    ventana_principal.resizable(False, False)
    # Centrar la ventana en la pantalla
    centrar_ventana(ventana_principal)
    
    # Estilo para los widgets
    estilo = ttk.Style()
    estilo.configure("TButton", font=("Arial", 12))
    estilo.configure("TLabel", font=("Arial", 12))
    
    # Frame principal
    frame_principal = ttk.Frame(ventana_principal, padding="20")
    frame_principal.pack(fill="both", expand=True)
    
    # Título
    ttk.Label(frame_principal, text="Sistema de Control de Inventarios", 
              font=("Arial", 16, "bold")).pack(pady=20)
    
    # Frame para botones
    frame_botones = ttk.Frame(frame_principal)
    frame_botones.pack(pady=20)
    
    # Botones principales
    ttk.Button(frame_botones, text="Registrar Entrada", width=20,
               command=abrir_ventana_entrada).grid(row=0, column=0, padx=10, pady=10)
    
    ttk.Button(frame_botones, text="Registrar Salida", width=20,
               command=abrir_ventana_salida).grid(row=0, column=1, padx=10, pady=10)
    
    ttk.Button(frame_botones, text="Mostrar Inventario", width=20,
               command=mostrar_inventario).grid(row=1, column=0, padx=10, pady=10)
    
    ttk.Button(frame_botones, text="Generar Reporte", width=20,
               command=generar_reporte).grid(row=1, column=1, padx=10, pady=10)
    
    # Información del programa
    ttk.Label(frame_principal, text="Desarrollado para curso de Introducción a la Programación",
              font=("Arial", 10)).pack(side="bottom", pady=10)
    
    # Botón para salir
    ttk.Button(frame_principal, text="Salir", 
               command=ventana_principal.destroy).pack(side="bottom", pady=10)
    
    # Iniciar el bucle principal
    ventana_principal.mainloop()

if __name__ == "__main__":
    main()