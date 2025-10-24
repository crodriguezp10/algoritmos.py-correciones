import tkinter as tk
from tkinter import ttk, messagebox
import ttkbootstrap as tb
import pandas as pd
from pathlib import Path
import os

RUTA_DATOS = Path("Ventas.xlsx")
HOJA_INVENTARIO = "Inventario"
HOJA_CLIENTES = "Clientes"
HOJA_VENTAS = "Ventas"

def crear_archivo_excel_si_no_existe():
    """Crea Ventas.xlsx con las hojas necesarias si no existe."""
    if not RUTA_DATOS.exists():
        with pd.ExcelWriter(RUTA_DATOS, engine="openpyxl") as writer:
            pd.DataFrame(columns=["codigo", "nombre", "existencia", "proveedor", "precio"])\
                .to_excel(writer, sheet_name=HOJA_INVENTARIO, index=False)
            pd.DataFrame(columns=["codigo", "nombre", "direccion"])\
                .to_excel(writer, sheet_name=HOJA_CLIENTES, index=False)
            pd.DataFrame(columns=["codigo", "cliente", "producto", "cantidad", "fecha"])\
                .to_excel(writer, sheet_name=HOJA_VENTAS, index=False)
        print(f"Archivo {RUTA_DATOS} creado con hojas: {HOJA_INVENTARIO}, {HOJA_CLIENTES}, {HOJA_VENTAS}")

def inicializar_excel():
    """Intenta leer Inventario para forzar carga del archivo; si no existe lo crea."""
    try:
        if not RUTA_DATOS.exists():
            crear_archivo_excel_si_no_existe()
        else:
            
            pd.read_excel(RUTA_DATOS, sheet_name=HOJA_INVENTARIO)
    except Exception:
        crear_archivo_excel_si_no_existe()

def leer_inventario() -> pd.DataFrame:
    inicializar_excel()
    return pd.read_excel(RUTA_DATOS, sheet_name=HOJA_INVENTARIO, dtype={"codigo": str})

def escribir_inventario(df: pd.DataFrame):
    inicializar_excel()
    with pd.ExcelWriter(RUTA_DATOS, engine="openpyxl", mode="a", if_sheet_exists="replace") as libro:
        df.to_excel(libro, sheet_name=HOJA_INVENTARIO, index=False)

def listar_productos(tabla: ttk.Treeview):
    df = leer_inventario()
    tabla.delete(*tabla.get_children())
    for _, fila in df.iterrows():
        tabla.insert("", "end", values=(fila.codigo, fila.nombre, fila.existencia, fila.proveedor, fila.precio))

def crear_producto(codigo, nombre, existencia, proveedor, precio, tabla):
    try:
        codigo = str(codigo).strip()
        nombre = str(nombre).strip()
        proveedor = str(proveedor).strip()
        existencia = int(existencia) if str(existencia).strip() != "" else 0
        precio = float(precio) if str(precio).strip() != "" else 0.0

        if not codigo or not nombre:
            raise ValueError("Código y nombre son obligatorios.")

        df = leer_inventario()
        if (df["codigo"].astype(str) == codigo).any():
            raise ValueError(f"Ya existe un producto con código {codigo}.")

        nuevo_producto = pd.DataFrame([{
            "codigo": codigo,
            "nombre": nombre,
            "existencia": existencia,
            "proveedor": proveedor,
            "precio": precio
        }])
        df = pd.concat([df, nuevo_producto], ignore_index=True)
        escribir_inventario(df)
        listar_productos(tabla)
        messagebox.showinfo("Éxito", "Producto creado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

def actualizar_producto(tabla, nombre, existencia, proveedor, precio):
    try:
        seleccion = tabla.focus()
        if not seleccion:
            raise ValueError("Selecciona un producto en la tabla.")
        valores = tabla.item(seleccion, "values")
        codigo_sel = valores[0]

        df = leer_inventario()
        indice = df.index[df["codigo"].astype(str) == str(codigo_sel)]
        if indice.empty:
            raise ValueError("No se encontró el producto en el archivo.")

        df.loc[indice, ["nombre", "existencia", "proveedor", "precio"]] = [
            str(nombre).strip(),
            int(existencia),
            str(proveedor).strip(),
            float(precio)
        ]
        escribir_inventario(df)
        listar_productos(tabla)
        messagebox.showinfo("Éxito", "Producto actualizado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

def eliminar_producto(tabla):
    try:
        seleccion = tabla.focus()
        if not seleccion:
            raise ValueError("Selecciona un producto en la tabla.")
        codigo_sel = tabla.item(seleccion, "values")[0]

        if not messagebox.askyesno("Confirmar", f"¿Eliminar producto {codigo_sel}?"):
            return

        df = leer_inventario()
        df["codigo"] = df["codigo"].astype(str)
        df = df[df["codigo"] != str(codigo_sel)]
        escribir_inventario(df)
        listar_productos(tabla)
        messagebox.showinfo("Éxito", "Producto eliminado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

def crear_tabla(parent, columnas, encabezados):
    tabla = ttk.Treeview(parent, columns=columnas, show="headings", height=12)
    for c, h in zip(columnas, encabezados):
        tabla.heading(c, text=h)
        tabla.column(c, width=120, anchor="center")
    barra = ttk.Scrollbar(parent, orient="vertical", command=tabla.yview)
    tabla.configure(yscrollcommand=barra.set)
    tabla.grid(row=0, column=0, sticky="nsew")
    barra.grid(row=0, column=1, sticky="ns")
    parent.grid_rowconfigure(0, weight=1)
    parent.grid_columnconfigure(0, weight=1)
    return tabla

def pestaña_inventario(notebook):
    pestaña = ttk.Frame(notebook)
    notebook.add(pestaña, text="Inventario")

    contenedor_tabla = ttk.Frame(pestaña)
    contenedor_tabla.pack(fill="both", expand=True, padx=10, pady=8)
    columnas = ("codigo", "nombre", "existencia", "proveedor", "precio")
    tabla = crear_tabla(contenedor_tabla, columnas, ["Código", "Nombre", "Existencia", "Proveedor", "Precio"])
    listar_productos(tabla)
    formulario = ttk.Frame(pestaña)
    formulario.pack(fill="x", padx=10, pady=8)
    entrada_codigo = tb.Entry(formulario, width=12)
    entrada_nombre = tb.Entry(formulario, width=24)
    entrada_existencia = tb.Entry(formulario, width=8)
    entrada_proveedor = tb.Entry(formulario, width=20)
    entrada_precio = tb.Entry(formulario, width=10)

    tb.Label(formulario, text="Código:").grid(row=0, column=0, padx=4, pady=4, sticky="e"); entrada_codigo.grid(row=0, column=1, padx=4, pady=4)
    tb.Label(formulario, text="Nombre:").grid(row=0, column=2, padx=4, pady=4, sticky="e"); entrada_nombre.grid(row=0, column=3, padx=4, pady=4)
    tb.Label(formulario, text="Existencia:").grid(row=0, column=4, padx=4, pady=4, sticky="e"); entrada_existencia.grid(row=0, column=5, padx=4, pady=4)
    tb.Label(formulario, text="Proveedor:").grid(row=1, column=0, padx=4, pady=4, sticky="e"); entrada_proveedor.grid(row=1, column=1, padx=4, pady=4)
    tb.Label(formulario, text="Precio:").grid(row=1, column=2, padx=4, pady=4, sticky="e"); entrada_precio.grid(row=1, column=3, padx=4, pady=4)

    def limpiar_formulario():
        for e in (entrada_codigo, entrada_nombre, entrada_existencia, entrada_proveedor, entrada_precio):
            e.configure(state="normal")
            e.delete(0, tk.END)

    def modo_creacion():
        limpiar_formulario()
        try:
            tabla.selection_remove(*tabla.selection())
        except Exception:
            pass
        entrada_codigo.focus_set()

    def modo_edicion(valores):
        limpiar_formulario()
        entrada_codigo.insert(0, valores[0]); entrada_codigo.configure(state="disabled")
        entrada_nombre.insert(0, valores[1])
        entrada_existencia.insert(0, valores[2])
        entrada_proveedor.insert(0, valores[3])
        entrada_precio.insert(0, valores[4])

    tb.Button(
        formulario, text="Crear", bootstyle="success",
        command=lambda: (
            crear_producto(
                entrada_codigo.get(), entrada_nombre.get(), entrada_existencia.get(),
                entrada_proveedor.get(), entrada_precio.get(), tabla
            ),
            modo_creacion()
        )
    ).grid(row=2, column=1, pady=6)

    tb.Button(
        formulario, text="Actualizar selección", bootstyle="info",
        command=lambda: (
            actualizar_producto(
                tabla, entrada_nombre.get(), entrada_existencia.get(),
                entrada_proveedor.get(), entrada_precio.get()
            ),
            modo_creacion()
        )
    ).grid(row=2, column=3, pady=6)

    tb.Button(
        formulario, text="Eliminar selección", bootstyle="danger",
        command=lambda: (eliminar_producto(tabla), modo_creacion())
    ).grid(row=2, column=5, pady=6)

    tb.Button(
        formulario, text="Refrescar", bootstyle="secondary",
        command=lambda: (listar_productos(tabla), modo_creacion())
    ).grid(row=2, column=6, pady=6)

    def cargar_en_formulario(_evento):
        seleccion = tabla.focus()
        if not seleccion:
            return
        valores = tabla.item(seleccion, "values")
        modo_edicion(valores)

    tabla.bind("<<TreeviewSelect>>", cargar_en_formulario)
    modo_creacion()

    return pestaña

def leer_clientes() -> pd.DataFrame:
    """Lee la hoja Clientes y normaliza columnas."""
    inicializar_excel()
    try:
        df = pd.read_excel(RUTA_DATOS, sheet_name=HOJA_CLIENTES, dtype={"codigo": str})
        df.columns = [c.lower().strip() for c in df.columns]
        for col in ["codigo", "nombre", "direccion"]:
            if col not in df.columns:
                df[col] = ""
        return df[["codigo", "nombre", "direccion"]]
    except Exception as e:
        print("Error al leer clientes:", e)
        return pd.DataFrame(columns=["codigo", "nombre", "direccion"])

def escribir_clientes(df: pd.DataFrame):
    """Escribe la hoja Clientes en el archivo sin tocar otras hojas."""
    inicializar_excel()
    try:
        with pd.ExcelWriter(RUTA_DATOS, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name=HOJA_CLIENTES, index=False)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo escribir Clientes: {e}")

def listar_clientes(tabla: ttk.Treeview):
    df = leer_clientes()
    tabla.delete(*tabla.get_children())
    for _, fila in df.iterrows():
        tabla.insert("", "end", values=(fila["codigo"], fila["nombre"], fila["direccion"]))

def crear_cliente(codigo, nombre, direccion, tabla):
    try:
        codigo = str(codigo).strip()
        nombre = str(nombre).strip()
        direccion = str(direccion).strip()

        if not codigo or not nombre or not direccion:
            raise ValueError("Código, Nombre y Dirección son obligatorios.")

        df = leer_clientes()
        if (df["codigo"].astype(str) == codigo).any():
            raise ValueError(f"Ya existe un cliente con código {codigo}.")

        nuevo = pd.DataFrame([{"codigo": codigo, "nombre": nombre, "direccion": direccion}])
        df = pd.concat([df, nuevo], ignore_index=True)
        escribir_clientes(df)
        listar_clientes(tabla)
        messagebox.showinfo("Éxito", "Cliente agregado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

def actualizar_cliente(tabla, nombre, direccion):
    try:
        seleccion = tabla.focus()
        if not seleccion:
            raise ValueError("Selecciona un cliente.")
        codigo_sel = tabla.item(seleccion, "values")[0]

        df = leer_clientes()
        idx = df.index[df["codigo"].astype(str) == str(codigo_sel)]
        if idx.empty:
            raise ValueError("No se encontró el cliente en el archivo.")

        if not nombre.strip() or not direccion.strip():
            raise ValueError("Nombre y Dirección son obligatorios.")

        df.loc[idx, ["nombre", "direccion"]] = [str(nombre).strip(), str(direccion).strip()]
        escribir_clientes(df)
        listar_clientes(tabla)
        messagebox.showinfo("Éxito", "Cliente actualizado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

def eliminar_cliente(tabla):
    try:
        seleccion = tabla.focus()
        if not seleccion:
            raise ValueError("Selecciona un cliente.")
        codigo_sel = tabla.item(seleccion, "values")[0]

        if not messagebox.askyesno("Confirmar", f"¿Eliminar cliente {codigo_sel}?"):
            return

        df = leer_clientes()
        df = df[df["codigo"].astype(str) != str(codigo_sel)]
        escribir_clientes(df)
        listar_clientes(tabla)
        messagebox.showinfo("Éxito", "Cliente eliminado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", str(e))

def pestaña_clientes(notebook):
    pestaña = ttk.Frame(notebook)
    notebook.add(pestaña, text="Clientes")

    contenedor_tabla = ttk.Frame(pestaña)
    contenedor_tabla.pack(fill="both", expand=True, padx=10, pady=8)
    columnas = ("codigo", "nombre", "direccion")
    tabla = crear_tabla(contenedor_tabla, columnas, ["Código", "Nombre", "Dirección"])

    formulario = ttk.Frame(pestaña)
    formulario.pack(fill="x", padx=10, pady=8)

    entrada_codigo = tb.Entry(formulario, width=15)
    entrada_nombre = tb.Entry(formulario, width=30)
    entrada_direccion = tb.Entry(formulario, width=40)

    tb.Label(formulario, text="Código:").grid(row=0, column=0, padx=4, pady=4, sticky="e"); entrada_codigo.grid(row=0, column=1, padx=4, pady=4)
    tb.Label(formulario, text="Nombre:").grid(row=0, column=2, padx=4, pady=4, sticky="e"); entrada_nombre.grid(row=0, column=3, padx=4, pady=4)
    tb.Label(formulario, text="Dirección:").grid(row=0, column=4, padx=4, pady=4, sticky="e"); entrada_direccion.grid(row=0, column=5, padx=4, pady=4)

    # Botones
    def limpiar_form_clientes():
        for e in (entrada_codigo, entrada_nombre, entrada_direccion):
            e.configure(state="normal")
            e.delete(0, tk.END)

    def modo_creacion_clientes():
        limpiar_form_clientes()
        try:
            tabla.selection_remove(*tabla.selection())
        except Exception:
            pass
        entrada_codigo.focus_set()

    def modo_edicion_clientes(valores):
        limpiar_form_clientes()
        entrada_codigo.insert(0, valores[0]); entrada_codigo.configure(state="disabled")
        entrada_nombre.insert(0, valores[1])
        entrada_direccion.insert(0, valores[2])

    tb.Button(formulario, text="Crear", bootstyle="success",
              command=lambda: (crear_cliente(entrada_codigo.get(), entrada_nombre.get(), entrada_direccion.get(), tabla), modo_creacion_clientes())).grid(row=1, column=1, pady=6)
    tb.Button(formulario, text="Actualizar selección", bootstyle="info",
              command=lambda: (actualizar_cliente(tabla, entrada_nombre.get(), entrada_direccion.get()), modo_creacion_clientes())).grid(row=1, column=3, pady=6)
    tb.Button(formulario, text="Eliminar selección", bootstyle="danger",
              command=lambda: (eliminar_cliente(tabla), modo_creacion_clientes())).grid(row=1, column=5, pady=6)
    tb.Button(formulario, text="Refrescar", bootstyle="secondary",
              command=lambda: (listar_clientes(tabla), modo_creacion_clientes())).grid(row=1, column=6, pady=6)

    def cargar_cliente_en_form(_evento):
        seleccion = tabla.focus()
        if not seleccion:
            return
        valores = tabla.item(seleccion, "values")
        modo_edicion_clientes(valores)

    tabla.bind("<<TreeviewSelect>>", cargar_cliente_en_form)
    listar_clientes(tabla)
    modo_creacion_clientes()

    return pestaña

def abrir_algoritmos(padre=None):
    """Abre la ventana del módulo de Inventario y Clientes."""
    crear_archivo_excel_si_no_existe()
    is_root = padre is None
    ventana = tb.Window(themename="superhero") if is_root else tb.Toplevel(padre)
    ventana.title("Sistema de Ventas - Fátima Manuel")
    ventana.geometry("900x600")

    tb.Label(ventana, text="Control de Inventario", font=("Arial", 20, "bold")).pack(pady=10)

    cuaderno = tb.Notebook(ventana)
    cuaderno.pack(expand=True, fill="both", padx=10, pady=10)

    pestaña_inventario(cuaderno)
    pestaña_clientes(cuaderno)

    if is_root:
        ventana.mainloop()

if __name__ == "__main__":
    abrir_algoritmos()


# REPORTES BASICOS
import pandas as pd
from tkinter import messagebox
import ttkbootstrap as ttk
from pathlib import Path

def leer_ventas():
    """Lee los datos del archivo Ventas.xlsx"""
    archivo = Path("Ventas.xlsx")
    if not archivo.exists():
        messagebox.showerror("Error", "No se encontró el archivo Ventas.xlsx")
        return None
    try:
        excel = pd.read_excel(archivo, sheet_name="Ventas")
        return excel
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el archivo: {e}")
        return None

def generar_reporte(columna, valor):
    """Genera reporte filtrando por la columna y valor indicados"""
    df = leer_ventas()
    if df is None:
        return None
    if columna not in df.columns:
        messagebox.showerror("Error", f"No hay columna '{columna}' en el archivo Ventas.xlsx.")
        return None
    reporte = df[df[columna].str.contains(valor, case=False, na=False)]
    if reporte.empty:
        messagebox.showinfo("Sin resultados", f"No se encontraron ventas de '{valor}' en {columna}.")
        return None
    return reporte

def pestaña_reportes(notebook):
    frame = ttk.Frame(notebook)
    notebook.add(frame, text="📊 Reportes")

    ttk.Label(frame, text="Generar reportes de ventas", font=("Segoe UI", 14, "bold")).pack(pady=10)

    ttk.Label(frame, text="Buscar por cliente:").pack()
    entry_cliente = ttk.Entry(frame, width=30)
    entry_cliente.pack(pady=5)

    def mostrar_reporte_cliente():
        cliente = entry_cliente.get().strip()
        if not cliente:
            messagebox.showwarning("Atención", "Escribe un nombre de cliente.")
            return
        reporte = generar_reporte("Cliente", cliente)
        if reporte is not None:
            messagebox.showinfo("Resultado", f"Se encontraron {len(reporte)} ventas del cliente '{cliente}'.")

    ttk.Button(frame, text="Generar reporte por cliente", command=mostrar_reporte_cliente, bootstyle="info").pack(pady=10)

    ttk.Label(frame, text="Buscar por producto:").pack()
    entry_producto = ttk.Entry(frame, width=30)
    entry_producto.pack(pady=5)

    def mostrar_reporte_producto():
        producto = entry_producto.get().strip()
        if not producto:
            messagebox.showwarning("Atención", "Escribe un nombre de producto.")
            return
        reporte = generar_reporte("Producto", producto)
        if reporte is not None:
            messagebox.showinfo("Resultado", f"Se encontraron {len(reporte)} ventas del producto '{producto}'.")

    ttk.Button(frame, text="Generar reporte por producto", command=mostrar_reporte_producto, bootstyle="secondary").pack(pady=10)

    return frame