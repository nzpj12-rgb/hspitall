import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from openpyxl import load_workbook
import os

def procesar_datos(ruta_some, ruta_finanzas):
    try:
        # 1. Carga de archivos
        df_some = pd.read_excel(ruta_some, header=2)
        wb = load_workbook(ruta_finanzas)
        ws = wb.active
        
        # Nombre del paciente (puedes ajustarlo si cambia)
        paciente = "GENARO PRIETO MIERES"
        
        # 2. Buscar columna del paciente
        col_idx = None
        for c in range(1, ws.max_column + 1):
            if paciente.lower() in str(ws.cell(row=2, column=c).value).lower():
                col_idx = c
                break
        
        if not col_idx:
            return False, f"No se encontró la columna de {paciente}"

        # 3. LIMPIEZA AUTOMÁTICA de la columna seleccionada
        for r in range(6, ws.max_row + 1):
            ws.cell(row=r, column=col_idx).value = None

        # 4. TRASPASO DE DATOS
        conteo = 0
        for _, fila in df_some.iterrows():
            prestacion = str(fila['Prestacion']).strip().lower()
            cantidad = fila['cantidad']
            
            if prestacion != 'nan' and pd.notna(cantidad):
                for r in range(6, ws.max_row + 1):
                    serv_f = str(ws.cell(row=r, column=2).value).strip().lower()
                    if prestacion in serv_f:
                        ws.cell(row=r, column=col_idx).value = cantidad
                        conteo += 1
                        break

        # 5. Guardar el archivo final
        nombre_salida = "RESULTADO_FINAL_LIMPÍO.xlsx"
        wb.save(nombre_salida)
        return True, f"Éxito: Se traspasaron {conteo} items."

    except Exception as e:
        return False, str(e)

# --- INTERFAZ GRÁFICA ESTÁNDAR ---
def seleccionar_some():
    path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if path:
        lbl_some.config(text=os.path.basename(path), fg="black")
        app.some_path = path

def seleccionar_finanzas():
    path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if path:
        lbl_fin.config(text=os.path.basename(path), fg="black")
        app.fin_path = path

def ejecutar():
    if not app.some_path or not app.fin_path:
        messagebox.showwarning("Atención", "Carga ambos archivos primero")
        return
    
    res, msg = procesar_datos(app.some_path, app.fin_path)
    if res: messagebox.showinfo("Terminado", msg)
    else: messagebox.showerror("Error", msg)

app = tk.Tk()
app.title("Soporte IT Hospital - Convertidor")
app.geometry("400x350")
app.some_path = ""
app.fin_path = ""

tk.Label(app, text="Automatización SOME a Finanzas", font=("Arial", 12, "bold")).pack(pady=15)

tk.Button(app, text="1. Cargar Archivo SOME", command=seleccionar_some, width=25).pack(pady=5)
lbl_some = tk.Label(app, text="No seleccionado", fg="gray")
lbl_some.pack()

tk.Button(app, text="2. Cargar Plantilla Finanzas", command=seleccionar_finanzas, width=25).pack(pady=5)
lbl_fin = tk.Label(app, text="No seleccionado", fg="gray")
lbl_fin.pack()

tk.Button(app, text="GENERAR EXCEL ORDENADO", bg="#4CAF50", fg="white", font=("Arial", 10, "bold"), command=ejecutar, width=25, height=2).pack(pady=30)

app.mainloop()