import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import pandas as pd

def unir_excel():
    carpeta = filedialog.askdirectory(title='Selecciona la carpeta con Excel')
    if not carpeta:
        return
    carpeta = Path(carpeta)
    archivos = list(carpeta.glob('*.xlsx'))
    if not archivos:
        messagebox.showerror('Error', 'No se encontraron archivos .xlsx')
        return
    tablas = []
    try:
        for archivo in archivos:
            df = pd.read_excel(archivo)
            df['archivo_origen'] = archivo.name
            tablas.append(df)
        resultado = pd.concat(tablas, ignore_index=True).dropna(how='all').drop_duplicates()
        ruta = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')], title='Guardar archivo como')
        if ruta:
            resultado.to_excel(ruta, index=False)
            messagebox.showinfo('Exito', f'Archivo guardado:\n{ruta}')
    except Exception as e:
        messagebox.showerror('Error', str(e))

ventana = tk.Tk()
ventana.title('Unificador de Excel')
ventana.geometry('350x180')
tk.Label(ventana, text='Unificador de Excel', font=('Arial', 16)).pack(pady=20)
tk.Button(ventana, text='Seleccionar carpeta y unir', command=unir_excel).pack(pady=10)
ventana.mainloop()
