# Propiedad de Rodolfo Arias

import pandas as pd
import os
import tkinter as tk
from tkinter import filedialog, messagebox


mapeo_usuarios = {
    "Arosemena, Angel": "aarosemenasig",
    "Díaz, Alejandro": "adiazsig",
    "Escudero, Anibal": "aescuderosig",
    "González, Ángel": "agonzalezsig",
    "Ortíz, Aarón": "aortizsig",
    "Torres, Ainer": "atorressig",
    "Herrera, Baudiel": "bherrerasig",
    "Guerrero, César": "ceguerrerosig",
    "Góndola, Critzel": "cgondolasig",
    "Guerrero, Carlos": "cguerrerosig",
    "Hernandez, Carlos": "chernandezsig",
    "Reyes, Eliecer": "eeliecersig",
    "Jiménez, Emir": "ejimenezsig",
    "Pimentel, Ezequiel": "epimentelsig",
    "Pimienta, Esteban": "epimientasig",
    "Sempris, Esteban": "esemprissig",
    "Tuñón, Stefany": "etunonsig",
    "Gómez, Gilma": "ggomezsig",
    "Perez Gabriel": "gperezsig",
    "Figueroa, Israel": "ifigueroasig",
    "González, Ismael": "igonzalezsig",
    "Alvarado, Joseph": "jalvaradosig",
    "Calderon, Jahir": "jcalderonsig",
    "Garcia, Jorge": "jgarciasig",
    "Lemus Joseyra": "jlemussig",
    "Mosquera, Jorge": "jmosquerasig",
    "Nuñez Juan": "jnunezsig",
    "Wallace, Jhemyl": "jwallacesig",
    "Caballero, Mauricio": "mcaballerosig",
    "Correa, Mannix": "mcorreasig",
    "Fernández, Mario": "mmariosig",
    "Marquini, Miguel": "mmarquinisig",
    "De la rosa, Maybelline": "mrosasig",
    "Trejos, Martin": "mtrejossig",
    "Rodríguez, Nancy": "nstephanysig",
    "Wilson, Roberto": "ralabarcasig",
    "Alabarca, Raul": "rwilsonsig",
    "Chorche, Sanya": "schorchesig",
    "Alfaro, Víctor": "valfarosig",
    "Barahona, Victor": "vbarahonasig",
    "Montenegro, Victor": "vmontenegrosig",
    "Wong, Waldo": "wwongsig",
    "Rullow, Xadier": "xrullowsig",
    "Cárdenas, Yocelin": "ycardenassig",
    "Delgado Yulisa": "ydelgadosig",
    "Hilton, Zuralys": "zhiltonsig"
}

mapeo_invertido = {v: k for k, v in mapeo_usuarios.items()}

def reemplazar_usuarios_por_nombres(df, columna='_submitted_by'):
    if columna in df.columns:
        df[columna] = df[columna].replace(mapeo_invertido)
    return df

def procesar_archivo(ruta_excel):
    try:
        ruta_usuario = os.path.expanduser('~')
        ruta_salida = os.path.join(ruta_usuario, 'Documents', 'ParquetsSalida')
        os.makedirs(ruta_salida, exist_ok=True)

        excel_file = pd.read_excel(ruta_excel, sheet_name=None, engine='openpyxl')

        for sheet_name, df in excel_file.items():
            for col in df.select_dtypes(include='object').columns:
                df[col] = df[col].astype(str)
            df = reemplazar_usuarios_por_nombres(df, columna='_submitted_by')
            safe_sheet_name = sheet_name.replace('/', '').replace('\\', '').replace(':', '_')
            archivo_parquet = os.path.join(ruta_salida, f'{safe_sheet_name}.parquet')
            df.to_parquet(archivo_parquet, index=False, engine='pyarrow')

        messagebox.showinfo("Éxito", f"Archivos guardados en:\n{ruta_salida}")
    except Exception as e:
        messagebox.showerror("Error", str(e))

# Crear la GUI
def seleccionar_archivo():
    ruta = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if ruta:
        entrada_ruta.delete(0, tk.END)
        entrada_ruta.insert(0, ruta)

def ejecutar_proceso():
    ruta = entrada_ruta.get()
    if ruta and os.path.exists(ruta):
        procesar_archivo(ruta)
    else:
        messagebox.showwarning("Advertencia", "Por favor ingrese una ruta válida.")


ventana = tk.Tk()
ventana.title("Conversor Excel → Parquet (SIG)")
ventana.geometry("600x150")
ventana.resizable(False, False)


label = tk.Label(ventana, text="Ruta del archivo Excel:")
label.pack(pady=5)

entrada_ruta = tk.Entry(ventana, width=80)
entrada_ruta.pack(pady=5)

boton_seleccionar = tk.Button(ventana, text="Buscar archivo", command=seleccionar_archivo)
boton_seleccionar.pack(pady=5)

boton_ejecutar = tk.Button(ventana, text="Ejecutar", command=ejecutar_proceso, bg='green', fg='white')
boton_ejecutar.pack(pady=10)

ventana.mainloop()