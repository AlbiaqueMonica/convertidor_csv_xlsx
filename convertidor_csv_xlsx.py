import os
import glob
import argparse
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def seleccionar_rutas_gui():
    """Abre ventanas gráficas de Windows/macOS para elegir origen y destino si no se pasan por consola."""
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    es_carpeta = messagebox.askyesno(
        "Modo de selección",
        "¿Deseas convertir una CARPETA completa de archivos CSV?\n\n"
        "• Sí: Seleccionar una carpeta con múltiples CSV\n"
        "• No: Seleccionar un único archivo CSV"
    )

    if es_carpeta:
        origen = filedialog.askdirectory(title="Selecciona la carpeta ORIGEN con los CSV")
    else:
        origen = filedialog.askopenfilename(
            title="Selecciona el archivo CSV ORIGEN",
            filetypes=[("Archivos CSV", "*.csv"), ("Todos los archivos", "*.*")]
        )

    if not origen:
        return None, None

    destino = filedialog.askdirectory(title="Selecciona la carpeta DESTINO para guardar los Excel")
    if not destino:
        return None, None

    return origen, destino


def leer_csv_inteligente(csv_path):
    """Detecta automáticamente separadores (^, |, ;, ,) y codificación (utf-8, latin1)."""
    delimitadores = ['^', '|', ';', ',']
    for sep in delimitadores:
        try:
            for enc in ['utf-8', 'latin1']:
                df = pd.read_csv(csv_path, sep=sep, encoding=enc, low_memory=False)
                if len(df.columns) > 1:
                    df.columns = [str(col).strip() for col in df.columns]
                    return df
        except Exception:
            continue

    df = pd.read_csv(csv_path, sep='^', encoding='latin1', low_memory=False)
    df.columns = [str(col).strip() for col in df.columns]
    return df


def aplicar_formato_excel(writer, df, nombre_hoja="Datos"):
    """Aplica encabezados estilizados, filtros automáticos y autoajuste de ancho de columnas."""
    ws = writer.sheets[nombre_hoja]

    # Estilo de encabezados
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    header_alignment = Alignment(horizontal="left", vertical="center")

    for col_idx in range(1, len(df.columns) + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.fill = header_fill
        celda.font = header_font
        celda.alignment = header_alignment

    ws.row_dimensions[1].height = 24

    # Activar filtro automático en todas las columnas y filas con datos
    max_col_letra = get_column_letter(len(df.columns))
    max_fila = len(df) + 1
    ws.auto_filter.ref = f"A1:{max_col_letra}{max_fila}"

    # Inmovilizar fila de encabezados para facilitar lectura
    ws.freeze_panes = "A2"

    # Autoajustar ancho de cada columna (muestreando hasta 1000 filas por rendimiento)
    muestra = df.head(1000)
    for idx, col in enumerate(df.columns, start=1):
        max_len_datos = muestra[col].astype(str).map(len).max() if not muestra.empty else 0
        ancho_optimo = max(len(str(col)), max_len_datos) + 5
        ws.column_dimensions[get_column_letter(idx)].width = min(ancho_optimo, 60)


def convertir_csvs_a_xlsx(origen, destino):
    if not os.path.exists(origen):
        print(f"[ERROR] La ruta de origen no existe: {origen}")
        return

    os.makedirs(destino, exist_ok=True)

    # Determinar si el origen es un archivo individual o una carpeta
    if os.path.isfile(origen):
        archivos_csv = [origen]
    elif os.path.isdir(origen):
        archivos_csv = glob.glob(os.path.join(origen, "*.csv"))
    else:
        print(f"[ERROR] Ruta de origen no válida: {origen}")
        return

    if not archivos_csv:
        print(f"[INFO] No se encontraron archivos CSV en: {origen}")
        return

    print("==================================================")
    print("CONVERTIDOR DE CSV A XLSX CON FORMATO")
    print(f"Origen:  {origen}")
    print(f"Destino: {destino}")
    print("==================================================\n")

    convertidos_exitosos = 0

    for csv_path in archivos_csv:
        nombre_archivo = os.path.basename(csv_path)
        nombre_base = os.path.splitext(nombre_archivo)[0]
        xlsx_path = os.path.join(destino, f"{nombre_base}.xlsx")

        try:
            df = leer_csv_inteligente(csv_path)

            with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Datos")
                aplicar_formato_excel(writer, df, nombre_hoja="Datos")

            print(f"  [OK] {nombre_archivo} -> {nombre_base}.xlsx ({len(df)} filas, {len(df.columns)} cols)")
            convertidos_exitosos += 1
        except Exception as e:
            print(f"  [ERROR] Falló '{nombre_archivo}': {e}")

    print("\n--------------------------------------------------")
    print(f"Proceso finalizado: {convertidos_exitosos}/{len(archivos_csv)} archivos convertidos.")
    print(f"Guardados en: {destino}")
    print("--------------------------------------------------")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Convierte un archivo CSV o una carpeta de CSVs (delimitadores ^, |, ;, ,) a Excel formateado."
    )
    parser.add_argument("--origen", type=str, help="Archivo .csv o carpeta que contiene los CSV.")
    parser.add_argument("--destino", type=str, help="Carpeta destino donde se guardarán los .xlsx.")
    args = parser.parse_args()

    ruta_origen = args.origen
    ruta_destino = args.destino

    if not ruta_origen or not ruta_destino:
        ruta_origen, ruta_destino = seleccionar_rutas_gui()

    if ruta_origen and ruta_destino:
        convertir_csvs_a_xlsx(ruta_origen, ruta_destino)
    else:
        print("[CANCELADO] No se seleccionaron rutas de origen o destino.")
