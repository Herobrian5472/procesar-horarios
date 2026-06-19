'''
*Tengo una hoja Excel con nombre (en hoja y documento) "data" que es una exportación de un programa de control horario:

-La fila 1 son títulos, de izquierda a derecha:
Tiempo, ID de Usuario, Nombre, Apellido, Número de tarjeta, Dispositivo, Punto del evento, Verificación, Estado, Evento, Notas. Todo de A  a K.

*Quiero crear un programa con Python que al encontrar "data" la modifique de la siguiente forma y cree un nuevo documento Excel llamado "nuevo" (por ahora)

-La columna A tiene el dato en formato Personalizada >> d/m/yyyy hh:mm. Quiero que cree una nueva columna al final (L), que elimine la fecha de A y la pegue en L, y que en A solo quede hh:mm. El formato de la fecha no importa por ahora.

-Eliminar E, F, H, I, J y K. Dejar solo A (hora), B (legajo), C (nombre), D (apellido), G (ingreso/entrada) y L (fecha) 

*Ahora convierte data.xls (archivo original del programa Molinete) y lo transforma en .xlsx para poder sacar la info

'''



import pandas as pd
from openpyxl import load_workbook
from openpyxl import Workbook
from datetime import datetime

import os
import win32com.client as win32

carpeta = os.path.dirname(os.path.abspath(__file__))

xls = os.path.join(carpeta, "data.xls")
xlsx = os.path.join(carpeta, "data.xlsx")

excel = win32.gencache.EnsureDispatch("Excel.Application")
excel.Visible = False

wb = excel.Workbooks.Open(xls)
wb.SaveAs(xlsx, FileFormat=51)

wb.Close()
excel.Quit()

INPUT_FILE = "data.xlsx"
OUTPUT_FILE = "nuevo.xlsx"
SHEET_NAME = "data"

# --- PASO 1: Leer datos ---
wb = load_workbook(INPUT_FILE)
ws = wb[SHEET_NAME]

headers = [cell.value for cell in ws[1]]
rows_data = []
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
    rows_data.append(list(row))

df = pd.DataFrame(rows_data, columns=headers)

# Extraer campos de trabajo
df["_datetime"] = pd.to_datetime(df.iloc[:, 0], errors="coerce")
df["_fecha"]    = df["_datetime"].dt.date
df["_legajo"]   = df.iloc[:, 1].astype(str).str.strip()
df["_evento"]   = df.iloc[:, 6].astype(str).str.strip()  # Columna G

# --- PASO 2: Filtrar duplicados por legajo ---
entradas = df[df["_evento"] == "ENTRADA"].copy()
salidas  = df[df["_evento"] == "SALIDA"].copy()
otros    = df[~df["_evento"].isin(["ENTRADA", "SALIDA"])].copy()

idx_entrada = entradas.groupby("_legajo")["_datetime"].idxmin()
idx_salida  = salidas.groupby("_legajo")["_datetime"].idxmax()

df_final = pd.concat([
    df.loc[idx_entrada],
    df.loc[idx_salida],
    otros
]).sort_index()

# --- PASO 3: Escribir nuevo Excel ---
# Columnas a conservar (índices originales): A=0, B=1, C=2, D=3, G=6
# En el nuevo archivo: col1=Hora, col2=Legajo, col3=Nombre, col4=Apellido, col5=Evento, col6=Fecha
wb_out = Workbook()
ws_out = wb_out.active
ws_out.title = "data"

keep_cols = [0, 1, 2, 3, 6]
new_headers = [headers[i] for i in keep_cols] + ["Fecha"]

for col, h in enumerate(new_headers, 1):
    ws_out.cell(row=1, column=col, value=h)

excel_row = 2
for _, row in df_final.iterrows():
    dt = row["_datetime"]

    for new_col, orig_col in enumerate(keep_cols, 1):
        ws_out.cell(row=excel_row, column=new_col, value=row.iloc[orig_col])

    if pd.notna(dt):
        # Col 1: solo hora
        from datetime import time
        hora_fraction = (dt.hour * 3600 + dt.minute * 60 + dt.second) / 86400
        cell = ws_out.cell(row=excel_row, column=1, value=hora_fraction)
        cell.number_format = "HH:MM:SS"
        # Col 6: solo fecha
        ws_out.cell(row=excel_row, column=6, value=dt.date()).number_format = "DD/MM/YYYY"

    excel_row += 1

ws_out.column_dimensions["F"].width = 14
ws_out.column_dimensions["A"].width = 12
wb_out.save(OUTPUT_FILE)
print(f"Archivo guardado como '{OUTPUT_FILE}' con {excel_row - 2} filas.")