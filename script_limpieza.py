import pandas as pd
import glob
import os
import re

# Carpeta de origen
carpeta = r"C:\Users\XXXXXXXX\Desktop\Reportes"

# Todos los .xlsx de la carpeta
archivos = glob.glob(os.path.join(carpeta, "*.xlsx"))

dfs = []

for archivo in archivos:
    print(f"Procesando: {archivo}")
    df = pd.read_excel(archivo)

    # Tomar el texto de A2 (en este df es fila 0, col 0)
    texto_fecha = str(df.iloc[0, 0])
    m = re.search(r'(\d{2}/\d{2}/\d{4})', texto_fecha)
    if m:
        fecha = m.group(1)  # ej. "12/11/2025"
    else:
        print("  No se pudo extraer la fecha, se deja en blanco.")
        fecha = None

    # Buscar la fila donde aparece "Empresa" en la primera columna
    idx_header = df.index[df.iloc[:, 0] == "Empresa"]
    if len(idx_header) == 0:
        print("  No se encontró fila 'Empresa'. Se omite este archivo.")
        continue

    idx_header = idx_header[0]

    # Nombres de columnas (B a G) tomados de esa fila
    cols = df.iloc[idx_header, 1:7].tolist()

    # Datos: filas debajo del header, columnas B a G
    tmp = df.iloc[idx_header + 1:, 1:7].copy()
    tmp.columns = cols

    # Limpieza: quitar filas vacías y headers/totales
    desc_col = "Descripción"
    if desc_col in tmp.columns:
        tmp = tmp[tmp[desc_col].notna()]
        tmp = tmp[tmp[desc_col] != desc_col]
    else:
        tmp = tmp.dropna(how="all")

    if tmp.empty:
        continue

    # Agregar columnas a la izquierda:
    # 1) Fecha (ej. "12/11/2025")
    # 2) Sucursal fija "QUINTAS"
    tmp.insert(0, "Fecha", fecha)
    tmp.insert(1, "Sucursal", "QUINTAS")

    dfs.append(tmp)

# Unir todo y guardar
if dfs:
    concentrado = pd.concat(dfs, ignore_index=True)
    salida = os.path.join(carpeta, "Concentrado_productos.xlsx")
    concentrado.to_excel(salida, index=False)
    print(f"\nListo. Archivo generado: {salida}")
else:
    print("\nNo se generó ningún registro. Revisa que los archivos tengan el formato esperado.")
