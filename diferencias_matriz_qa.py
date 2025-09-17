import pandas as pd

# Ruta del archivo Excel
file_path = "Matriz de datos QA.xlsx"  # Asegúrate de tener este archivo en el mismo directorio

# Leer solo la hoja específica
sheet_name = "Matriz datos QA - EF21-1026"
df = pd.read_excel(file_path, sheet_name=sheet_name, header=1)
df.columns = [str(col).strip().lower() if isinstance(col, str) else "" for col in df.columns]

# Normalizar nombres de columnas (por si hay espacios o diferencias de mayúsculas/minúsculas)
df.columns = [col.strip().lower() for col in df.columns]
# Agregar esta línea para ver los nombres reales de las columnas
#print(df.columns.tolist())
#exit()  # ← Detiene el programa después de imprimir

# Filtrar filas con diferencias en tipo o longitud
diferencias = df[
    (df['tipo de dato origen'] != df['tipo de dato linaje']) |
    (df['tipo de dato linaje'] != df['tipo de dato destino']) |
    (df['longitud origen'] != df['longitud linaje']) |
    (df['longitud linaje'] != df['longitud destino']) |
    (df['nuleable'] != df['nuleable.1'])
].copy()

# Clasificar tipo de diferencia
def classify_difference(row):
    tipo_diff = row['tipo de dato origen'] != row['tipo de dato linaje']
    longitud_diff = row['longitud origen'] != row['longitud linaje']
    if tipo_diff and longitud_diff:
        return "Tipo y Longitud"
    elif tipo_diff:
        return "Tipo"
    elif longitud_diff:
        return "Longitud"
    return "Ninguna"

diferencias["diferencia"] = diferencias.apply(classify_difference, axis=1)


# Guardar el informe a un nuevo archivo Excel (opcional)
diferencias.to_excel("informe_diferencias_stg_dlk.xlsx", index=False)

# Mostrar primeras filas del informe
print(diferencias.head())

