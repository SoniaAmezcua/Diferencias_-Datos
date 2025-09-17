import json
from openpyxl import Workbook

# Cargar el contenido del archivo JSON
with open('data.json', 'r', encoding='utf-8') as f:
    json_payload = json.load(f)

# Función recursiva para extraer claves y sus valores
def extract_keys_and_values(data, parent_key=''):
    items = []
    if isinstance(data, dict):
        for key, value in data.items():
            full_key = f"{parent_key}.{key}" if parent_key else key
            if not isinstance(value, (dict, list)):
                items.append((full_key, value))
            items.extend(extract_keys_and_values(value, full_key))
    elif isinstance(data, list):
        for index, item in enumerate(data):
            # Si quieres incluir el índice de lista en la clave: usa [index]
            # full_key = f"{parent_key}[{index}]"
            # Pero aquí dejamos solo el parent_key para mantener limpio
            items.extend(extract_keys_and_values(item, parent_key))
    return items

# Extraer todas las claves y sus valores
key_value_pairs = extract_keys_and_values(json_payload)

# Crear el archivo Excel
wb = Workbook()
ws = wb.active
ws.title = "Claves y Valores"

# Escribir encabezados
ws['A1'] = "Clave"
ws['B1'] = "Valor"

# Escribir clave y valor en Excel
for i, (key, value) in enumerate(key_value_pairs, start=2):
    ws.cell(row=i, column=1, value=key)
    ws.cell(row=i, column=2, value=value)

# Guardar archivo
wb.save("claves_y_valores_json.xlsx")

print("✅ Claves y valores exportados a 'claves_y_valores_json.xlsx'")
    