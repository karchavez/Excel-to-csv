import pandas as pd
import os
import re

# Busca el primer .xlsx en la misma carpeta que este script
script_folder = os.path.dirname(os.path.abspath(__file__))

xlsx_files = [f for f in os.listdir(script_folder) if f.endswith('.xlsx') and not f.startswith('~$')]

if not xlsx_files:
    print("No se encontro ningun archivo .xlsx en esta carpeta.")
    input("Presiona Enter para cerrar...")
    exit(1)

print(f"Archivos encontrados:")
for i, f in enumerate(xlsx_files):
    print(f"  [{i+1}] {f}")

if len(xlsx_files) == 1:
    chosen = xlsx_files[0]
else:
    n = input("\nElige el numero del archivo a convertir: ")
    chosen = xlsx_files[int(n) - 1]

file_path = os.path.join(script_folder, chosen)
print(f"\nProcesando: {chosen}\n")

sheets = pd.read_excel(file_path, sheet_name=None)

for name, df in sheets.items():
    safe = re.sub(r'[\\/:*?"<>|]', '_', name)
    out_path = os.path.join(script_folder, safe + '.csv')
    df.to_csv(out_path, index=False)
    print(f"  [OK] {name}  -->  {safe}.csv")

print(f"\nListo. {len(sheets)} archivos CSV guardados en:\n{script_folder}")
input("\nPresiona Enter para cerrar...")
