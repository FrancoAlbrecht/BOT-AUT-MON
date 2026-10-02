import pandas as pd
import os

df = pd.read_excel('data/input/clientes.xlsx')
pdfs = [f for f in os.listdir('data/output') if f.endswith('.pdf')]

# Extraer CUITs de los PDFs (están al final del nombre antes de .pdf)
cuits_procesados = set()
for pdf in pdfs:
    # El CUIT está al final: NOMBRE_CUIT.pdf
    partes = pdf.replace('.pdf', '').split('_')
    cuit = partes[-1]  # Último elemento es el CUIT
    cuits_procesados.add(cuit)

print('\n=== CLIENTES PENDIENTES (por CUIT) ===\n')
pendientes = []
for _, row in df.iterrows():
    cuit = str(row['CUIT para ingresar']).strip()
    if cuit not in cuits_procesados:
        pendientes.append(row)

for i, row in enumerate(pendientes):
    print(f"  {i+1}. {row['Cliente']} - CUIT: {row['CUIT para ingresar']}")

print(f'\n✅ Procesados: {len(cuits_procesados)}')
print(f'⏳ Pendientes: {len(pendientes)}')
print(f'📊 Total: {len(df)}')

