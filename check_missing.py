import pandas as pd
from pathlib import Path

df = pd.read_excel('data/input/clientes.xlsx')
output = Path('data/output')
pdfs = {p.stem.split('_')[-1]: p.stem for p in output.glob('*.pdf')}

print(f'Total clientes en Excel: {len(df)}')
print(f'Total PDFs generados: {len(pdfs)}\n')

sin_pdf = []
for idx, row in df.iterrows():
    cuit = str(row['CUIT para ingresar'])
    if cuit not in pdfs:
        sin_pdf.append(f"{row['Cliente']} - {cuit}")

print(f'Clientes SIN PDF ({len(sin_pdf)}):')
for c in sin_pdf:
    print(f'  - {c}')
