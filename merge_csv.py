# python merge_csv.py 

import pandas as pd
from openpyxl import load_workbook
from copy import copy

# =====================
# CONFIGURAÇÃO
# =====================
arquivo1 = "SISMA-PF.csv"
arquivo2 = "SISMA-PFI.csv"
modelo = "modelo.xlsx"
output_file = "data.xlsx"
chave = "organisationunitid"

# =====================
# 1. LER CSVs
# =====================
df1 = pd.read_csv(arquivo1)
df2 = pd.read_csv(arquivo2)

# =====================
# 2. LER MODELO (TRADUÇÃO)
# =====================
modelo_df = pd.read_excel(modelo, header=None)

# linha 1 = inglês (final)
# linha 2 = português (original)
traducao = dict(zip(modelo_df.iloc[1], modelo_df.iloc[0]))

# =====================
# 3. FILTRAR COLUNAS DO df2
# =====================
idx = df2.columns.get_loc("perioddescription")
cols_para_trazer = df2.columns[idx + 1:]

df2_filtrado = df2[[chave] + list(cols_para_trazer)]

# =====================
# 4. MERGE
# =====================
resultado = df1.merge(df2_filtrado, on=chave, how="left")

# =====================
# 5. RENOMEAR COLUNAS
# =====================
resultado = resultado.rename(columns=traducao)

# =====================
# 6. EXPORTAR PARA EXCEL
# =====================
resultado.to_excel(output_file, index=False)

# =====================
# 7. LER CORES DO MODELO
# =====================
wb_modelo = load_workbook(modelo)
ws_modelo = wb_modelo.active

cores = {}

for col in range(1, ws_modelo.max_column + 1):
    header_en = ws_modelo.cell(row=1, column=col).value
    fill = ws_modelo.cell(row=1, column=col).fill

    if header_en:
        cores[header_en] = fill

# =====================
# 8. APLICAR CORES (SÓ HEADER)
# =====================
wb = load_workbook(output_file)
ws = wb.active

header_map = {cell.value: cell.column for cell in ws[1]}

def clone_fill(fill):
    if fill is None or fill.fill_type is None:
        return None
    return copy(fill)

for col_name, col_idx in header_map.items():
    if col_name in cores:
        safe_fill = clone_fill(cores[col_name])

        if safe_fill:
            ws.cell(row=1, column=col_idx).fill = safe_fill

# =====================
# 9. (OPCIONAL MAS RECOMENDADO)
# =====================
ws.freeze_panes = "A2"      # fixa header
ws.auto_filter.ref = ws.dimensions  # adiciona filtros

wb.save(output_file)

print("Ficheiro data.xlsx criado com sucesso (merge + tradução + cores no header).")