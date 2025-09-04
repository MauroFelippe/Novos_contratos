import pandas as pd
import re
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# Caminhos dos arquivos
arquivo_cod = r"C:\Users\8102082\Downloads\Checagem novos contratos\RV FINAL QUADRO 1 2025.06.xlsx"
arquivo_dados = r"C:\Users\8102082\Downloads\Checagem novos contratos\CONTRATOS 2026.xlsx"
arquivo_rel = r"C:\Users\8102082\Downloads\Checagem novos contratos\Relatório Consulta Banco Gestor.xlsx"
saida = r"C:\Users\8102082\Downloads\Checagem novos contratos\Arquivos\Pagamentos 06.2025.1.xlsx"

# Extrai o mês da competência
nome_arquivo_cod = os.path.basename(arquivo_cod)
match_competencia = re.search(r"\d{4}\.(\d{2})", nome_arquivo_cod)
competencia = match_competencia.group(1) if match_competencia else "??"

# Lê os arquivos
df_cod = pd.read_excel(arquivo_cod, header=6)
df_dados = pd.read_excel(arquivo_dados, header=0)
df_rel = pd.read_excel(arquivo_rel, header=8)

# Garante que os campos são strings
df_cod['Cód. Contrato'] = df_cod['Cód. Contrato'].astype(str).str.strip()
df_dados['CCEE'] = df_dados['CCEE'].astype(str).str.strip()
df_rel['Codigo_CCEE'] = df_rel['Codigo_CCEE'].astype(str).str.strip()

# Base de resultado
df_resultado = df_dados[['CCEE']].copy()
df_resultado['Existe'] = df_resultado['CCEE'].isin(df_cod['Cód. Contrato']).map({True: 'Sim', False: 'Não'})

# --- Normalização e tratamento de negativos nas colunas P ---
cols_p = ['P1_P (R$)', 'P2_P (R$)', 'P3_P (R$)']

# Garante numérico
for c in cols_p:
    if c in df_cod.columns:
        df_cod[c] = pd.to_numeric(df_cod[c], errors='coerce').fillna(0)
    else:
        df_cod[c] = 0.0

# Zera valores negativos nas P APENAS para contratos != 1459082
mask_145 = df_cod['Cód. Contrato'] == '1459082'
df_cod.loc[~mask_145, cols_p] = df_cod.loc[~mask_145, cols_p].clip(lower=0)

# Soma ajustada
df_cod['Valor Relatório (RV)'] = df_cod[cols_p].sum(axis=1)

# Totais por contrato
totais_por_contrato = df_cod.groupby('Cód. Contrato')['Valor Relatório (RV)'].sum().to_dict()
df_resultado['Valor Relatório (RV)'] = df_resultado['CCEE'].map(totais_por_contrato).fillna(0)

# Competência
df_resultado['Competência'] = competencia

# Totais do RelPers por CCEE no mês de competência
if competencia.isdigit():
    df_rel_mes = df_rel[df_rel['Mes_Competencia'] == int(competencia)].copy()
else:
    df_rel_mes = df_rel.copy()

valores_relatorio = df_rel_mes.groupby('Codigo_CCEE')['Valor_liquido'].sum().to_dict()
df_resultado['Total R$'] = df_resultado['CCEE'].map(valores_relatorio).fillna(0)

# Empresa_contraparte
map_empresas = (
    df_rel_mes.dropna(subset=['Empresa_contraparte'])
    .groupby('Codigo_CCEE')['Empresa_contraparte']
    .first()
    .to_dict()
)
df_resultado['Empresa_contraparte'] = df_resultado['CCEE'].map(map_empresas)

# Coluna SAP vazia
df_resultado['SAP'] = ""

# Diferença
df_resultado['Diferença R$'] = (df_resultado['Valor Relatório (RV)'] - df_resultado['Total R$']).round(2)

# --- Reordena colunas na ordem desejada ---
ordem = [
    'CCEE',
    'Existe',
    'Competência',
    'Valor Relatório (RV)',
    'Total R$',
    'Diferença R$',
    'Empresa_contraparte',
    'SAP'
]
ordem_final = [c for c in ordem if c in df_resultado.columns] + [c for c in df_resultado.columns if c not in ordem]
df_resultado = df_resultado[ordem_final]

# Salva para Excel
df_resultado.to_excel(saida, index=False)

# ---------------- Formatação Excel ----------------
wb = load_workbook(saida)
ws = wb.active
ws.freeze_panes = "A2"

# Estilos
header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
header_font = Font(bold=True)
center_align = Alignment(horizontal="center", vertical="center")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

# Mapa de cabeçalhos -> índice (1-based)
headers = [cell.value for cell in ws[1]]
idx_por_nome = {h: i+1 for i, h in enumerate(headers)}

# Formatação geral + cabeçalho
for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
    for cell in row:
        if cell.row == 1:
            cell.fill = header_fill
            cell.font = header_font
        cell.alignment = center_align
        cell.border = thin_border

# Formata colunas monetárias
cols_moeda = ['Valor Relatório (RV)', 'Total R$', 'Diferença R$']
for nome in cols_moeda:
    if nome in idx_por_nome:
        col_idx = idx_por_nome[nome]
        for cell in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
            for c in cell:
                c.number_format = 'R$ #,##0.00'

# Destaque vermelho para Diferença |valor| > 1
if 'Diferença R$' in idx_por_nome:
    dif_idx = idx_por_nome['Diferença R$']
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=dif_idx)
        try:
            if abs(float(cell.value)) > 1:
                cell.fill = red_fill
        except:
            pass

# Ajusta largura das colunas
for col_cells in ws.columns:
    max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
    ws.column_dimensions[get_column_letter(col_cells[0].column)].width = max_len + 2

wb.save(saida)
print("✅ Resultado final gerado com sucesso na ordem de colunas desejada!")
