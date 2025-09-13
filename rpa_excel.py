import pandas as pd
import shutil
from datetime import datetime
from pathlib import Path

BASE = Path("c:\\Users\\Usuario\\Desktop\\RPA")
ARQUIVO_ATUAL = BASE / "Controle_Despesas.xlsx"
PASTA_HISTORICO = BASE / "historico"
PASTA_RELATORIOS = BASE / "relatorios"

PASTA_HISTORICO.mkdir(parents=True, exist_ok=True)
PASTA_RELATORIOS.mkdir(parents=True, exist_ok=True)

df = pd.read_excel(ARQUIVO_ATUAL)
print("Planilha lida com sucesso!")
print(df.head())

data_str = datetime.now().strftime("%Y-%m-%d")
backup_path = PASTA_HISTORICO / f"dados_{data_str}.xlsx"
shutil.copy2(ARQUIVO_ATUAL, backup_path)
print(f"Backup salvo em: {backup_path}")

# Reinicia dados mantendo formatação
from openpyxl import load_workbook

wb = load_workbook(ARQUIVO_ATUAL)
ws = wb.active

for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
    for cell in row:
        cell.value = None

wb.save(ARQUIVO_ATUAL)
print(f"Arquivo {ARQUIVO_ATUAL} reiniciado mantendo cabeçalho e formatação.")
