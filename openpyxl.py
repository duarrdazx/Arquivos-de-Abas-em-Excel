import openpyxl
import os

arquivo = ".xlsx"
wb = openpyxl.load_workbook(arquivo)

# Cria pasta de saída
saida = "Partes"
os.makedirs(saida, exist_ok=True)

for aba in wb.sheetnames:
    novo_wb = openpyxl.Workbook()
    nova_aba = novo_wb.active
    nova_aba.title = aba
    
    ws = wb[aba]
    for linha in ws.iter_rows(values_only=True):
        nova_aba.append(linha)
    
    novo_wb.save(os.path.join(saida, f"{aba}.xlsx"))

print("As abas foram salvas em arquivos separados na pasta 'Partes'.")
