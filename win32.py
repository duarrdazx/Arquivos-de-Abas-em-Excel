import os
import win32com.client as win32

# Caminho do arquivo original
arquivo = r"C:\caminho\para\entrada.xlsx"

# Pasta de saída
saida = r"C:\caminho\para\saida"
os.makedirs(saida, exist_ok=True)

# Abre o Excel e deixa em segundo plano
excel = win32.gencache.EnsureDispatch("Excel.Application")
excel.Visible = False

wb = excel.Workbooks.Open(arquivo)

# Para cada aba
for sheet in wb.Sheets:
    # Cria novo workbook só com a aba
    sheet.Copy()
    novo_wb = excel.ActiveWorkbook
    nome_arquivo = os.path.join(saida, f"{sheet.Name}.xlsx")
    novo_wb.SaveAs(nome_arquivo, FileFormat=51)  # 51 = xlsx
    novo_wb.Close(False)

wb.Close(False)
excel.Quit()

print("Abas salvas com sucesso!")
