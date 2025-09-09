import openpyxl
from tkinter import Tk
from tkinter.filedialog import askopenfilename
import os

# Abre uma janela para selecionar o arquivo Excel
Tk().withdraw()  # esconde a janela principal
caminho = askopenfilename(title="Selecione a planilha Excel",
                          filetypes=[("Arquivos Excel", "*.xlsx")])

if not caminho:
    print("❌ Nenhum arquivo selecionado. Saindo...")
    exit()

# Mensagem de boas-vindas
print(f"\n👋 Bem-vindo, Monalisa! Você selecionou a planilha: {os.path.basename(caminho)}\n")

# Abre a planilha
try:
    wb = openpyxl.load_workbook(caminho)
except PermissionError:
    print("❌ Não foi possível abrir o arquivo. Feche o Excel e tente novamente.")
    exit()

ws = wb.active

# Inputs
amostra = input("Digite Amostra Controle: ")
hemacias = input("Digite o valor de Hemácias: ")
leucocitos = input("Digite o valor de Leucócitos: ")
hemoglobina = input("Digite o valor de Hemoglobina: ")
Hematocrito = input("Digite o valor de Hematócrito: ")
vcm = input("Digite o valor de VCM: ")
plaquetas = input("Digite o valor de Plaquetas: ")

dados = [amostra, hemacias, leucocitos, hemoglobina, Hematocrito, vcm, plaquetas]
colunas = ["A", "B", "C", "D", "E", "F", "G"]

# Função para pegar a célula "principal" se for merged
def get_celula_principal(cell):
    for merged in ws.merged_cells.ranges:
        if cell.coordinate in merged:
            return ws[merged.start_cell.coordinate]
    return cell

# Procura a primeira linha disponível em qualquer coluna
linha = None
for i in range(5, ws.max_row + 1):
    for col in colunas:
        cell = get_celula_principal(ws[f"{col}{i}"])
        if cell.value in (None, "", "Disponível"):
            linha = i
            break
    if linha is not None:
        break

# Se não encontrou linha disponível, adiciona nova linha no final
if linha is None:
    linha = ws.max_row + 1

# Preenche todas as colunas na mesma linha
for col, valor in zip(colunas, dados):
    cell = get_celula_principal(ws[f"{col}{linha}"])
    cell.value = valor

# Tenta salvar
try:
    wb.save(caminho)
except PermissionError:
    print("❌ Não foi possível salvar. Feche o arquivo Excel e tente novamente.")
    exit()

print(f"\n✅ Resultados salvos com sucesso na linha {linha} da planilha: {os.path.basename(caminho)}")
print("👍 Obrigado por usar o script!")
