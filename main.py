import openpyxl
import requests
import time
# Script para buscar e adicionar a razão social ao lado de CNPJs em uma planilha.

ARQUIVO_ORIGINAL = "{Nome do Arquivo}"
ARQUIVO_SAIDA = "{Nome do Arquivo}"
TOKEN = "" #Api Gratuita não precisa do Token

def buscar_razao_social(cnpj):
    url = f"https://publica.cnpj.ws/cnpj/{cnpj}"
    headers = {"x_api_token": TOKEN}

    try:
        resp = requests.get(url, headers=headers, timeout=10)
        if resp.status_code == 200:
            jason = resp.json()
            return jason.get("razao_social") or "Não encontrado"
        else:
            return "Não encontrado"
        
    except:
        return "Não encontrado"

abrir_arquivo = openpyxl.load_workbook(ARQUIVO_ORIGINAL)

pegar_ativo = abrir_arquivo.active

col_cnpj = 14
col_razao = 15
pegar_ativo.cell(row=1, column=col_razao, value="Nome/razão social")

contador = 0

for row in range(2, pegar_ativo.max_row + 1):
    cnpj = str(pegar_ativo.cell(row=row, column=col_cnpj).value or "").strip().zfill(14)
    if not cnpj.isdigit() or len(cnpj) != 14:
        nome = "Não encontrado"
    else:
        if contador > 0 and contador % 3 == 0:
            print("Aguardando 70 segundos para respeitar o limite da API...")
            time.sleep(70)

        nome = buscar_razao_social(cnpj)
        contador += 1

    pegar_ativo.cell(row=row, column=col_razao, value=nome)
    print(f"{row-1}: {cnpj} → {nome}")
    time.sleep(1)

abrir_arquivo.save(ARQUIVO_SAIDA)
print("Arquivo salvo com sucesso!")
