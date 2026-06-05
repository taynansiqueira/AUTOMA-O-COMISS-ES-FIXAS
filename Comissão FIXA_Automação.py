import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font

# ==========================================
# 1. LOCALIZAR ARQUIVO EXCEL
# ==========================================

arquivos_excel = [
    arquivo
    for arquivo in os.listdir()
    if arquivo.endswith(".xlsx")
    and not arquivo.startswith("~$")
]

if len(arquivos_excel) == 0:
    raise Exception(
        "Nenhum arquivo Excel encontrado na pasta."
    )

arquivo = arquivos_excel[0]

print(f"Arquivo encontrado: {arquivo}")

# ==========================================
# 2. ABRIR PLANILHA
# ==========================================

df = pd.read_excel(arquivo)

# ==========================================
# 3. DEFINIR NOME DO ARQUIVO DE SAÍDA
# (Valor da célula B2)
# ==========================================

nome_saida = str(df.iloc[0, 1]).strip()

for caractere in r'\/:*?"<>|':
    nome_saida = nome_saida.replace(caractere, "")

arquivo_saida = f"{nome_saida}.xlsx"

# ==========================================
# 4. CONVERTER NÚMEROS ARMAZENADOS COMO TEXTO
# ==========================================

for coluna in df.columns:
    try:
        df[coluna] = pd.to_numeric(
            df[coluna],
            errors="ignore"
        )
    except:
        pass

# ==========================================
# 5. MOVER Dt.fatur. PARA COLUNA F
# ==========================================

col_dt_fatur = df.pop("Dt.fatur.")
df.insert(5, "Dt.fatur.", col_dt_fatur)

# ==========================================
# 6. MOVER Cen.lucro PARA COLUNA N
# ==========================================

col_cen_lucro = df.pop("Cen.lucro")

if len(df.columns) >= 13:
    df.insert(13, "Cen.lucro", col_cen_lucro)
else:
    df[len(df.columns)] = col_cen_lucro

# ==========================================
# 7. CRIAR COLUNA COMPANY ENTRE L E M
# ==========================================

pos_company = min(12, len(df.columns))

df.insert(
    pos_company,
    "Company",
    "AFSAS"
)

# ==========================================
# 8. RENOMEAR COLUNAS
# ==========================================

df.columns = [
    "Cod",
    "Agente",
    "Cod",
    "Cliente",
    "Factura",
    "Fecha",
    "Cod",
    "Producto",
    "Mont",
    "Rate",
    "Mon",
    "Moneda",
    "Company",
    "Profit Center"
]

# ==========================================
# 9. SALVAR TEMPORARIAMENTE
# ==========================================

df.to_excel(
    arquivo_saida,
    index=False
)

# ==========================================
# 10. ABRIR COM OPENPYXL
# ==========================================

wb = load_workbook(arquivo_saida)
ws = wb.active

# ==========================================
# 11. IDENTIFICAR ÚLTIMA LINHA
# ==========================================

ultima_linha = ws.max_row

# ==========================================
# 12. INSERIR SOMA NA COLUNA I
# ==========================================

linha_total = ultima_linha + 1

ws[f"I{linha_total}"] = (
    f"=SUM(I2:I{ultima_linha})"
)

# ==========================================
# 13. DEFINIR ESTILOS
# ==========================================

cor_roxa = PatternFill(
    fill_type="solid",
    start_color="993366",
    end_color="993366"
)

fonte_branca = Font(
    color="FFFFFF",
    bold=True
)

# ==========================================
# 14. PINTAR CABEÇALHO
# ==========================================

for coluna in range(1, 15):

    celula = ws.cell(
        row=1,
        column=coluna
    )

    celula.fill = cor_roxa
    celula.font = fonte_branca

# ==========================================
# 15. PINTAR LINHA TOTAL
# ==========================================

for coluna in range(1, 15):

    celula = ws.cell(
        row=linha_total,
        column=coluna
    )

    celula.fill = cor_roxa
    celula.font = fonte_branca

# ==========================================
# 16. CENTRALIZAR TODAS AS CÉLULAS
# ==========================================

for linha in ws.iter_rows():

    for celula in linha:

        celula.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

# ==========================================
# 17. FORMATAR FECHA (COLUNA F)
# ==========================================

for linha in range(2, linha_total):

    ws[f"F{linha}"].number_format = "dd/mm/yyyy"

# ==========================================
# 18. FORMATAR MONT (COLUNA I)
# ==========================================

for linha in range(2, linha_total):

    ws[f"I{linha}"].number_format = "#,##0.00"

# ==========================================
# 19. SALVAR
# ==========================================

wb.save(arquivo_saida)

print(
    f"Processamento concluído com sucesso!\nArquivo gerado: {arquivo_saida}"
)