"""
=============================================================
  CONTROLE DE ESTOQUE COM ALERTA DE QUANTIDADE BAIXA
  Desenvolvido por: [Pedro Cassiano]
  Descrição: Lê uma planilha de estoque, identifica produtos
             com quantidade abaixo do mínimo e gera um
             relatório de alertas em Excel automaticamente.
=============================================================
"""

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime


# ─────────────────────────────────────────
#   CONFIGURAÇÕES
# ─────────────────────────────────────────
ARQUIVO_ENTRADA = "estoque.xlsx"       # Planilha com os dados de estoque
ARQUIVO_SAIDA   = "relatorio_alertas.xlsx"  # Relatório gerado automaticamente


# ─────────────────────────────────────────
#   DADOS DE EXEMPLO (simulando planilha real)
# ─────────────────────────────────────────
ESTOQUE_EXEMPLO = [
    {"Produto": "Parafuso M6",         "Categoria": "Fixadores",    "Quantidade": 12,  "Mínimo": 50,  "Unidade": "un"},
    {"Produto": "Óleo Lubrificante 1L", "Categoria": "Lubrificantes","Quantidade": 3,   "Mínimo": 10,  "Unidade": "lt"},
    {"Produto": "Rolamento 6205",       "Categoria": "Rolamentos",   "Quantidade": 8,   "Mínimo": 5,   "Unidade": "un"},
    {"Produto": "Correia V A-42",       "Categoria": "Correias",     "Quantidade": 2,   "Mínimo": 8,   "Unidade": "un"},
    {"Produto": "Porca M8",             "Categoria": "Fixadores",    "Quantidade": 200, "Mínimo": 100, "Unidade": "un"},
    {"Produto": "Graxa Industrial",     "Categoria": "Lubrificantes","Quantidade": 1,   "Mínimo": 5,   "Unidade": "kg"},
    {"Produto": "Chave Allen 5mm",      "Categoria": "Ferramentas",  "Quantidade": 4,   "Mínimo": 3,   "Unidade": "un"},
    {"Produto": "Vedação O-Ring 10mm",  "Categoria": "Vedações",     "Quantidade": 0,   "Mínimo": 20,  "Unidade": "un"},
    {"Produto": "Mangueira Hidráulica", "Categoria": "Hidráulicos",  "Quantidade": 15,  "Mínimo": 10,  "Unidade": "m"},
    {"Produto": "Filtro de Ar",         "Categoria": "Filtros",      "Quantidade": 2,   "Mínimo": 6,   "Unidade": "un"},
]


# ─────────────────────────────────────────
#   FUNÇÕES
# ─────────────────────────────────────────

def classificar_alerta(quantidade, minimo):
    """Classifica o nível de alerta do produto."""
    if quantidade == 0:
        return "CRÍTICO"
    elif quantidade < minimo * 0.5:
        return "URGENTE"
    elif quantidade < minimo:
        return "ATENÇÃO"
    else:
        return "OK"


def calcular_reposicao(quantidade, minimo):
    """Calcula quanto precisa repor para atingir o mínimo."""
    reposicao = minimo - quantidade
    return reposicao if reposicao > 0 else 0


def gerar_planilha_estoque():
    """Cria a planilha de estoque de entrada com dados de exemplo."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Estoque"

    # Cabeçalho
    cabecalho = ["Produto", "Categoria", "Quantidade", "Mínimo", "Unidade"]
    header_fill = PatternFill(start_color="2E4057", end_color="2E4057", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    for col, titulo in enumerate(cabecalho, 1):
        cell = ws.cell(row=1, column=col, value=titulo)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Dados
    for row, item in enumerate(ESTOQUE_EXEMPLO, 2):
        ws.cell(row=row, column=1, value=item["Produto"])
        ws.cell(row=row, column=2, value=item["Categoria"])
        ws.cell(row=row, column=3, value=item["Quantidade"])
        ws.cell(row=row, column=4, value=item["Mínimo"])
        ws.cell(row=row, column=5, value=item["Unidade"])

        # Destaca linhas com estoque baixo
        if item["Quantidade"] < item["Mínimo"]:
            fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
            for col in range(1, 6):
                ws.cell(row=row, column=col).fill = fill

    # Ajusta largura das colunas
    larguras = [28, 18, 14, 10, 10]
    for col, largura in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(col)].width = largura

    ws.row_dimensions[1].height = 25
    wb.save(ARQUIVO_ENTRADA)
    print(f"✅ Planilha de estoque criada: {ARQUIVO_ENTRADA}")


def gerar_relatorio_alertas():
    """Lê o estoque e gera o relatório de alertas."""
    # Carrega planilha de entrada
    wb_entrada = openpyxl.load_workbook(ARQUIVO_ENTRADA)
    ws_entrada = wb_entrada.active

    # Lê os dados
    produtos = []
    for row in ws_entrada.iter_rows(min_row=2, values_only=True):
        if row[0]:
            produtos.append({
                "Produto":    row[0],
                "Categoria":  row[1],
                "Quantidade": row[2],
                "Mínimo":     row[3],
                "Unidade":    row[4],
            })

    # Filtra apenas os que precisam de atenção
    alertas = [p for p in produtos if p["Quantidade"] < p["Mínimo"]]
    ok      = [p for p in produtos if p["Quantidade"] >= p["Mínimo"]]

    # ── Cria relatório ──
    wb = openpyxl.Workbook()

    # ── ABA 1: Resumo ──
    ws_resumo = wb.active
    ws_resumo.title = "📊 Resumo"

    # Cores
    cor_titulo   = PatternFill(start_color="2E4057", end_color="2E4057", fill_type="solid")
    cor_critico  = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
    cor_urgente  = PatternFill(start_color="FFD8B1", end_color="FFD8B1", fill_type="solid")
    cor_atencao  = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
    cor_ok       = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    cor_cabec    = PatternFill(start_color="048A81", end_color="048A81", fill_type="solid")

    fonte_branca = Font(color="FFFFFF", bold=True, size=11)
    fonte_titulo = Font(color="FFFFFF", bold=True, size=14)
    borda = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )

    # Título do relatório
    ws_resumo.merge_cells("A1:G1")
    titulo_cell = ws_resumo["A1"]
    titulo_cell.value = "📦 RELATÓRIO DE CONTROLE DE ESTOQUE"
    titulo_cell.fill = cor_titulo
    titulo_cell.font = fonte_titulo
    titulo_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_resumo.row_dimensions[1].height = 35

    # Data de geração
    ws_resumo.merge_cells("A2:G2")
    data_cell = ws_resumo["A2"]
    data_cell.value = f"Gerado em: {datetime.now().strftime('%d/%m/%Y às %H:%M')}"
    data_cell.font = Font(italic=True, color="666666")
    data_cell.alignment = Alignment(horizontal="center")

    # Cards de resumo — alinhados às colunas da tabela
    cor_card_total  = PatternFill(start_color="E8F4FD", end_color="E8F4FD", fill_type="solid")
    cor_card_alerta = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
    cor_card_ok     = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")

    ws_resumo.merge_cells("A4:B4")
    ws_resumo["A4"] = f"Total de Produtos: {len(produtos)}"
    ws_resumo["A4"].font = Font(bold=True, size=11)
    ws_resumo["A4"].fill = cor_card_total
    ws_resumo["A4"].alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 3):  # A e B
        ws_resumo.cell(row=4, column=col).border = borda

    ws_resumo.merge_cells("C4:E4")
    ws_resumo["C4"] = f"Produtos em Alerta: {len(alertas)}"
    ws_resumo["C4"].font = Font(bold=True, size=11)
    ws_resumo["C4"].fill = cor_card_alerta
    ws_resumo["C4"].alignment = Alignment(horizontal="center", vertical="center")
    for col in range(3, 6):  # C, D e E
        ws_resumo.cell(row=4, column=col).border = borda

    ws_resumo.merge_cells("F4:G4")
    ws_resumo["F4"] = f"Produtos OK: {len(ok)}"
    ws_resumo["F4"].font = Font(bold=True, size=11)
    ws_resumo["F4"].fill = cor_card_ok
    ws_resumo["F4"].alignment = Alignment(horizontal="center", vertical="center")
    for col in range(6, 8):  # F e G
        ws_resumo.cell(row=4, column=col).border = borda

    ws_resumo.row_dimensions[4].height = 25

    # Cabeçalho da tabela
    cabecalho = ["Produto", "Categoria", "Qtd Atual", "Qtd Mínima", "Repor", "Unidade", "Status"]
    for col, titulo in enumerate(cabecalho, 1):
        cell = ws_resumo.cell(row=6, column=col, value=titulo)
        cell.fill = cor_cabec
        cell.font = fonte_branca
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borda
    ws_resumo.row_dimensions[6].height = 22

    # Dados dos alertas
    linha = 7
    criticos = urgentes = atencoes = 0

    for p in sorted(alertas, key=lambda x: x["Quantidade"]):
        alerta = classificar_alerta(p["Quantidade"], p["Mínimo"])
        repor  = calcular_reposicao(p["Quantidade"], p["Mínimo"])

        if alerta == "CRÍTICO": criticos += 1;  cor_linha = cor_critico
        elif alerta == "URGENTE": urgentes += 1; cor_linha = cor_urgente
        else: atencoes += 1;                     cor_linha = cor_atencao

        dados = [p["Produto"], p["Categoria"], p["Quantidade"],
                 p["Mínimo"], repor, p["Unidade"], alerta]

        for col, valor in enumerate(dados, 1):
            cell = ws_resumo.cell(row=linha, column=col, value=valor)
            cell.fill = cor_linha
            cell.border = borda
            cell.alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center")

        ws_resumo.row_dimensions[linha].height = 20
        linha += 1

    # Largura das colunas
    larguras = [30, 18, 12, 12, 10, 10, 16]
    for col, larg in enumerate(larguras, 1):
        ws_resumo.column_dimensions[get_column_letter(col)].width = larg

    # ── ABA 2: Todos os Produtos ──
    ws_todos = wb.create_sheet("📋 Todos os Produtos")

    cabecalho2 = ["Produto", "Categoria", "Qtd Atual", "Qtd Mínima", "Unidade", "Status"]
    for col, titulo in enumerate(cabecalho2, 1):
        cell = ws_todos.cell(row=1, column=col, value=titulo)
        cell.fill = cor_cabec
        cell.font = fonte_branca
        cell.alignment = Alignment(horizontal="center")
        cell.border = borda

    for row, p in enumerate(sorted(produtos, key=lambda x: x["Categoria"]), 2):
        alerta = classificar_alerta(p["Quantidade"], p["Mínimo"])
        if alerta == "CRÍTICO":   cor_l = cor_critico
        elif alerta == "URGENTE": cor_l = cor_urgente
        elif alerta == "ATENÇÃO": cor_l = cor_atencao
        else:                     cor_l = cor_ok

        dados = [p["Produto"], p["Categoria"], p["Quantidade"], p["Mínimo"], p["Unidade"], alerta]
        for col, valor in enumerate(dados, 1):
            cell = ws_todos.cell(row=row, column=col, value=valor)
            cell.fill = cor_l
            cell.border = borda
            cell.alignment = Alignment(horizontal="center" if col > 1 else "left")

    larguras2 = [30, 18, 12, 12, 10, 16]
    for col, larg in enumerate(larguras2, 1):
        ws_todos.column_dimensions[get_column_letter(col)].width = larg

    wb.save(ARQUIVO_SAIDA)

    # ── Resumo no terminal ──
    print("\n" + "="*55)
    print("  📦 CONTROLE DE ESTOQUE — RESULTADO")
    print("="*55)
    print(f"  Total de produtos analisados : {len(produtos)}")
    print(f"  🔴 Crítico (sem estoque)     : {criticos}")
    print(f"  🟠 Urgente (< 50% do mínimo) : {urgentes}")
    print(f"  🟡 Atenção (abaixo do mínimo): {atencoes}")
    print(f"  🟢 OK                        : {len(ok)}")
    print("="*55)
    print(f"\n✅ Relatório gerado: {ARQUIVO_SAIDA}")
    print("\nProdutos que precisam de reposição:")
    for p in sorted(alertas, key=lambda x: x["Quantidade"]):
        repor = calcular_reposicao(p["Quantidade"], p["Mínimo"])
        print(f"  • {p['Produto']:<28} Repor: {repor} {p['Unidade']}")


# ─────────────────────────────────────────
#   EXECUÇÃO
# ─────────────────────────────────────────
if __name__ == "__main__":
    print("🚀 Iniciando controle de estoque...\n")
    gerar_planilha_estoque()   # Cria planilha de entrada com dados de exemplo
    gerar_relatorio_alertas()  # Lê a planilha e gera o relatório
