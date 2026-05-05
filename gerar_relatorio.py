"""
Automação de Relatórios de Chamados de TI
==========================================
Consolida logs mensais de chamados em um relatório Excel profissional,
com análises por categoria, técnico, SLA e tendências.

Uso:
    python scripts/gerar_relatorio.py
    python scripts/gerar_relatorio.py --entrada data/logs --saida reports/relatorio.xlsx
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import (Alignment, Border, Font, GradientFill,
                              PatternFill, Side)
from openpyxl.utils import get_column_letter

# ──────────────────────────────────────────────
# Paleta de cores
# ──────────────────────────────────────────────
COR_PRIMARIA   = "1F4E79"  # azul escuro
COR_SECUNDARIA = "2E75B6"  # azul médio
COR_ACENTO     = "70AD47"  # verde
COR_ALERTA     = "FF0000"  # vermelho
COR_AVISO      = "FFC000"  # amarelo
COR_CABECALHO  = "D6E4F0"  # azul claro
COR_LINHA_PAR  = "EBF3FB"  # azul bem claro
COR_BRANCO     = "FFFFFF"
COR_CINZA      = "F2F2F2"


# ──────────────────────────────────────────────
# Helpers de formatação
# ──────────────────────────────────────────────

def estilo_cabecalho(cell, negrito=True, tamanho=11, cor_fundo=COR_PRIMARIA, cor_fonte=COR_BRANCO):
    cell.font = Font(name="Arial", bold=negrito, size=tamanho, color=cor_fonte)
    cell.fill = PatternFill("solid", fgColor=cor_fundo)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def estilo_titulo(cell, texto: str, tamanho=16):
    cell.value = texto
    cell.font = Font(name="Arial", bold=True, size=tamanho, color=COR_PRIMARIA)
    cell.alignment = Alignment(horizontal="left", vertical="center")


def borda_fina():
    lado = Side(style="thin", color="CCCCCC")
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def aplicar_zebra(ws, linha_inicio, linha_fim, col_inicio, col_fim):
    for row in ws.iter_rows(min_row=linha_inicio, max_row=linha_fim,
                             min_col=col_inicio, max_col=col_fim):
        num_linha = row[0].row
        cor = COR_LINHA_PAR if num_linha % 2 == 0 else COR_BRANCO
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=cor)
            cell.border = borda_fina()
            cell.font = Font(name="Arial", size=10)


def auto_largura(ws, extra=4):
    for col in ws.columns:
        max_len = max((len(str(c.value)) for c in col if c.value), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + extra, 50)


# ──────────────────────────────────────────────
# Leitura e consolidação dos CSVs
# ──────────────────────────────────────────────

def carregar_logs(pasta: Path) -> pd.DataFrame:
    arquivos = sorted(pasta.glob("chamados_*.csv"))
    if not arquivos:
        sys.exit(f"[ERRO] Nenhum arquivo CSV encontrado em: {pasta}")

    frames = []
    for arq in arquivos:
        df = pd.read_csv(arq, parse_dates=["Data_Abertura", "Data_Encerramento"])
        df["Arquivo_Origem"] = arq.name
        frames.append(df)
        print(f"  ✓ {arq.name}  ({len(df)} chamados)")

    df_total = pd.concat(frames, ignore_index=True)
    df_total["Mes"] = df_total["Data_Abertura"].dt.to_period("M").astype(str)
    df_total["Semana"] = df_total["Data_Abertura"].dt.isocalendar().week
    return df_total


# ──────────────────────────────────────────────
# Abas do relatório
# ──────────────────────────────────────────────

def aba_dashboard(wb, df: pd.DataFrame):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3

    # Título
    ws.merge_cells("B2:L3")
    estilo_titulo(ws["B2"], "📊  RELATÓRIO CONSOLIDADO DE CHAMADOS DE TI", tamanho=18)
    ws["B2"].fill = PatternFill("solid", fgColor=COR_CABECALHO)

    ws["B4"] = f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  Período: {df['Mes'].min()} a {df['Mes'].max()}  |  Total de chamados: {len(df)}"
    ws["B4"].font = Font(name="Arial", size=10, color="666666", italic=True)

    # KPIs
    kpis = [
        ("Total de Chamados", len(df), COR_SECUNDARIA),
        ("Resolvidos", len(df[df["Status"] == "Resolvido"]), COR_ACENTO),
        ("Dentro do SLA", len(df[df["Dentro_SLA"] == "Sim"]), "375623"),
        ("Fora do SLA", len(df[df["Dentro_SLA"] == "Não"]), COR_ALERTA),
        ("Tempo Médio (h)", round(df["Tempo_Resolucao_Horas"].mean(), 1), COR_AVISO),
        ("Satisfação Média", round(df["Satisfacao"].mean(), 2), COR_PRIMARIA),
    ]

    col = 2
    for titulo, valor, cor in kpis:
        ws.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
        ws.merge_cells(start_row=7, start_column=col, end_row=7, end_column=col + 1)

        c_titulo = ws.cell(6, col, titulo)
        c_titulo.font = Font(name="Arial", bold=True, size=9, color=COR_BRANCO)
        c_titulo.fill = PatternFill("solid", fgColor=cor)
        c_titulo.alignment = Alignment(horizontal="center")

        c_valor = ws.cell(7, col, valor)
        c_valor.font = Font(name="Arial", bold=True, size=20, color=cor)
        c_valor.fill = PatternFill("solid", fgColor=COR_CINZA)
        c_valor.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[7].height = 40

        col += 2

    # Mini-tabela: Top 5 por categoria
    linha = 10
    ws["B10"] = "Top Categorias"
    ws["B10"].font = Font(name="Arial", bold=True, size=12, color=COR_PRIMARIA)

    top_cat = df["Categoria"].value_counts().head(5)
    for i, (cat, qtd) in enumerate(top_cat.items(), start=1):
        ws.cell(linha + i, 2, f"{i}. {cat}").font = Font(name="Arial", size=10)
        ws.cell(linha + i, 3, qtd).font = Font(name="Arial", bold=True, size=10, color=COR_SECUNDARIA)

    # Mini-tabela: SLA por prioridade
    ws["F10"] = "SLA por Prioridade"
    ws["F10"].font = Font(name="Arial", bold=True, size=12, color=COR_PRIMARIA)
    sla_prio = df.groupby("Prioridade")["Dentro_SLA"].apply(lambda x: f"{(x=='Sim').mean()*100:.0f}%")
    for i, (prio, pct) in enumerate(sla_prio.items(), start=1):
        ws.cell(linha + i, 6, prio).font = Font(name="Arial", size=10)
        ws.cell(linha + i, 7, pct).font = Font(name="Arial", bold=True, size=10, color=COR_ACENTO)

    ws.sheet_properties.tabColor = COR_PRIMARIA


def aba_dados_brutos(wb, df: pd.DataFrame):
    ws = wb.create_sheet("Dados Brutos")

    colunas = ["ID", "Data_Abertura", "Data_Encerramento", "Categoria",
               "Descricao", "Prioridade", "Status", "Tecnico",
               "Departamento", "Tempo_Resolucao_Horas", "Dentro_SLA", "Satisfacao", "Mes"]

    # Cabeçalho
    for col_idx, col_name in enumerate(colunas, start=1):
        c = ws.cell(1, col_idx, col_name.replace("_", " "))
        estilo_cabecalho(c)
        ws.column_dimensions[get_column_letter(col_idx)].width = 20

    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}1"

    # Dados
    for row_idx, row in df[colunas].iterrows():
        for col_idx, valor in enumerate(row, start=1):
            c = ws.cell(row_idx + 2, col_idx, valor)
            c.font = Font(name="Arial", size=9)
            c.border = borda_fina()
            c.alignment = Alignment(vertical="center")
            if df.columns[col_idx - 1] == "Dentro_SLA":
                c.font = Font(name="Arial", size=9,
                              color=COR_ACENTO if valor == "Sim" else COR_ALERTA,
                              bold=True)

    aplicar_zebra(ws, 2, len(df) + 1, 1, len(colunas))
    ws.sheet_properties.tabColor = "2E75B6"


def aba_por_categoria(wb, df: pd.DataFrame):
    ws = wb.create_sheet("Por Categoria")
    ws.sheet_view.showGridLines = False

    estilo_titulo(ws["A1"], "Análise por Categoria")

    pivot = df.groupby("Categoria").agg(
        Total=("ID", "count"),
        Resolvidos=("Status", lambda x: (x == "Resolvido").sum()),
        Dentro_SLA=("Dentro_SLA", lambda x: (x == "Sim").sum()),
        Tempo_Medio_h=("Tempo_Resolucao_Horas", "mean"),
        Satisfacao_Media=("Satisfacao", "mean"),
    ).round(2).reset_index()

    colunas = list(pivot.columns)
    for col_idx, nome in enumerate(colunas, start=1):
        c = ws.cell(3, col_idx, nome.replace("_", " "))
        estilo_cabecalho(c)

    ws.row_dimensions[3].height = 28

    for row_idx, row in pivot.iterrows():
        for col_idx, valor in enumerate(row, start=1):
            ws.cell(row_idx + 4, col_idx, valor).border = borda_fina()

    aplicar_zebra(ws, 4, len(pivot) + 3, 1, len(colunas))
    auto_largura(ws)

    # Gráfico de barras
    chart = BarChart()
    chart.type = "col"
    chart.title = "Chamados por Categoria"
    chart.y_axis.title = "Quantidade"
    chart.style = 10
    chart.width = 18
    chart.height = 12

    data_ref = Reference(ws, min_col=2, max_col=2, min_row=3, max_row=len(pivot) + 3)
    cats_ref = Reference(ws, min_col=1, min_row=4, max_row=len(pivot) + 3)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, f"H3")

    ws.sheet_properties.tabColor = COR_ACENTO


def aba_por_tecnico(wb, df: pd.DataFrame):
    ws = wb.create_sheet("Por Técnico")
    ws.sheet_view.showGridLines = False
    estilo_titulo(ws["A1"], "Desempenho por Técnico")

    pivot = df.groupby("Tecnico").agg(
        Total=("ID", "count"),
        Resolvidos=("Status", lambda x: (x == "Resolvido").sum()),
        Dentro_SLA=("Dentro_SLA", lambda x: (x == "Sim").sum()),
        Pct_SLA=("Dentro_SLA", lambda x: f"{(x=='Sim').mean()*100:.1f}%"),
        Tempo_Medio_h=("Tempo_Resolucao_Horas", "mean"),
        Satisfacao_Media=("Satisfacao", "mean"),
    ).round(2).reset_index().sort_values("Total", ascending=False)

    colunas = list(pivot.columns)
    for col_idx, nome in enumerate(colunas, start=1):
        c = ws.cell(3, col_idx, nome.replace("_", " "))
        estilo_cabecalho(c)
    ws.row_dimensions[3].height = 28

    for row_idx, row in enumerate(pivot.itertuples(index=False), start=4):
        for col_idx, valor in enumerate(row, start=1):
            c = ws.cell(row_idx, col_idx, valor)
            c.border = borda_fina()
            c.font = Font(name="Arial", size=10)

    aplicar_zebra(ws, 4, len(pivot) + 3, 1, len(colunas))
    auto_largura(ws)
    ws.sheet_properties.tabColor = "375623"


def aba_tendencia_mensal(wb, df: pd.DataFrame):
    ws = wb.create_sheet("Tendência Mensal")
    ws.sheet_view.showGridLines = False
    estilo_titulo(ws["A1"], "Evolução Mensal de Chamados")

    mensal = df.groupby("Mes").agg(
        Total=("ID", "count"),
        Resolvidos=("Status", lambda x: (x == "Resolvido").sum()),
        Dentro_SLA=("Dentro_SLA", lambda x: (x == "Sim").sum()),
        Tempo_Medio_h=("Tempo_Resolucao_Horas", "mean"),
        Satisfacao_Media=("Satisfacao", "mean"),
    ).round(2).reset_index()

    colunas = list(mensal.columns)
    for col_idx, nome in enumerate(colunas, start=1):
        c = ws.cell(3, col_idx, nome.replace("_", " "))
        estilo_cabecalho(c)
    ws.row_dimensions[3].height = 28

    for row_idx, row in mensal.iterrows():
        for col_idx, valor in enumerate(row, start=1):
            ws.cell(row_idx + 4, col_idx, valor).border = borda_fina()

    aplicar_zebra(ws, 4, len(mensal) + 3, 1, len(colunas))
    auto_largura(ws)

    # Gráfico de linha
    chart = LineChart()
    chart.title = "Evolução Mensal"
    chart.style = 10
    chart.y_axis.title = "Chamados"
    chart.width = 22
    chart.height = 14

    data_ref = Reference(ws, min_col=2, max_col=2, min_row=3, max_row=len(mensal) + 3)
    cats_ref = Reference(ws, min_col=1, min_row=4, max_row=len(mensal) + 3)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, "H3")

    ws.sheet_properties.tabColor = COR_AVISO


# ──────────────────────────────────────────────
# Orquestrador principal
# ──────────────────────────────────────────────

def gerar_relatorio(pasta_entrada: Path, arquivo_saida: Path):
    print("\n🔍  Lendo logs de chamados...")
    df = carregar_logs(pasta_entrada)
    print(f"    Total consolidado: {len(df)} chamados\n")

    print("📝  Gerando relatório Excel...")
    arquivo_saida.parent.mkdir(parents=True, exist_ok=True)

    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)

    aba_dashboard(wb, df)
    aba_dados_brutos(wb, df)
    aba_por_categoria(wb, df)
    aba_por_tecnico(wb, df)
    aba_tendencia_mensal(wb, df)

    wb.save(arquivo_saida)
    print(f"\n✅  Relatório salvo em: {arquivo_saida}")
    print(f"    Abas criadas: {', '.join([ws.title for ws in wb.worksheets])}")


def main():
    parser = argparse.ArgumentParser(description="Automação de Relatórios de Chamados de TI")
    parser.add_argument("--entrada", default="data/logs", help="Pasta com CSVs de chamados")
    parser.add_argument("--saida", default="reports/relatorio_chamados.xlsx", help="Caminho do relatório Excel")
    args = parser.parse_args()

    base = Path(__file__).parent.parent
    gerar_relatorio(
        pasta_entrada=base / args.entrada,
        arquivo_saida=base / args.saida,
    )


if __name__ == "__main__":
    main()
