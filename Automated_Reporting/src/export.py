from pathlib import Path
import pandas as pd

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import SeriesLabel


BASE_DIR = Path(__file__).resolve().parent.parent
PASTA_RELATORIOS = BASE_DIR / "reports"


# =====================================================
# FORMATAÇÃO DOS GRÁFICOS
# =====================================================

def formatar_grafico(grafico, titulo, eixo_x, eixo_y, tipo="col"):

    grafico.type = tipo
    grafico.style = 10
    grafico.title = titulo
    grafico.y_axis.title = eixo_y
    grafico.x_axis.title = eixo_x
    grafico.height = 9
    grafico.width = 17
    grafico.grouping = "clustered"
    grafico.overlap = 0
    grafico.legend.position = "b"


def nomear_series(grafico, nomes):

    for serie, nome in zip(grafico.series, nomes):
        serie.tx = SeriesLabel(v=nome)


# =====================================================
# INDICADORES OPERACIONAIS
# =====================================================

def calcular_indicadores(evolyx, ia):

    interacoes = (
        evolyx["total_interacoes"].sum()
        + ia["total_interacoes"].sum()
    )

    cpcs = (
        evolyx["total_cpc"].sum()
        + ia["total_cpc"].sum()
    )

    acordos = (
        evolyx["acordos_gerados"].sum()
        + ia["acordos_gerados"].sum()
    )

    erros = (
        evolyx["erros_fluxo"].sum()
        + evolyx["erros_api"].sum()
        + ia["erros_fluxo"].sum()
        + ia["erros_api"].sum()
    )

    taxa_erros = (
        erros / interacoes * 100
        if interacoes > 0 else 0
    )

    duracao_total = (
        (
            evolyx["total_interacoes"]
            * evolyx["duracao_media_seg"]
        ).sum()
        +
        (
            ia["total_interacoes"]
            * ia["duracao_media_seg"]
        ).sum()
    )

    duracao_media = (
        duracao_total / interacoes
        if interacoes > 0 else 0
    )

    return {
        "interacoes": interacoes,
        "cpcs": cpcs,
        "acordos": acordos,
        "taxa_erros": taxa_erros,
        "duracao_media": duracao_media
    }


# =====================================================
# CRIAÇÃO DO DASHBOARD
# =====================================================

def criar_dashboard(planilha, dados):

    planilha.sheet_view.showGridLines = False
    planilha.sheet_view.zoomScale = 80

    geral = dados["Indicadores Gerais"].iloc[0]

    evolyx = dados["Performance EVOLYX"]
    ia = dados["Performance IA"]
    carteiras = planilha.parent["Carteiras"]

    indicadores = calcular_indicadores(evolyx, ia)

    # TÍTULO
    planilha.merge_cells("B2:Q3")

    titulo = planilha["B2"]
    titulo.value = "EVOLYX | DASHBOARD EXECUTIVO"

    titulo.font = Font(
        name="Arial",
        size=20,
        bold=True,
        color="FFFFFF"
    )

    titulo.fill = PatternFill(
        fill_type="solid",
        fgColor="17365D"
    )

    titulo.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    # =================================================
    # KPIs GERAIS
    # =================================================

    kpis_gerais = [
        ("B5", "B6", "CASOS ANALISADOS", geral["total_casos"]),
        ("F5", "F6", "CARTEIRAS", geral["total_carteiras"]),
        ("J5", "J6", "SALDO TOTAL", geral["saldo_total_atualizado"]),
        ("N5", "N6", "CASOS PAGOS (%)", geral["percentual_casos_pagos"])
    ]

    # =================================================
    # KPIs OPERACIONAIS
    # =================================================

    kpis_operacionais = [
        ("B8", "B9", "INTERAÇÕES", indicadores["interacoes"]),
        ("F8", "F9", "CPCS", indicadores["cpcs"]),
        ("J8", "J9", "ACORDOS GERADOS", indicadores["acordos"]),
        ("N8", "N9", "TAXA DE ERROS (%)", indicadores["taxa_erros"]),
        ("R8", "R9", "DURAÇÃO MÉDIA (SEG)", indicadores["duracao_media"])
    ]

    for celula_titulo, celula_valor, nome, valor in (
        kpis_gerais + kpis_operacionais
    ):

        planilha[celula_titulo] = nome

        planilha[celula_titulo].font = Font(
            bold=True,
            color="FFFFFF",
            size=9
        )

        planilha[celula_titulo].fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )

        planilha[celula_titulo].alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

        planilha[celula_valor] = valor

        planilha[celula_valor].font = Font(
            bold=True,
            size=14,
            color="17365D"
        )

        planilha[celula_valor].alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # Formatação numérica
    planilha["J6"].number_format = '"R$" #,##0.00'
    planilha["N6"].number_format = '0.00"%"'
    planilha["N9"].number_format = '0.00"%"'
    planilha["R9"].number_format = '0.0" s"'

    # =================================================
    # REFERÊNCIAS DAS ABAS
    # =================================================

    evolyx_aba = planilha.parent["Performance EVOLYX"]
    ia_aba = planilha.parent["Performance IA"]

    categorias = Reference(
        carteiras,
        min_col=1,
        min_row=2,
        max_row=carteiras.max_row
    )

    categorias_performance = Reference(
        evolyx_aba,
        min_col=1,
        min_row=2,
        max_row=evolyx_aba.max_row
    )

    # =================================================
    # GRÁFICO 1 - SALDO POR CARTEIRA
    # =================================================

    grafico_saldo = BarChart()

    formatar_grafico(
        grafico_saldo,
        "Saldo atualizado por carteira",
        "Saldo (R$)",
        "Carteiras",
        "bar"
    )

    grafico_saldo.legend = None

    valores = Reference(
        carteiras,
        min_col=3,
        min_row=1,
        max_row=carteiras.max_row
    )

    grafico_saldo.add_data(
        valores,
        titles_from_data=True
    )

    grafico_saldo.set_categories(categorias)

    planilha.add_chart(grafico_saldo, "B12")

    # =================================================
    # GRÁFICO 2 - CONVERSÃO EVOLYX X IA
    # =================================================

    grafico_conversao = BarChart()

    formatar_grafico(
        grafico_conversao,
        "Conversão por carteira | EVOLYX x IA",
        "Carteiras",
        "Conversão (%)"
    )

    for origem in [evolyx_aba, ia_aba]:

        valores = Reference(
            origem,
            min_col=7,
            min_row=2,
            max_row=origem.max_row
        )

        grafico_conversao.add_data(
            valores,
            from_rows=False
        )

    nomear_series(
        grafico_conversao,
        ["EVOLYX", "IA"]
    )

    grafico_conversao.set_categories(
        categorias_performance
    )

    grafico_conversao.y_axis.numFmt = '0.00"%"'

    planilha.add_chart(grafico_conversao, "K12")

    # =================================================
    # GRÁFICO 3 - ERROS OPERACIONAIS
    # =================================================

    grafico_erros = BarChart()

    formatar_grafico(
        grafico_erros,
        "Erros operacionais | EVOLYX x IA",
        "Carteiras",
        "Quantidade de erros"
    )

    for origem, coluna in [
        (evolyx_aba, 4),
        (evolyx_aba, 5),
        (ia_aba, 4),
        (ia_aba, 5)
    ]:

        valores = Reference(
            origem,
            min_col=coluna,
            min_row=2,
            max_row=origem.max_row
        )

        grafico_erros.add_data(
            valores,
            from_rows=False
        )

    nomear_series(
        grafico_erros,
        [
            "EVOLYX - Fluxo",
            "EVOLYX - API",
            "IA - Fluxo",
            "IA - API"
        ]
    )

    grafico_erros.set_categories(
        categorias_performance
    )

    planilha.add_chart(grafico_erros, "B30")

    # =================================================
    # GRÁFICO 4 - ACORDOS GERADOS
    # =================================================

    grafico_acordos = BarChart()

    formatar_grafico(
        grafico_acordos,
        "Acordos gerados | EVOLYX x IA",
        "Carteiras",
        "Quantidade de acordos"
    )

    for origem in [evolyx_aba, ia_aba]:

        valores = Reference(
            origem,
            min_col=6,
            min_row=2,
            max_row=origem.max_row
        )

        grafico_acordos.add_data(
            valores,
            from_rows=False
        )

    nomear_series(
        grafico_acordos,
        ["EVOLYX", "IA"]
    )

    grafico_acordos.set_categories(
        categorias_performance
    )

    planilha.add_chart(grafico_acordos, "K30")

    # =================================================
    # ORGANIZAÇÃO VISUAL
    # =================================================

    for coluna in range(2, 20):
        planilha.column_dimensions[
            get_column_letter(coluna)
        ].width = 17

    planilha.column_dimensions["J"].width = 25
    planilha.column_dimensions["R"].width = 23

    planilha.row_dimensions[2].height = 28
    planilha.row_dimensions[3].height = 28
    planilha.row_dimensions[6].height = 30
    planilha.row_dimensions[9].height = 30

    planilha.freeze_panes = "B5"


# =====================================================
# EXPORTAÇÃO PARA EXCEL
# =====================================================

def exportar_excel(dados, nome_arquivo):

    PASTA_RELATORIOS.mkdir(exist_ok=True)

    caminho = PASTA_RELATORIOS / nome_arquivo

    with pd.ExcelWriter(
        caminho,
        engine="openpyxl"
    ) as writer:

        # Dashboard como primeira aba
        dashboard = writer.book.create_sheet(
            "Dashboard",
            0
        )

        # Exportação das abas de dados
        for nome_aba, dataframe in dados.items():

            dataframe.to_excel(
                writer,
                sheet_name=nome_aba,
                index=False
            )

            planilha = writer.sheets[nome_aba]

            # Cabeçalho
            for celula in planilha[1]:

                celula.fill = PatternFill(
                    fill_type="solid",
                    fgColor="17365D"
                )

                celula.font = Font(
                    color="FFFFFF",
                    bold=True,
                    size=11
                )

                celula.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

            # Colunas
            for coluna in planilha.columns:

                letra = get_column_letter(
                    coluna[0].column
                )

                nome_coluna = str(
                    coluna[0].value
                ).lower()

                maior_tamanho = max(
                    len(str(celula.value or ""))
                    for celula in coluna
                )

                planilha.column_dimensions[letra].width = min(
                    maior_tamanho + 4,
                    35
                )

                for celula in coluna[1:]:

                    celula.alignment = Alignment(
                        vertical="center"
                    )

                    if any(
                        termo in nome_coluna
                        for termo in [
                            "saldo",
                            "valor",
                            "ticket",
                            "divida"
                        ]
                    ):

                        celula.number_format = '"R$" #,##0.00'

                    elif any(
                        termo in nome_coluna
                        for termo in [
                            "pct",
                            "percentual",
                            "conversao"
                        ]
                    ):

                        celula.number_format = '0.00"%"'

            planilha.freeze_panes = "A2"
            planilha.auto_filter.ref = planilha.dimensions
            planilha.row_dimensions[1].height = 30
            planilha.sheet_view.showGridLines = False
            planilha.sheet_view.zoomScale = 90

        # Montagem do Dashboard
        criar_dashboard(dashboard, dados)

        # Abrir na primeira aba
        writer.book.active = 0

    print(
        f"Relatório gerado com sucesso: {caminho}"
    )