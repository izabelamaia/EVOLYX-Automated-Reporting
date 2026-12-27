from src.extraction import extrair_dados
from src.export import exportar_excel

try:

    print("\nINICIANDO AUTOMATED REPORTING...")

    # 1. Indicadores gerais
    print("\nExtraindo indicadores gerais...")

    geral = extrair_dados("""
        SELECT *
        FROM dbo.vw_kpis_gerais
    """)

    # 2. Análise de carteiras
    print("Extraindo carteiras...")

    carteiras = extrair_dados("""
        SELECT *
        FROM dbo.vw_resumo_carteira
        ORDER BY SIST_carteira
    """)

    # 3. Performance EVOLYX
    print("Extraindo performance EVOLYX...")

    evolyx = extrair_dados("""
        SELECT *
        FROM dbo.vw_resumo_evolyx
        ORDER BY Carteira
    """)

    # 4. Performance IA
    print("Extraindo performance IA...")

    ia = extrair_dados("""
        SELECT *
        FROM dbo.vw_resumo_ia
        ORDER BY Carteira
    """)

    # Organização dos dados
    relatorios = {
        "Indicadores Gerais": geral,
        "Carteiras": carteiras,
        "Performance EVOLYX": evolyx,
        "Performance IA": ia
    }

    # Exportação para Excel
    exportar_excel(
        relatorios,
        "Automated_Reporting.xlsx"
    )

    print("\nPROCESSO FINALIZADO COM SUCESSO!")

except Exception as erro:

    print("\nERRO NO PROCESSAMENTO:", erro)