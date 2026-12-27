import pandas as pd
from src.connection import conectar_banco


def extrair_dados(query):

    conexao = conectar_banco()

    try:
        dados = pd.read_sql_query(query, conexao)

        return dados

    finally:
        conexao.close()