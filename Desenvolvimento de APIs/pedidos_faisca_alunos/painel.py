"""Painel de pedidos da Metalúrgica Faísca, feito com Streamlit.

Rode com:   python -m streamlit run painel.py
O navegador abre em http://localhost:8501. Deixe o painel aberto enquanto programa:
salve o arquivo e clique em "Rerun" (canto superior direito) para ver a mudança.

ORDEM DE TRABALHO (continua depois do PASSO 6 do automacao.py):
  PASSO 7   carregar_pedidos()    lê a planilha e calcula as colunas novas
  PASSO 8   aplicar_filtros()     filtros de cliente e situação na barra lateral
  PASSO 9   mostrar_numeros()     os 4 números do topo
  PASSO 10  mostrar_graficos()    os 3 gráficos
  PASSO 11  mostrar_tabelas()     a tabela dos atrasados e a de todos os pedidos

O painel só LÊ a planilha. Quem muda os dados é o robô (automacao.py).
"""
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

PLANILHA = Path(__file__).parent / "pedidos.xlsx"


# ===========================================================================
# PASSO 7 de 11 · carregar_pedidos()
# Igual ao PASSO 4 do robô, com mais três colunas calculadas.
# ===========================================================================
def carregar_pedidos():
    """Lê a planilha e devolve a tabela com valor_total, atrasado e mes."""
    # 7.1  pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    # 7.2  Coluna valor_total = quantidade * preco_unitario (como no PASSO 4)
    pedidos['valor_total'] = pedidos['quantidade'] * pedidos['preco_unitario']
    hoje = pd.Timestamp(date.today())
    # 7.3  Coluna atrasado (True ou False): situacao diferente de "entregue" E prazo menor que hoje
    #      hoje = pd.Timestamp(date.today())
    pedidos['atrasado'] = (pedidos['situacao'] != "entregue") & (pedidos['prazo'] < hoje )
    # 7.4  Coluna mes, para o gráfico por mês:  pedidos["data_pedido"].dt.strftime("%Y-%m")
    # 7.5  POR ÚLTIMO, tire o 00:00:00 das datas, para a tabela ficar limpa:
    #      for coluna in ["data_pedido", "prazo", "entregue_em"]:
    #          pedidos[coluna] = pedidos[coluna].dt.date
    #      (por último porque o 7.3 precisa das datas ainda no formato do pandas)
    pedidos['mes'] = pedidos['data_pedido'].dt.strftime("%Y-%m")
    for coluna in ['data_pedido', 'prazo', 'entregue_em']:
        pedidos[coluna] = pedidos[coluna].dt.date
    # 7.6  return pedidos
    # TESTE: o aviso amarelo some e aparecem os avisos azuis dos próximos passos.
    return pedidos                                             # sem tabela, o painel para aqui


# ===========================================================================
# PASSO 8 de 11 · aplicar_filtros(pedidos)
# ===========================================================================
def aplicar_filtros(pedidos):
    """Desenha os filtros na barra lateral e devolve só os pedidos escolhidos."""
    # 8.1 Caixa de clientes na barra lateral (vazia quer dizer "todos"):
    clientes = st.sidebar.multiselect("Clientes", sorted(pedidos["cliente"].unique()), placeholder="Todos")
    
    # 8.2 Faça o mesmo para "Situação", com a lista ["aberto", "em produção", "entregue"]
    situacoes = st.sidebar.multiselect("Situação", ["aberto", "em produção", "entregue"], placeholder="Todas")
    
    # 8.3 Botão de recarregar:
    st.sidebar.button("Recarregar planilha")
    
    # 8.4 Se algum cliente foi escolhido:
    if clientes:
        pedidos = pedidos[pedidos["cliente"].isin(clientes)]
        
    # 8.5 Faça o mesmo para as situações
    if situacoes:
        pedidos = pedidos[pedidos["situacao"].isin(situacoes)]
        
    # 8.6 Devolve o DataFrame filtrado
    return pedidos


# ===========================================================================
# PASSO 9 de 11 · mostrar_numeros(pedidos)
# ===========================================================================
# PASSO 9 · Números do topo
def mostrar_numeros(pedidos):
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Pedidos", len(pedidos))
    c2.metric("Peças", int(pedidos["quantidade"].sum()))
    c3.metric("Faturamento (R$)", f"{pedidos['valor_total'].sum():,.0f}".replace(",", "."))
    c4.metric("Atrasados", int(pedidos["atrasado"].sum()))



# ===========================================================================
# PASSO 10 de 11 · mostrar_graficos(pedidos)
# ===========================================================================
# PASSO 10 · Gráficos
def mostrar_graficos(pedidos):
    esquerda, direita = st.columns(2)
    esquerda.subheader("Faturamento por mês (R$)")
    esquerda.bar_chart(pedidos.groupby("mes")["valor_total"].sum())
    direita.subheader("Peças por cliente")
    direita.bar_chart(pedidos.groupby("cliente")["quantidade"].sum())
    st.subheader("Pedidos por situação")
    st.bar_chart(pedidos["situacao"].value_counts())



# ===========================================================================
# PASSO 11 de 11 · mostrar_tabelas(pedidos)
# ===========================================================================

# PASSO 11 · Tabelas
def mostrar_tabelas(pedidos):
    st.subheader("Pedidos atrasados")
    atrasados = pedidos[pedidos["atrasado"]]
    st.dataframe(atrasados[["numero", "cliente", "peca", "quantidade", "prazo", "situacao"]], hide_index=True)
    st.subheader("Todos os pedidos")
    st.dataframe(pedidos, hide_index=True)


# ---------------------------------------------------------------------------
# O painel chama os passos em ordem. Este trecho já está pronto: NÃO precisa mexer.
# ---------------------------------------------------------------------------
st.set_page_config(page_title="Pedidos Faísca", layout="wide")
st.title("Pedidos da Metalúrgica Faísca - Enzo Ramiro")
pedidos = carregar_pedidos()            # PASSO 7
if pedidos is None:
    st.warning("Comece pelo PASSO 7: a função carregar_pedidos() no painel.py.")
    st.stop()
pedidos = aplicar_filtros(pedidos)      # PASSO 8
mostrar_numeros(pedidos)                # PASSO 9
mostrar_graficos(pedidos)               # PASSO 10
mostrar_tabelas(pedidos)                # PASSO 11
