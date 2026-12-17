"""Recomeça do zero: cria a planilha pedidos.xlsx e o arquivo novos_pedidos.csv.

Arquivo PRONTO: não precisa mexer nele.
Rode sempre que quiser voltar ao começo:   python gerar_pedidos.py
As datas são calculadas a partir de hoje, então a planilha está sempre "atual".
"""
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

PASTA = Path(__file__).resolve().parent
PLANILHA = PASTA / "pedidos.xlsx"
NOVOS = PASTA / "novos_pedidos.csv"
# Pedidos que "chegaram" de fora para o robô importar. Três têm erro de propósito.
TEXTO_NOVOS = """numero;cliente;peca;quantidade;prazo
OP-2001;Agro Sul;Bucha 40 mm;400;2027-01-08
OP-2002;Ômega Máquinas;Eixo 25 mm;250;2027-01-12
OP-2003;Bombas Litoral;Flange 80 mm;60;2027-01-15
OP-2004;Tratores Vale;Pino guia 10 mm;0;2027-01-10
OP-2002;Ômega Máquinas;Eixo 25 mm;250;2027-01-12
OP-2005;Usinagem Paraná;Eixo 40 mm;100;2027-01-20
"""
COLUNAS = ["numero", "data_pedido", "cliente", "peca", "maquina", "quantidade",
           "preco_unitario", "prazo", "situacao", "entregue_em"]
CLIENTES = ["Ômega Máquinas", "Agro Sul", "Usinagem Paraná", "Tratores Vale", "Hidráulica Norte", "Bombas Litoral"]
PECAS = {                                   # peça: (máquina, preço por peça em R$)
    "Eixo 25 mm": ("TORNO-01", 38.50),
    "Eixo 32 mm": ("TORNO-01", 52.00),
    "Pino guia 10 mm": ("TORNO-02", 6.80),
    "Bucha 40 mm": ("PRENSA-01", 22.00),
    "Flange 80 mm": ("FRESA-01", 95.00),
}


def gerar(quantidade_pedidos=90, semente=2026):
    sorteio = random.Random(semente)
    hoje = date.today()
    pedidos = []
    for i in range(quantidade_pedidos):
        data_pedido = hoje - timedelta(days=sorteio.randint(1, 120))
        prazo = data_pedido + timedelta(days=sorteio.randint(10, 30))
        peca = sorteio.choice(list(PECAS))
        maquina, preco = PECAS[peca]
        entregue_em = None
        if prazo < hoje - timedelta(days=5) and sorteio.random() < 0.9:
            situacao = "entregue"                                    # a maioria dos antigos já saiu
            entregue_em = prazo + timedelta(days=sorteio.randint(-7, 3))   # alguns saem atrasados
            entregue_em = min(entregue_em, hoje)
        elif sorteio.random() < 0.6:
            situacao = "em produção"
        else:
            situacao = "aberto"
        pedidos.append([f"OP-{1001 + i}", data_pedido, sorteio.choice(CLIENTES), peca, maquina,
                        sorteio.randrange(50, 801, 10), preco, prazo, situacao, entregue_em])
    pedidos.sort(key=lambda p: p[1])                                 # do pedido mais antigo ao mais novo
    for i, pedido in enumerate(pedidos):
        pedido[0] = f"OP-{1001 + i}"                                 # numeração segue a ordem das datas
    return pedidos


if __name__ == "__main__":
    livro = Workbook()
    aba = livro.active
    aba.title = "Pedidos"
    aba.append(COLUNAS)
    for pedido in gerar():
        aba.append(pedido)
    for celula in aba[1]:
        celula.font = Font(bold=True)
    for coluna in ("B", "H", "J"):                                   # datas no formato brasileiro
        for celula in aba[coluna][1:]:
            celula.number_format = "DD/MM/YYYY"
    for celula in aba["G"][1:]:
        celula.number_format = '"R$" #,##0.00'
    for coluna, largura in zip("ABCDEFGHIJ", [10, 12, 18, 16, 11, 11, 13, 12, 12, 12]):
        aba.column_dimensions[coluna].width = largura
    aba.freeze_panes = "A2"                                          # cabeçalho sempre visível
    livro.save(PLANILHA)
    NOVOS.write_text(TEXTO_NOVOS, encoding="utf-8")
    print(f"Planilha criada: {PLANILHA.name} com {aba.max_row - 1} pedidos")
    print(f"Arquivo criado: {NOVOS.name} com 6 pedidos novos para o robô importar")
