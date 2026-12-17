"""ERP da Faísca: o backend do módulo Pedidos.

Rode com:   python app.py
Depois abra http://127.0.0.1:5000 no navegador. A página mostra o que ainda falta fazer.
Os dados ficam em pedidos.xlsx, nesta pasta. Só o backend mexe na planilha.
Para medir o progresso:   python -m pytest -v
"""
from datetime import date, datetime
from pathlib import Path

from flask import Flask, request
from openpyxl import Workbook, load_workbook

PASTA = Path(__file__).resolve().parent
PLANILHA = PASTA / "pedidos.xlsx"
COLUNAS = ["numero", "cliente", "peca", "quantidade", "prazo", "situacao", "criado_em"]
OBRIGATORIOS = ["numero", "cliente", "peca", "quantidade", "prazo"]
SITUACOES = ["aberto", "em produção", "entregue"]

# A pasta "pagina" guarda o HTML; o Flask entrega a página e a API no mesmo endereço
app = Flask(__name__, static_folder="pagina", static_url_path="")
app.json.ensure_ascii = False          # acentos aparecem normais no JSON: "produção", e não códigos ç


# ---------------------------------------------------------------- planilha
def garantir_planilha():
    """Cria a planilha só com o cabeçalho, se ela ainda não existir. (Pronta.)"""
    if not PLANILHA.exists():
        livro = Workbook()
        aba = livro.active
        aba.title = "Pedidos"
        aba.append(COLUNAS)
        livro.save(PLANILHA)


def como_texto(valor):
    """Datas digitadas no Excel voltam como datetime; a API devolve sempre AAAA-MM-DD. (Pronta.)"""
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    return valor

# 1. LER OS PEDIDOS COM UM GET
def ler_pedidos():
    """Devolve a lista de pedidos da planilha; cada pedido é um dicionário."""
    garantir_planilha()
    # TODO (terça) 1. Abra a planilha com load_workbook(PLANILHA) e pegue a aba ativa (.active)
    aba_pedidos = load_workbook(PLANILHA).active #(capturar os dados da primeira aba)
    
    # TODO (terça) 2. Percorra as linhas a partir da 2ª: aba.iter_rows(min_row=2, values_only=True)
    pedidos = []
    for linha in aba_pedidos.iter_rows(min_row=2, values_only=True):
        
        # 3. Linha vazia no meio da planilha: pula para a próxima
        if linha[0] is None:
            continue
        
        ## [Pedido, cliente.... ] > 007, joãozinho -> {"pedido": 007, "cliente": "joãozinho"}
        pedido = dict(zip(COLUNAS, linha))
        
        ## Converte "AAAA-MM-DD"
        pedido['prazo'] = como_texto(pedido['prazo'])
        
        pedidos.append(pedido)
        
    return pedidos


def gravar_pedido(pedido):
    """Acrescenta um pedido no fim da planilha."""
    # TODO (terça) Abra a planilha, acrescente uma linha com os valores na ordem de COLUNAS (aba.append) e salve
    garantir_planilha()

    planilha = load_workbook(PLANILHA)
    
    valores = [pedido[coluna] for coluna in COLUNAS]

    planilha.active.append(valores)

    planilha.save(PLANILHA)

    

def atualizar_situacao(numero, situacao):
    """Muda a situação do pedido e devolve o pedido atualizado, ou None se não existir."""
    # TODO (quarta) Percorra aba.iter_rows(min_row=2) SEM values_only, ache a linha cujo número bate,
    #               troque a célula da coluna "situacao" (COLUNAS.index), salve e devolva o pedido como dicionário
    garantir_planilha()
    planilha = load_workbook(PLANILHA)
    aba = planilha.active
    idx_situacao = COLUNAS.index("situacao")

    for linha in aba.iter_rows(min_row=2):
        # Compara como string para evitar erro caso o Excel tenha salvo o número como int
        if str(linha[0].value) == str(numero):
            linha[idx_situacao].value = situacao
            planilha.save(PLANILHA)

            # Monta o dicionário atualizado para devolver na API
            valores = [celula.value for celula in linha]
            pedido = dict(zip(COLUNAS, valores))
            pedido["numero"] = str(pedido["numero"])
            pedido["prazo"] = como_texto(pedido["prazo"])
            return pedido

    return None
# ---------------------------------------------------------------- regras
def validar(dados, pedidos):
    """Devolve a mensagem de erro, ou None quando o pedido está certo."""
    # TODO (quarta) Recuse, com uma mensagem clara para o usuário:
    #   - campo de OBRIGATORIOS vazio ou faltando
    #   - quantidade que não é número inteiro, ou menor que 1
    #   - prazo fora do formato AAAA-MM-DD (dica: date.fromisoformat dentro de try)
    #   - número de pedido que já existe em pedidos
    return None                                            # por enquanto aceita tudo


# ---------------------------------------------------------------- rotas
@app.get("/")
def pagina():
    return app.send_static_file("index.html")             # (Pronta.)


@app.get("/api/pedidos")
def listar():
    # TODO (terça) Devolva a lista de ler_pedidos(): o Flask transforma a lista em JSON sozinho
    return ler_pedidos()


@app.post("/api/pedidos")
def cadastrar():
    dados = request.get_json(silent=True) or {}            # o que a página mandou, como dicionário
    erro = validar(dados, ler_pedidos())

    if erro:
        return {"erro": erro}, 400
    # TODO (terça) 2. Monte o pedido: os campos de OBRIGATORIOS (quantidade como int), situacao "aberto"
    #                 e criado_em com datetime.now().strftime("%Y-%m-%d %H:%M")
    pedido = {
        "numero": str(dados['numero']).strip(),
        "cliente": str(dados['cliente']).strip(),
        "peca": str(dados['peca']).strip(),
        "quantidade": int(dados['quantidade']),
        "prazo": str(dados['prazo']),
        "situacao": "aberto",
        "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M")
    }

    gravar_pedido(pedido)
    return pedido, 201

@app.patch("/api/pedidos/<numero>")
def mudar_situacao(numero):
    dados = request.get_json(silent=True) or {}
    situacao = dados.get("situacao")

    if situacao not in SITUACOES:
        return {"erro": f"Situação inválida. Escolha entre: {', '.join(SITUACOES)}."}, 400

    pedido = atualizar_situacao(numero, situacao)
    if pedido is None:
        return {"erro": f"Pedido {numero} não encontrado."}, 404

    return pedido


# TODO (quarta) Planilha aberta no Excel: tire o # das 3 linhas abaixo e escreva a mensagem para o usuário
# @app.errorhandler(PermissionError)
# def planilha_aberta(erro):
#     return {"erro": "..."}, 503


if __name__ == "__main__":
    garantir_planilha()
    # threaded=False: um pedido por vez, então dois robôs nunca gravam na planilha ao mesmo tempo
    app.run(debug=True, threaded=False)
