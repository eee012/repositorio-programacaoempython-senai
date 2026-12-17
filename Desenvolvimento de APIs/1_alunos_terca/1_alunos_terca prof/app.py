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


# ---------------------------------------------------------------- ordem de fazer
# Cada rota depende de uma função da planilha, então a função vem antes da rota que usa ela.
# Depois de cada passo, recarregue a página e rode  python -m pytest -v  para ver mais testes passando.
#
#   Prontas: garantir_planilha(), como_texto() e a rota "/" que entrega a página
#
#   TERÇA
#   PASSO 1  ler_pedidos()           lê a planilha                     (a página e o GET usam)
#   PASSO 2  listar()                GET /api/pedidos                  -> a página mostra os pedidos
#   PASSO 3  gravar_pedido()         escreve uma linha na planilha     (o POST usa)
#   PASSO 4  cadastrar()             POST /api/pedidos                 -> o formulário da página funciona
#
#   QUARTA
#   PASSO 5  validar()               regras do pedido                  (o POST passa a recusar dado errado)
#   PASSO 6  atualizar_situacao()    muda uma célula da planilha       (o PATCH usa)
#   PASSO 7  mudar_situacao()        PATCH /api/pedidos/<numero>       -> a caixa de situação funciona
#   PASSO 8  planilha_aberta()       erro do Excel vira mensagem clara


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


# PASSO 1 (terça) · Ler a planilha. Vem primeiro porque tudo depende dela:
# o GET mostra o que ela devolve e o POST usa para saber quais números já existem
def ler_pedidos():
    """Devolve a lista de pedidos da planilha; cada pedido é um dicionário."""
    garantir_planilha()

    # 1. Abre a planilha e pega a aba ativa (a primeira aba)
    aba = load_workbook(PLANILHA).active

    # 2. Percorre as linhas a partir da 2ª (a 1ª é o cabeçalho)
    #    values_only=True: cada linha vem como uma tupla de valores, ex.: ("OP-0101", "Agro Sul", ...)
    pedidos = []
    for linha in aba.iter_rows(min_row=2, values_only=True):

        # 3. Linha vazia no meio da planilha: pula para a próxima
        if linha[0] is None:
            continue

        # 4. Junta o nome de cada coluna com o seu valor e vira um dicionário
        #    zip(["numero", "cliente"], ("OP-0101", "Agro Sul")) -> {"numero": "OP-0101", "cliente": "Agro Sul"}
        pedido = dict(zip(COLUNAS, linha))

        # 5. O Excel devolve a data como datetime: como_texto() converte para "AAAA-MM-DD"
        pedido["prazo"] = como_texto(pedido["prazo"])

        pedidos.append(pedido)

    # 6. Devolve a lista de dicionários
    return pedidos


# PASSO 3 (terça) · Escrever na planilha. Vem antes do POST (passo 4), que chama esta função
def gravar_pedido(pedido):
    """Acrescenta um pedido no fim da planilha."""
    garantir_planilha()

    # 1. Abre a planilha
    livro = load_workbook(PLANILHA)

    # 2. Coloca os valores na mesma ordem das colunas do cabeçalho (COLUNAS)
    valores = [pedido[coluna] for coluna in COLUNAS]

    # 3. Acrescenta a linha no fim da aba
    livro.active.append(valores)

    # 4. Salva o arquivo. Se o Excel estiver com a planilha aberta, aqui dá PermissionError
    livro.save(PLANILHA)


# PASSO 6 (quarta) · Alterar uma célula da planilha. Vem antes do PATCH (passo 7), que chama esta função
def atualizar_situacao(numero, situacao):
    """Muda a situação do pedido e devolve o pedido atualizado, ou None se não existir."""
    garantir_planilha()

    # 1. Abre a planilha
    livro = load_workbook(PLANILHA)

    # 2. Percorre as linhas SEM values_only: cada item é uma célula, e célula pode ser alterada
    for linha in livro.active.iter_rows(min_row=2):

        # 3. Procura a linha cujo número (1ª coluna) é igual ao número recebido
        if linha[0].value == numero:

            # 4. Troca o valor da célula da coluna "situacao" e salva
            linha[COLUNAS.index("situacao")].value = situacao
            livro.save(PLANILHA)

            # 5. Devolve o pedido atualizado como dicionário (igual ao ler_pedidos)
            pedido = dict(zip(COLUNAS, [celula.value for celula in linha]))
            pedido["prazo"] = como_texto(pedido["prazo"])
            return pedido

    # 6. Percorreu tudo e não achou: o pedido não existe
    return None


# ---------------------------------------------------------------- regras
# PASSO 5 (quarta) · Regras do pedido. Fica para depois do POST funcionar:
# primeiro o cadastro grava, depois ele aprende a recusar o que está errado
def validar(dados, pedidos):
    """Devolve a mensagem de erro, ou None quando o pedido está certo."""
    # 1. Nenhum campo obrigatório pode faltar nem vir só com espaços
    for campo in OBRIGATORIOS:
        valor = dados.get(campo)
        if valor is None or str(valor).strip() == "":
            return f"Preencha o campo {campo}."

    # 2. Quantidade: int() dá ValueError se não for número inteiro (ex.: "doze")
    try:
        quantidade = int(dados["quantidade"])
    except (ValueError, TypeError):
        return "A quantidade precisa ser um número inteiro."

    # 3. Quantidade precisa ser pelo menos 1
    if quantidade < 1:
        return "A quantidade precisa ser maior que zero."

    # 4. Prazo: date.fromisoformat() só aceita AAAA-MM-DD; "18/12/2026" dá ValueError
    try:
        date.fromisoformat(str(dados["prazo"]))
    except ValueError:
        return "O prazo precisa estar no formato AAAA-MM-DD."

    # 5. O número do pedido não pode repetir um que já está na planilha
    numero = str(dados["numero"]).strip()
    for pedido in pedidos:
        if pedido["numero"] == numero:
            return f"Já existe o pedido {numero}."

    # 6. Passou por tudo: o pedido está certo
    return None


# ---------------------------------------------------------------- rotas
@app.get("/")
def pagina():
    return app.send_static_file("index.html")             # (Pronta.)


# PASSO 2 (terça) · GET: a página lê a planilha. Só precisa do passo 1 pronto
@app.get("/api/pedidos")
def listar():
    # Devolve a lista da planilha: o Flask transforma a lista em JSON sozinho
    return ler_pedidos()


# PASSO 4 (terça) · POST: o formulário da página cadastra um pedido. Usa os passos 1 e 3
# (e o passo 5, validar, que na terça ainda aceita tudo)
@app.post("/api/pedidos")
def cadastrar():
    # 1. Pega o que a página mandou, já como dicionário
    dados = request.get_json(silent=True) or {}

    # 2. Valida comparando com os pedidos que já existem; se tiver erro, responde 400 com a mensagem
    erro = validar(dados, ler_pedidos())
    if erro:
        return {"erro": erro}, 400

    # 3. Monta o pedido: tira espaços sobrando, quantidade vira int,
    #    todo pedido novo começa "aberto" e guarda a data e hora do cadastro
    pedido = {
        "numero": str(dados["numero"]).strip(),
        "cliente": str(dados["cliente"]).strip(),
        "peca": str(dados["peca"]).strip(),
        "quantidade": int(dados["quantidade"]),
        "prazo": str(dados["prazo"]),
        "situacao": "aberto",
        "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }

    # 4. Grava na planilha e responde 201 (201 = criado) com o pedido
    gravar_pedido(pedido)
    return pedido, 201


# PASSO 7 (quarta) · PATCH: a caixa de situação da página muda o pedido. Usa o passo 6
@app.patch("/api/pedidos/<numero>")
def mudar_situacao(numero):
    # 1. Pega o que a página mandou: {"situacao": "em produção"}
    dados = request.get_json(silent=True) or {}
    situacao = dados.get("situacao")

    # 2. Só aceita as situações da lista SITUACOES; senão responde 400
    if situacao not in SITUACOES:
        return {"erro": f"Situação inválida. Use: {', '.join(SITUACOES)}."}, 400

    # 3. Muda na planilha; se o número não existir, responde 404 (não encontrado)
    pedido = atualizar_situacao(numero, situacao)
    if pedido is None:
        return {"erro": f"O pedido {numero} não existe."}, 404

    # 4. Deu certo: devolve o pedido atualizado (200 é o padrão)
    return pedido


# PASSO 8 (quarta) · Planilha aberta no Excel. Por último, porque só aparece quando já tem algo gravando.
# Planilha aberta no Excel: o Windows trava o arquivo e o save() dá PermissionError.
# Este tratamento vale para todas as rotas: em vez de quebrar, responde 503 com uma mensagem clara
@app.errorhandler(PermissionError)
def planilha_aberta(erro):
    return {"erro": "A planilha pedidos.xlsx está aberta no Excel. Feche a planilha e tente de novo."}, 503


if __name__ == "__main__":
    garantir_planilha()
    # threaded=False: um pedido por vez, então dois robôs nunca gravam na planilha ao mesmo tempo
    app.run(debug=True, threaded=False)