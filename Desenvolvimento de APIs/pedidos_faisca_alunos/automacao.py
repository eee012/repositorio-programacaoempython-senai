"""Robô da planilha de pedidos da Metalúrgica Faísca.

Rode com:   python automacao.py
Rode SEMPRE que terminar um passo, para testar. O robô avisa o que ainda falta.

ORDEM DE TRABALHO (faça um passo de cada vez, nesta ordem):
  PASSO 1  fazer_backup()        guarda uma cópia da planilha num ZIP
  PASSO 2  motivo_da_recusa()    confere se um pedido novo está certo
  PASSO 3  importar_novos()      coloca na planilha os pedidos novos que estão certos
  PASSO 4  ler_pedidos()         lê a planilha com o pandas
  PASSO 5  mostrar_alertas()     mostra os pedidos atrasados e os que vencem logo
  PASSO 6  gerar_relatorio()     cria o relatório do dia em Excel
  Depois do PASSO 6, continue no painel.py (PASSOS 7 a 11).

Errou e bagunçou a planilha? Rode  python gerar_pedidos.py  e tudo volta ao começo.
"""
import csv
import zipfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Constantes: já estão prontas. Leia para saber o que cada uma guarda.
# ---------------------------------------------------------------------------
PASTA = Path(__file__).parent                # a pasta onde este arquivo está
PLANILHA = PASTA / "pedidos.xlsx"            # o registro oficial de todos os pedidos
NOVOS = PASTA / "novos_pedidos.csv"          # a "caixa de entrada": pedidos que chegaram de fora
AVISO_DIAS = 3                               # quantos dias antes do prazo o robô começa a avisar
PECAS = {                                    # peça: (máquina, preço por peça em R$)
    "Eixo 25 mm": ("TORNO-01", 38.50),
    "Eixo 32 mm": ("TORNO-01", 52.00),
    "Pino guia 10 mm": ("TORNO-02", 6.80),
    "Bucha 40 mm": ("PRENSA-01", 22.00),
    "Flange 80 mm": ("FRESA-01", 95.00),
}


# ===========================================================================
# PASSO 1 de 11 · fazer_backup()
# Antes de mexer na planilha, o robô guarda uma cópia dela.
# ===========================================================================
def fazer_backup():
    """Cria backups/pedidos_AAAA-MM-DD_HHMMSS.zip com o pedidos.xlsx dentro."""
    # 1.1  Guarde em uma variável o caminho da pasta: PASTA / "backups"
    pasta = PASTA / "backups"
    # 1.2  Crie essa pasta, sem dar erro se ela já existir: .mkdir(exist_ok=True)
    pasta.mkdir(exist_ok=True)
    # 1.3  Monte o caminho do ZIP com a data e a hora no nome:
    #      f"pedidos_{datetime.now():%Y-%m-%d_%H%M%S}.zip"
    destino = pasta / f"pedidos_{datetime.now():%Y-%m-%d_%H%M%S}.zip"
    # 1.4  Abra o ZIP para escrita com  with zipfile.ZipFile(destino, "w") as arquivo_zip:
    #      e, dentro do with, coloque a planilha:  arquivo_zip.write(PLANILHA, arcname="pedidos.xlsx")
    with zipfile.ZipFile(destino, "w") as arquivo_zip:
        arquivo_zip.write(PLANILHA, arcname="pedidos.xlsx")
    # 1.5  Mostre na tela:  print("1. Backup criado:", destino.name)
    # TESTE: rode o robô e abra a pasta backups. O ZIP tem a planilha dentro?
    print("1. Backup criado com sucesso!", destino.name)        # apague esta linha quando terminar


# ===========================================================================
# PASSO 2 de 11 · motivo_da_recusa(linha, numeros)
# Confere UM pedido do CSV. Faça este passo ANTES do 3: o passo 3 usa esta função.
# ===========================================================================
def motivo_da_recusa(linha, numeros):
    """Devolve o motivo da recusa (um texto), ou None se o pedido está certo.

    linha   -> um dicionário com numero, cliente, peca, quantidade e prazo (tudo texto)
    numeros -> a lista dos números de pedido que já estão na planilha
    """
    if linha['numero'] in numeros:
        return 'numero ja existe'
    if linha['peca'] not in PECAS:
        return "peca desconhecida"
    if not linha["quantidade"].isdigit() or int(linha["quantidade"]) == 0:
        return "quantidade invalida"
    try:
        date.fromisoformat(linha["prazo"])
    except ValueError:
        return "prazo precisa ser AAAA-MM-DD"

    
    return None                                             # por enquanto aceita tudo

# ===========================================================================
# PASSO 3 de 11 · importar_novos()
# Lê o novos_pedidos.csv e acrescenta na planilha só os pedidos que estão certos.
# ===========================================================================
# PASSO 3 · Importar os pedidos novos
def importar_novos():
    if not NOVOS.exists():
        print("2. Não há novos_pedidos.csv para importar.")
        return
    livro = load_workbook(PLANILHA)
    aba = livro.active
    numeros = [linha[0] for linha in aba.iter_rows(min_row=2, values_only=True)]

    with open(NOVOS, encoding="utf-8-sig") as arquivo:
        for linha in csv.DictReader(arquivo, delimiter=";"):
            motivo = motivo_da_recusa(linha, numeros)
            if motivo:
                print(f"   Recusado {linha['numero']}: {motivo}")
                continue
            maquina, preco = PECAS[linha["peca"]]
            aba.append([linha["numero"], date.today(), linha["cliente"], linha["peca"], maquina,
                        int(linha["quantidade"]), preco, date.fromisoformat(linha["prazo"]), "aberto", None])
            numeros.append(linha["numero"])
            print(f"   Importado {linha['numero']}")
    try:
        livro.save(PLANILHA)
    except PermissionError:
        print("   A planilha está aberta no Excel. Feche e rode de novo.")
        raise SystemExit(1)
    pasta = PASTA / "processados"
    pasta.mkdir(exist_ok=True)
    NOVOS.rename(pasta / f"novos_pedidos_{datetime.now():%Y-%m-%d_%H%M%S}.csv")
    print("2. Importação concluída.")

# ===========================================================================
# PASSO 4 de 11 · ler_pedidos()
# Daqui em diante, quem lê a planilha é o pandas: ele faz contas na tabela inteira de uma vez.
# ===========================================================================
def ler_pedidos():
    """Lê a planilha e devolve a tabela (DataFrame) com a coluna valor_total."""
    # 4.1  pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    pedidos = pd.read_excel(PLANILHA, engine="openpyxl")
    # 4.2  Crie a coluna valor_total multiplicando duas colunas:
    #      pedidos["valor_total"] = pedidos["quantidade"] * pedidos["preco_unitario"]
    pedidos['valor_total'] = pedidos["quantidade"] * pedidos["preco_unitario"]
    # 4.3  return pedidos
    # TESTE: troque o return por um print(pedidos.head()) por um momento e veja as 5 primeiras linhas.
    return pedidos                                     # sem tabela, os passos 5 e 6 esperam


# ===========================================================================
# PASSO 5 de 11 · mostrar_alertas(pedidos)
# Avisa os pedidos que ainda não foram entregues e estão com o prazo apertado.
# ===========================================================================
def mostrar_alertas(pedidos):
    """Mostra na tela os pedidos atrasados e os que vencem nos próximos AVISO_DIAS dias."""
    # 5.1  hoje = pd.Timestamp(date.today())   e   limite = hoje + pd.Timedelta(days=AVISO_DIAS)
    hoje = pd.Timestamp(date.today())   
    limite = hoje + pd.Timedelta(days=AVISO_DIAS)
    # 5.2  Filtre os pendentes (situacao diferente de "entregue"):
    #      pendentes = pedidos[pedidos["situacao"] != "entregue"]
    pendentes = pedidos[pedidos["situacao"] != "entregue"]
    # 5.3  Atrasados: pendentes com prazo menor que hoje
    atrasados = pendentes[pendentes["prazo"] < hoje]
    # 5.4  Vencendo: pendentes com prazo entre hoje e limite. Junte as duas condições com &
    #      e coloque cada condição entre parênteses
    vencendo = pendentes[(pendentes["prazo"] >= hoje) & (pendentes["prazo"] <= limite)]
    # 5.5  Mostre a quantidade de cada grupo com len() e, se tiver algum, a lista:
    #      print(atrasados[["numero", "cliente", "prazo", "situacao"]].to_string(index=False))
    colunas = ["numero", "cliente", "prazo", "situacao"]
    print(f"Atrasados: {len(atrasados)}")
    if len(atrasados) > 0:
        print(atrasados[colunas].to_string(index=False))
    print(f"Vencem em ate {AVISO_DIAS} dias: {len(vencendo)}")
    if len(vencendo) > 0:
        print(vencendo[colunas].to_string(index=False))
    # TESTE: confira um dos atrasados na planilha: o prazo já passou mesmo?
    print("PASSO 5 ainda não feito: mostrar_alertas()")     # apague esta linha quando terminar


# ===========================================================================
# PASSO 6 de 11 · gerar_relatorio(pedidos)
# Cria uma planilha NOVA com o resumo do dia. A planilha oficial não é alterada.
# ===========================================================================
# PASSO 6 · Relatório do dia em Excel
def gerar_relatorio(pedidos):
    pasta = PASTA / "relatorios"
    pasta.mkdir(exist_ok=True)
    destino = pasta / f"relatorio_{date.today()}.xlsx"
    por_cliente = pedidos.groupby("cliente")[["quantidade", "valor_total"]].sum()
    hoje = pd.Timestamp(date.today())
    atrasados = pedidos[(pedidos["situacao"] != "entregue") & (pedidos["prazo"] < hoje)]
    with pd.ExcelWriter(destino, datetime_format="DD/MM/YYYY") as excel:
        por_cliente.to_excel(excel, sheet_name="Por cliente")
        atrasados.to_excel(excel, sheet_name="Atrasados", index=False)
    print("4. Relatório gerado:", destino.name)



# ---------------------------------------------------------------------------
# O robô chama os passos em ordem. Este trecho já está pronto: NÃO precisa mexer.
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    print("=== Robô de pedidos da Faísca ===")
    fazer_backup()                      # PASSO 1
    importar_novos()                    # PASSO 3 (que usa o PASSO 2)
    pedidos = ler_pedidos()             # PASSO 4
    if pedidos is None:
        print("Os passos 5 e 6 só rodam quando o PASSO 4 estiver pronto.")
    else:
        mostrar_alertas(pedidos)        # PASSO 5
        gerar_relatorio(pedidos)        # PASSO 6
    print("=== Fim. No painel, clique em Recarregar planilha. ===")
