# Pedidos da Metalúrgica Faísca: robô e painel

Hoje você constrói duas coisas que trabalham juntas:

- o **robô** (`automacao.py`), que cuida da planilha `pedidos.xlsx`: faz backup, importa pedidos novos, avisa os atrasados e gera um relatório;
- o **painel** (`painel.py`), que mostra os números da planilha no navegador.

As funções já estão criadas, mas vazias. Dentro de cada uma, os comentários numerados dizem o que escrever e em que ordem.

## Antes de começar

1. Instale as bibliotecas (uma vez):  `python -m pip install streamlit openpyxl`
2. A planilha e o CSV já vêm prontos. Para voltar ao começo a qualquer momento:  `python gerar_pedidos.py`

## Os arquivos

| Arquivo | Para que serve | Você mexe? |
| --- | --- | --- |
| `pedidos.xlsx` | O registro oficial de todos os pedidos | Não. Só o robô escreve nela |
| `novos_pedidos.csv` | A "caixa de entrada": pedidos que chegaram de fora. 3 têm erro de propósito | Não |
| `gerar_pedidos.py` | Recria a planilha e o CSV do zero | Não, só roda |
| `automacao.py` | O robô: PASSOS 1 a 6 | **Sim** |
| `painel.py` | O painel: PASSOS 7 a 11 | **Sim** |

## A ordem dos passos

| Passo | Arquivo | Função | O que faz | Tempo |
| --- | --- | --- | --- | --- |
| 1 | `automacao.py` | `fazer_backup()` | Guarda uma cópia da planilha num ZIP | 10 min |
| 2 | `automacao.py` | `motivo_da_recusa()` | Confere se um pedido novo está certo | 15 min |
| 3 | `automacao.py` | `importar_novos()` | Coloca na planilha os pedidos novos que estão certos | 25 min |
| 4 | `automacao.py` | `ler_pedidos()` | Lê a planilha com o pandas | 10 min |
| 5 | `automacao.py` | `mostrar_alertas()` | Mostra os atrasados e os que vencem logo | 20 min |
| 6 | `automacao.py` | `gerar_relatorio()` | Cria o relatório do dia em Excel | 15 min |
| 7 | `painel.py` | `carregar_pedidos()` | Lê a planilha e calcula as colunas novas | 15 min |
| 8 | `painel.py` | `aplicar_filtros()` | Filtros de cliente e situação | 15 min |
| 9 | `painel.py` | `mostrar_numeros()` | Os 4 números do topo | 10 min |
| 10 | `painel.py` | `mostrar_graficos()` | Os 3 gráficos | 15 min |
| 11 | `painel.py` | `mostrar_tabelas()` | As tabelas de atrasados e de todos os pedidos | 10 min |

## Como trabalhar em cada passo

1. Leia os comentários do passo de cima para baixo. Os números (1.1, 1.2, 1.3...) são a ordem.
2. Escreva o código logo abaixo de cada comentário. Pode deixar os comentários lá.
3. Apague a linha que diz "ainda não feito".
4. Rode e faça o TESTE que está no fim do passo.
5. Só depois vá para o próximo passo.

## Como rodar

- Robô:  `python automacao.py`. Ele avisa quais passos ainda faltam.
- Painel:  `python -m streamlit run painel.py`, num **outro** terminal. O navegador abre em http://localhost:8501.
  Se o terminal pedir um e-mail na primeira vez, só aperte Enter. Para parar o painel: Ctrl+C.

## Regras

- Feche o `pedidos.xlsx` no Excel antes de rodar o robô.
- Se for criar ou editar um CSV, use o VS Code, e não o Excel: o Excel muda a codificação e o robô não consegue ler os acentos.
- O robô move o `novos_pedidos.csv` para a pasta `processados` depois de importar. Para testar de novo, rode `python gerar_pedidos.py`.
