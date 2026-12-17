# ERP Faísca: módulo Pedidos

Uma página (pronta, na pasta `pagina`) conversa com um backend em Python (`app.py`, que você vai construir).
Os pedidos ficam na planilha `pedidos.xlsx`, criada sozinha na primeira vez.

## Antes de começar
1. Python 3.12 ou mais novo.
2. No PowerShell, nesta pasta: `python -m pip install flask openpyxl requests pytest`

## Como rodar
1. `python app.py`
2. Abra http://127.0.0.1:5000 no navegador. A página diz o que ainda falta fazer.
3. Para parar o backend: Ctrl+C no PowerShell.

## Como saber quanto falta
`python -m pytest -v` roda os 10 testes do backend. No começo, todos falham. No fim de quarta, todos passam.

## Regras da planilha
- Só o backend mexe no `pedidos.xlsx`. Para olhar no Excel, tudo bem; feche antes de cadastrar pelo sistema.
- Para começar do zero, pare o backend e apague o `pedidos.xlsx`.

## Contrato da API
| Método | Endereço | O que faz |
| --- | --- | --- |
| GET | `/api/pedidos` | Lista os pedidos em JSON |
| POST | `/api/pedidos` | Cadastra um pedido; responde 201, ou 400 com `{"erro": "mensagem"}` |
| PATCH | `/api/pedidos/<numero>` | Muda a situação: `aberto`, `em produção` ou `entregue` |
