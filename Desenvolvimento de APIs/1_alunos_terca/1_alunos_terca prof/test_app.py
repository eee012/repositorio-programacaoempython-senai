"""Testes do backend do ERP. Rode com:  python -m pytest -v"""
import pytest
from openpyxl.workbook.workbook import Workbook

import app as erp

PEDIDO = {"numero": "OP-9001", "cliente": "Cliente Teste", "peca": "Eixo 25 mm", "quantidade": 10, "prazo": "2026-12-20"}


@pytest.fixture
def cliente(tmp_path, monkeypatch):
    """Cada teste usa uma planilha nova numa pasta temporária: a planilha de verdade não é tocada."""
    monkeypatch.setattr(erp, "PLANILHA", tmp_path / "pedidos.xlsx")
    return erp.app.test_client()


def test_lista_comeca_vazia(cliente):
    assert cliente.get("/api/pedidos").get_json() == []


def test_cadastra_e_aparece_na_lista(cliente):
    resposta = cliente.post("/api/pedidos", json=PEDIDO)
    assert resposta.status_code == 201
    assert resposta.get_json()["situacao"] == "aberto"
    assert [p["numero"] for p in cliente.get("/api/pedidos").get_json()] == ["OP-9001"]


def test_numero_repetido_e_recusado(cliente):
    cliente.post("/api/pedidos", json=PEDIDO)
    resposta = cliente.post("/api/pedidos", json=PEDIDO)
    assert resposta.status_code == 400
    assert "Já existe" in resposta.get_json()["erro"]


@pytest.mark.parametrize("campo, valor", [("quantidade", 0), ("quantidade", "doze"), ("prazo", "18/12/2026"), ("cliente", "  ")])
def test_dados_invalidos_sao_recusados(cliente, campo, valor):
    resposta = cliente.post("/api/pedidos", json={**PEDIDO, campo: valor})
    assert resposta.status_code == 400
    assert cliente.get("/api/pedidos").get_json() == []        # nada foi gravado


def test_muda_situacao(cliente):
    cliente.post("/api/pedidos", json=PEDIDO)
    resposta = cliente.patch("/api/pedidos/OP-9001", json={"situacao": "em produção"})
    assert resposta.status_code == 200
    assert cliente.get("/api/pedidos").get_json()[0]["situacao"] == "em produção"


def test_situacao_invalida_e_pedido_inexistente(cliente):
    cliente.post("/api/pedidos", json=PEDIDO)
    assert cliente.patch("/api/pedidos/OP-9001", json={"situacao": "sumiu"}).status_code == 400
    assert cliente.patch("/api/pedidos/OP-0000", json={"situacao": "entregue"}).status_code == 404


def test_planilha_aberta_vira_mensagem_clara(cliente, monkeypatch):
    cliente.get("/api/pedidos")                                  # cria a planilha
    def travada(self, caminho):
        raise PermissionError(13, "Permission denied")
    monkeypatch.setattr(Workbook, "save", travada)              # finge que o Excel está com ela aberta
    resposta = cliente.post("/api/pedidos", json=PEDIDO)
    assert resposta.status_code == 503
    assert "aberta no Excel" in resposta.get_json()["erro"]
