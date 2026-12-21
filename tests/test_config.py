"""Testes do AMBIENTE do .env (config.py).

O AMBIENTE decide se a nota sai na homologação (sem valor fiscal) ou na produção. Um
valor digitado errado precisa parar o script, nunca cair num ambiente por padrão.
"""

import pytest

from config import environment


@pytest.mark.parametrize("value, expected", [
    ("homologacao", ("homologacao", "HOMOLOGACAO")),
    (" Producao ", ("producao", "PRODUCAO")),
])
def test_valid_environment(monkeypatch, value, expected):
    monkeypatch.setenv("AMBIENTE", value)
    assert environment() == expected


@pytest.mark.parametrize("value", ["", "prod", "homologação"])
def test_invalid_environment_stops_the_script(monkeypatch, value):
    monkeypatch.setenv("AMBIENTE", value)
    with pytest.raises(ValueError, match="AMBIENTE inválido"):
        environment()
