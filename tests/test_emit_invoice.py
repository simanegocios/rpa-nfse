"""Ordem de emissão e registro (emit_invoice, no main.py).

A ordem é o que impede nota duplicada ou sem registro: emitir -> ler a chave ->
registrar -> XML -> DANFSe. Depois do clique em emitir a nota existe de verdade, então
o registro precisa estar no disco antes de qualquer passo que possa falhar.

Nada aqui abre navegador, usa rede ou emite nota: as etapas do portal e da API são
simuladas. O registro é o de verdade, gravado no tmp_path, e cada etapa simulada anota o
que já estava no disco quando ela começou.
"""

import pytest
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

import main
from emission_log import STATUS_EMITTED, STATUS_UNCONFIRMED, EmissionLog
from nfse_api import NfseApiError


class Flow:
    """Roda o emit_invoice com as etapas simuladas.

    - failures: etapa -> exceção que ela levanta;
    - steps: (etapa, registro no disco quando ela começou), na ordem em que rodaram.
    """

    def __init__(self, monkeypatch, tmp_path, invoice, access_key: str, xml: bytes):
        self.invoice = invoice
        self.access_key = access_key
        self.failures: dict[str, BaseException] = {}
        self.steps: list[tuple[str, list[tuple[str, str]]]] = []
        self.output = tmp_path / "notas-emitidas"
        self.log_path = tmp_path / "registro-de-nfse-emitidas-homologacao.xlsx"

        save_nfse_xml, save_danfse = main.save_nfse_xml, main.save_danfse
        simulated = {
            "emit_step": lambda page: None,
            "read_access_key": lambda page: self.access_key,
            "fetch_nfse_xml": lambda context, certificate, key: xml,
            # Gravam de verdade, mas na pasta do teste
            "save_nfse_xml": lambda content: save_nfse_xml(content, self.output / "xml"),
            "save_danfse": save_danfse,
            "download_danfse": lambda page, directory: directory / "do-portal.pdf",
        }
        for name, action in simulated.items():
            monkeypatch.setattr(main, name, self.step(name, action))
        monkeypatch.setattr(main, "DANFSE_DIR", self.output)

    def step(self, name, action):
        def run(*args):
            self.steps.append((name, self.on_disk()))
            if name in self.failures:
                raise self.failures[name]
            return action(*args)
        return run

    def on_disk(self) -> list[tuple[str, str]]:
        # Relido do arquivo, como faria a próxima execução: (situação, chave) de cada nota
        return [(row["status"], row["access_key"]) for row in EmissionLog(self.log_path).rows()]

    def names(self) -> list[str]:
        return [name for name, _ in self.steps]

    def emit(self, api_context=object()):
        # page e certificate só passam adiante: um object() quebra o teste se o
        # emit_invoice usar o navegador fora das etapas simuladas
        main.emit_invoice(object(), self.invoice, EmissionLog(self.log_path), object(), api_context)

    def pending_on_the_next_run(self) -> list:
        return EmissionLog(self.log_path).split_pending([self.invoice])[0]


@pytest.fixture
def flow(monkeypatch, tmp_path, example_invoices, make_access_key, make_nfse_xml) -> Flow:
    key = make_access_key(with_letters=True)
    return Flow(monkeypatch, tmp_path, example_invoices[0], key, make_nfse_xml(key))


# --- Sucesso ----------------------------------------------------------------------------

def test_invoice_is_on_disk_before_the_xml_and_the_danfse(flow):
    flow.emit()
    recorded = [(STATUS_EMITTED, flow.access_key)]
    assert flow.steps == [
        ("emit_step", []),
        ("read_access_key", []),
        ("fetch_nfse_xml", recorded),
        ("save_nfse_xml", recorded),
        ("save_danfse", recorded),
    ]
    assert flow.on_disk() == recorded  # uma linha só
    assert len(list(flow.output.glob("xml/*.xml"))) == len(list(flow.output.glob("*.pdf"))) == 1


# --- A emissão não foi confirmada -------------------------------------------------------

@pytest.mark.parametrize("error", [PlaywrightTimeoutError("sem a mensagem de sucesso"), KeyboardInterrupt()])
def test_unconfirmed_emission_is_recorded_and_stops(flow, error):
    # O clique pode ter emitido a nota mesmo sem a mensagem de sucesso, inclusive quando a
    # pessoa interrompe com Ctrl+C durante a espera
    flow.failures["emit_step"] = error
    with pytest.raises(type(error)) as raised:
        flow.emit()
    assert raised.value is error
    assert flow.names() == ["emit_step"]  # nem a chave nem o XML são lidos
    assert flow.on_disk() == [(STATUS_UNCONFIRMED, "")]
    assert flow.pending_on_the_next_run() == []


# --- A chave não apareceu na tela -------------------------------------------------------

def test_missing_access_key_is_recorded_and_stops_before_the_download(flow):
    flow.access_key = ""
    with pytest.raises(SystemExit, match="chave de acesso não foi encontrada"):
        flow.emit()
    assert flow.names() == ["emit_step", "read_access_key"]
    assert flow.on_disk() == [(STATUS_EMITTED, "")]
    assert flow.pending_on_the_next_run() == []


# --- XML e DANFSe gerado: a falha só avisa ----------------------------------------------

@pytest.mark.parametrize("step, error, warning", [
    ("fetch_nfse_xml", NfseApiError("fora do ar"), "AVISO: XML não baixado (fora do ar)"),
    ("save_nfse_xml", OSError("disco cheio"), "AVISO: XML não baixado (disco cheio)"),
    ("save_danfse", ValueError("XML sem número"), "AVISO: DANFSe não gerado (XML sem número)"),
])
def test_xml_or_danfse_failure_only_warns(flow, capsys, step, error, warning):
    flow.failures[step] = error
    flow.emit()  # não levanta: o script segue para a próxima nota
    output = capsys.readouterr().out
    assert warning in output and "download_xml.py --pdf" in output
    # Nada roda depois da falha: sem o XML não há de onde gerar o DANFSe
    assert flow.names()[-1] == step
    assert flow.on_disk() == [(STATUS_EMITTED, flow.access_key)]


def test_without_the_api_connection_the_invoice_is_still_recorded(flow, capsys):
    # open_api falhou para o emissor: a emissão segue e o XML fica para o download_xml.py
    flow.emit(api_context=None)
    assert "AVISO: XML não baixado (sem conexão com a API)" in capsys.readouterr().out
    assert flow.names() == ["emit_step", "read_access_key"]
    assert flow.on_disk() == [(STATUS_EMITTED, flow.access_key)]


# --- DANFSE_PORTAL=true: PDF baixado do portal, com captcha -----------------------------

def test_portal_danfse_comes_after_the_record_and_the_xml(flow, monkeypatch):
    monkeypatch.setattr(main, "DANFSE_PORTAL", True)
    flow.emit()
    recorded = [(STATUS_EMITTED, flow.access_key)]
    assert flow.names() == ["emit_step", "read_access_key", "fetch_nfse_xml", "save_nfse_xml", "download_danfse"]
    assert flow.steps[-1] == ("download_danfse", recorded)


@pytest.mark.parametrize("error", [PlaywrightTimeoutError("captcha não resolvido"), KeyboardInterrupt()])
def test_portal_danfse_failure_stops_with_the_invoice_recorded(flow, monkeypatch, capsys, error):
    monkeypatch.setattr(main, "DANFSE_PORTAL", True)
    flow.failures["download_danfse"] = error
    with pytest.raises(type(error)) as raised:
        flow.emit()
    assert raised.value is error
    assert "foi emitida e registrada, mas o DANFSe não foi baixado" in capsys.readouterr().out
    assert flow.on_disk() == [(STATUS_EMITTED, flow.access_key)]
    assert flow.pending_on_the_next_run() == []
