"""Testes unitários da Base Lógica de Serviços e do loader SINAPI-PR (03/2026)."""

from __future__ import annotations

import json

import pytest
from pydantic import ValidationError

from src.knowledge.loader import (
    DEFAULT_BASE_LOGICA_PATH,
    DEFAULT_SINAPI_PATH,
    DEFAULT_SQLITE_PATH,
    BaseLogicaServicos,
    SinapiReferenceLoader,
    consultar_sinapi,
    load_base_logica,
)


@pytest.fixture(scope="module")
def base_logica() -> BaseLogicaServicos:
    return load_base_logica()


@pytest.fixture(scope="module")
def sinapi_loader() -> SinapiReferenceLoader:
    assert DEFAULT_SQLITE_PATH.exists() or DEFAULT_SINAPI_PATH.exists(), (
        f"Nem índice SQLite ({DEFAULT_SQLITE_PATH}) nem planilha SINAPI ({DEFAULT_SINAPI_PATH}) foram encontrados."
    )
    return SinapiReferenceLoader()


# ---------------------------------------------------------------------------
# Testes da Base Lógica de Serviços (JSON + Pydantic)
# ---------------------------------------------------------------------------


def test_load_base_logica_eap_10_grupos(base_logica: BaseLogicaServicos) -> None:
    assert len(base_logica.eap_residencial) == 10
    assert [g.codigo for g in base_logica.eap_residencial] == [f"{i:02d}" for i in range(1, 11)]
    assert base_logica.get_grupo_eap("06") is not None
    assert "Elétricas" in base_logica.get_grupo_eap("06").nome


def test_load_base_logica_regras_r01_a_r18(base_logica: BaseLogicaServicos) -> None:
    assert len(base_logica.regras_ocultas_r01_r18) == 18
    assert [r.id for r in base_logica.regras_ocultas_r01_r18] == [f"R{i:02d}" for i in range(1, 19)]
    r11 = base_logica.get_regra_oculta("R11")
    assert r11 is not None
    assert "ABNT NBR 5410" in r11.normas_referencia
    assert r11.severidade == "critica"


def test_load_base_logica_taxonomia_4_graus_certeza(base_logica: BaseLogicaServicos) -> None:
    rotulos = [g.rotulo for g in sorted(base_logica.graus_certeza, key=lambda x: x.nivel)]
    assert rotulos == [
        "Erro Comprovado na Planilha",
        "Omissão Provável pelo Checklist R01–R18",
        "Distorção Comercial / Tabelação",
        "Risco Condicionado a Projeto Não Anexado",
    ]


def test_load_base_logica_regras_deterministicas_e_parametros(base_logica: BaseLogicaServicos) -> None:
    assert len(base_logica.regras_deterministicas) >= 10
    bdi = base_logica.parametros_gerais.bdi
    assert bdi.faixa_residencial_min_pct == 20.0
    assert bdi.faixa_residencial_max_pct == 28.0
    assert bdi.tolerancia_divergencia_item_pp == 0.5

    abc = base_logica.parametros_gerais.curva_abc
    assert (abc.faixa_a_limite_pct, abc.faixa_b_limite_pct, abc.faixa_c_limite_pct) == (80.0, 95.0, 100.0)


def test_load_base_logica_entrevista_camada_3_5(base_logica: BaseLogicaServicos) -> None:
    entrevista = base_logica.entrevista_diagnostica_camada_3_5
    assert 3 <= len(entrevista.perguntas) <= 6
    normas_entrevista = {n for p in entrevista.perguntas for n in p.referencia_normativa}
    assert any("11.095/2004" in n for n in normas_entrevista)
    assert any("2.397/2023" in n for n in normas_entrevista)


def test_base_logica_sem_hardcoding_de_obras_especificas() -> None:
    raw_text = DEFAULT_BASE_LOGICA_PATH.read_text(encoding="utf-8").lower()
    termos_proibidos = [
        "casa_cad",
        "casa cad",
        "santa felicidade",
        "gt-01",
        "são felipe",
        "almeirim",
        "escada/pe",
        "elley",
    ]
    for termo in termos_proibidos:
        assert termo not in raw_text, f"Termo específico de obra encontrado na base lógica: {termo}"


def test_validacao_pydantic_rejeita_eap_incompleta() -> None:
    raw = json.loads(DEFAULT_BASE_LOGICA_PATH.read_text(encoding="utf-8"))
    raw["eap_residencial"] = raw["eap_residencial"][:-1]
    with pytest.raises(ValidationError):
        BaseLogicaServicos.model_validate(raw)


# ---------------------------------------------------------------------------
# Testes de consulta ao SINAPI_Referência_2026_03.xlsx (PR / Curitiba)
# ---------------------------------------------------------------------------


def test_sinapi_composicao_pr_curitiba_regimes(sinapi_loader: SinapiReferenceLoader) -> None:
    csd = sinapi_loader.lookup_code("104658", uf="PR", regime="sem_desoneracao", tipo="composicao")
    ccd = sinapi_loader.lookup_code("104658", uf="PR", regime="com_desoneracao", tipo="composicao")
    cse = sinapi_loader.lookup_code("104658", uf="PR", regime="sem_encargos", tipo="composicao")

    assert csd is not None and ccd is not None and cse is not None
    assert csd.tipo == "composicao"
    assert csd.aba == "CSD"
    assert csd.uf == "PR"
    assert csd.localidade == "CURITIBA"
    assert csd.competencia == "03/2026"
    assert csd.unidade == "M2"
    assert csd.custo_unitario is not None and csd.custo_unitario > 0
    assert ccd.custo_unitario is not None and ccd.custo_unitario > 0
    assert cse.custo_unitario is not None and cse.custo_unitario > 0
    assert csd.custo_unitario >= ccd.custo_unitario >= cse.custo_unitario


def test_sinapi_insumo_pr_curitiba(sinapi_loader: SinapiReferenceLoader) -> None:
    isd = sinapi_loader.lookup_code(45333, uf="PR", regime="sem_desoneracao", tipo="insumo")
    icd = sinapi_loader.lookup_sheet("45333", "ICD", uf="PR")
    ise = sinapi_loader.lookup_sheet("45333", "ISE", uf="PR")

    assert isd is not None and icd is not None and ise is not None
    assert isd.tipo == "insumo"
    assert isd.aba == "ISD"
    assert isd.uf == "PR"
    assert isd.localidade == "CURITIBA"
    assert isd.competencia == "03/2026"
    assert isd.custo_unitario is not None and isd.custo_unitario > 0


def test_sinapi_encargos_sociais_pr_curitiba(sinapi_loader: SinapiReferenceLoader) -> None:
    enc_sd = sinapi_loader.get_encargos_sociais(uf="PR", regime="sem_desoneracao")
    enc_cd = sinapi_loader.get_encargos_sociais(uf="PR", regime="com_desoneracao")

    assert enc_sd["localidade"] == "CURITIBA"
    assert enc_cd["localidade"] == "CURITIBA"
    assert isinstance(enc_sd["horista"], float) and isinstance(enc_cd["horista"], float)
    assert enc_sd["horista"] > enc_cd["horista"] > 0


def test_sinapi_analitico_composicao(sinapi_loader: SinapiReferenceLoader) -> None:
    analitico = sinapi_loader.lookup_analitico("104658")
    assert analitico is not None
    assert analitico.codigo == "104658"
    assert analitico.unidade == "M2"
    assert len(analitico.itens) >= 2
    tipos = {item.tipo_item for item in analitico.itens}
    assert "INSUMO" in tipos or "COMPOSICAO" in tipos


def test_consultar_sinapi_atalho_e_codigo_inexistente() -> None:
    item = consultar_sinapi("104658", uf="PR", regime="sem_desoneracao")
    assert item is not None
    assert item.uf == "PR"
    assert item.custo_unitario is not None and item.custo_unitario > 0

    inexistente = consultar_sinapi("999999999", uf="PR")
    assert inexistente is None



def test_sinapi_search_by_description_requires_matching_unit(
    sinapi_loader: SinapiReferenceLoader, monkeypatch: pytest.MonkeyPatch
) -> None:
    reference = sinapi_loader.lookup_code("104658", uf="PR", regime="sem_desoneracao", tipo="composicao")
    assert reference is not None
    # Isola o algoritmo de ranking da disponibilidade do XLSX/índice completo
    # no runner de CI; o registro de referência vem do loader já testado acima.
    monkeypatch.setattr(sinapi_loader, "_has_sqlite_for_uf", lambda _uf: False)
    monkeypatch.setattr(sinapi_loader, "_load_sheet_for_uf", lambda _sheet, _uf: {reference.codigo: reference})
    candidates = sinapi_loader.search_description(
        reference.descricao,
        uf="PR",
        regime="sem_desoneracao",
        tipo="composicao",
        unidade=reference.unidade,
    )
    assert candidates
    assert candidates[0]["codigo"] == reference.codigo
    assert candidates[0]["competencia"] == reference.competencia
    assert candidates[0]["equivalencia_confirmada"] is False

    incompatible_unit = "UN" if reference.unidade != "UN" else "M2"
    incompatible = sinapi_loader.search_description(
        reference.descricao,
        uf="PR",
        regime="sem_desoneracao",
        tipo="composicao",
        unidade=incompatible_unit,
    )
    # O mecanismo pode exibir candidato com unidade divergente para inspeção,
    # mas deve sinalizá-lo como incompatível e não confirmar equivalência.
    assert all(row["unidade_compativel"] is False for row in incompatible)
    assert all(row["equivalencia_confirmada"] is False for row in incompatible)
