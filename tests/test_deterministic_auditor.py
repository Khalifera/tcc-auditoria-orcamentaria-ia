"""Testes unitários do Sprint 2 — Motor Determinístico (Camada 2: DET-01 a DET-10)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl
import pytest

from src.engine import DeterministicAuditor, audit_deterministic
from src.ingestion import (
    CellDateAnomaly,
    NormalizedBudgetItem,
    NormalizedDocumentSection,
    NormalizedRow,
    NormalizedSheet,
    NormalizedWorkbook,
    ingest_document,
)
from src.knowledge.loader import SinapiReferenceLoader


@pytest.fixture(scope="module")
def sinapi() -> SinapiReferenceLoader:
    return SinapiReferenceLoader()


@pytest.fixture(scope="module")
def auditor(sinapi: SinapiReferenceLoader) -> DeterministicAuditor:
    return DeterministicAuditor(sinapi_loader=sinapi, uf="PR", regime="sem_desoneracao")


def test_clean_compliant_budget_zero_false_positives(
    auditor: DeterministicAuditor,
    sinapi: SinapiReferenceLoader,
) -> None:
    """Orçamento limpo, coerente com SINAPI-PR e BDI 25%, deve gerar 0 falsos positivos."""
    ref = sinapi.lookup_code("104658", uf="PR", regime="sem_desoneracao")
    assert ref is not None and ref.custo_unitario is not None
    pu_sem = round(ref.custo_unitario, 2)
    pu_com = round(pu_sem * 1.25, 2)

    wb = NormalizedWorkbook(
        arquivo="orcamento_limpo.xlsx",
        tipo_arquivo="xlsx",
        bdi_declarado_pct=25.0,
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                codigo="104658",
                banco="SINAPI",
                descricao=ref.descricao,
                unidade=ref.unidade,
                quantidade=20.0,
                preco_unitario_sem_bdi=pu_sem,
                preco_unitario_com_bdi=pu_com,
                total_sem_bdi=round(20.0 * pu_sem, 2),
                total_com_bdi=round(20.0 * pu_com, 2),
                formulas={"total_sem_bdi": "=F2*G2", "total_com_bdi": "=F2*H2"},
            ),
            NormalizedBudgetItem(
                item_numero="2.1",
                descricao="QUADRO DE DISTRIBUICAO DIN PARA 24 DISJUNTORES",
                unidade="UN",
                quantidade=1.0,
                preco_unitario_sem_bdi=400.0,
                preco_unitario_com_bdi=500.0,
                total_sem_bdi=400.0,
                total_com_bdi=500.0,
                formulas={"total_sem_bdi": "=F3*G3", "total_com_bdi": "=F3*H3"},
            ),
            NormalizedBudgetItem(
                item_numero="2.2",
                descricao="DISJUNTOR DIN MONOPOLAR 20A",
                unidade="UN",
                quantidade=8.0,
                preco_unitario_sem_bdi=20.0,
                preco_unitario_com_bdi=25.0,
                total_sem_bdi=160.0,
                total_com_bdi=200.0,
                formulas={"total_sem_bdi": "=F4*G4", "total_com_bdi": "=F4*H4"},
            ),
            NormalizedBudgetItem(
                item_numero="2.3",
                descricao="INTERRUPTOR DIFERENCIAL RESIDUAL IDR DR 30MA BIPOLAR",
                unidade="UN",
                quantidade=1.0,
                preco_unitario_sem_bdi=160.0,
                preco_unitario_com_bdi=200.0,
                total_sem_bdi=160.0,
                total_com_bdi=200.0,
                formulas={"total_sem_bdi": "=F5*G5", "total_com_bdi": "=F5*H5"},
            ),
            NormalizedBudgetItem(
                item_numero="2.4",
                descricao="DISPOSITIVO DE PROTECAO CONTRA SURTOS DPS 275V",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=80.0,
                preco_unitario_com_bdi=100.0,
                total_sem_bdi=160.0,
                total_com_bdi=200.0,
                formulas={"total_sem_bdi": "=F6*G6", "total_com_bdi": "=F6*H6"},
            ),
        ],
    )

    report = auditor.audit(wb)
    assert report.achados == []
    assert report.bdi_efetivo_global_pct == pytest.approx(25.0, abs=0.1)
    assert report.curva_abc.total_geral > 0


def test_det01_math_mismatch_and_static_formula_override(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det01.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="SERVICO A",
                unidade="M2",
                quantidade=10.0,
                preco_unitario_sem_bdi=100.0,
                total_sem_bdi=1000.0,
                formulas={"total_sem_bdi": "=E2*F2"},
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="SERVICO B",
                unidade="M2",
                quantidade=10.0,
                preco_unitario_sem_bdi=50.0,
                total_sem_bdi=500.0,
                formulas={"total_sem_bdi": "=E3*F3"},
            ),
            NormalizedBudgetItem(
                item_numero="1.3",
                descricao="SERVICO C COM ERRO DE CONTA E SEM FORMULA",
                unidade="M2",
                quantidade=10.0,
                preco_unitario_sem_bdi=80.0,
                total_sem_bdi=950.0,  # deveria ser 800.0 e sem fórmula
                formulas={},
            ),
        ],
    )
    report = auditor.audit(wb)
    det01 = [f for f in report.achados if f.regra_codigo == "DET-01"]
    assert len(det01) == 2
    assert any("Divergência aritmética" in f.titulo for f in det01)
    assert any("Valor estático" in f.titulo for f in det01)


def test_det02_sinapi_unit_mismatch_and_price_anomaly(
    auditor: DeterministicAuditor,
    sinapi: SinapiReferenceLoader,
) -> None:
    ref = sinapi.lookup_code("104658", uf="PR", regime="sem_desoneracao")
    assert ref is not None and ref.custo_unitario is not None

    wb = NormalizedWorkbook(
        arquivo="teste_det02.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            # Unidade errada (M3 em vez de M2 do SINAPI)
            NormalizedBudgetItem(
                item_numero="1.1",
                codigo="104658",
                descricao="PISO PODOTATIL LANCADO EM M3",
                unidade="M3",
                quantidade=5.0,
                preco_unitario_sem_bdi=ref.custo_unitario,
                total_sem_bdi=round(5.0 * ref.custo_unitario, 2),
            ),
            # Subprecificação severa (10% do custo SINAPI)
            NormalizedBudgetItem(
                item_numero="1.2",
                codigo="104658",
                descricao="PISO PODOTATIL SUBPRECIFICADO",
                unidade="M2",
                quantidade=10.0,
                preco_unitario_sem_bdi=round(ref.custo_unitario * 0.1, 2),
                total_sem_bdi=round(10.0 * ref.custo_unitario * 0.1, 2),
            ),
            # Concretagem lançada em M2 sem código SINAPI
            NormalizedBudgetItem(
                item_numero="1.3",
                descricao="CONCRETO USINADO FCK 25 MPA PARA PILARES",
                unidade="M2",
                quantidade=15.0,
                preco_unitario_sem_bdi=480.0,
                total_sem_bdi=7200.0,
            ),
        ],
    )
    report = auditor.audit(wb)
    det02 = [f for f in report.achados if f.regra_codigo == "DET-02"]
    assert len(det02) == 3
    assert all(f.severidade == "critica" for f in det02)


def test_det03_swapped_code_and_duplicate_item(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det03.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                codigo="999001",
                descricao="REGISTRO DE GAVETA BRUTO 3/4",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=80.0,
                total_sem_bdi=160.0,
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                codigo="999001",
                descricao="ACABAMENTO CROMADO PARA CHUVEIRO",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=80.0,
                total_sem_bdi=160.0,
            ),
            NormalizedBudgetItem(
                item_numero="2.1",
                codigo="999002",
                descricao="PLACA DE OBRA EM CHAPA GALVANIZADA",
                unidade="M2",
                quantidade=3.0,
                preco_unitario_sem_bdi=300.0,
                total_sem_bdi=900.0,
            ),
            NormalizedBudgetItem(
                item_numero="3.1",
                codigo="999002",
                descricao="PLACA DE OBRA EM CHAPA GALVANIZADA",
                unidade="M2",
                quantidade=3.0,
                preco_unitario_sem_bdi=300.0,
                total_sem_bdi=900.0,
            ),
        ],
    )
    report = auditor.audit(wb)
    det03 = [f for f in report.achados if f.regra_codigo == "DET-03"]
    assert len(det03) == 2
    assert any("incompatíveis" in f.titulo for f in det03)
    assert any("duplicado" in f.titulo.lower() for f in det03)


def test_det04_and_det05_date_anomaly_formula_error_and_decoupled_qty(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det04_05.xlsx",
        tipo_arquivo="xlsx",
        abas=[
            NormalizedSheet(
                nome="MEMORIA",
                visivel=False,
                sheet_state="hidden",
                linhas=[NormalizedRow(linha_excel=2, valores=["Eletroduto", "#REF!"], formulas={1: "=A1/0"})],
                celulas_com_data_suspeita=[
                    CellDateAnomaly(
                        aba="MEMORIA",
                        celula="C2",
                        linha=2,
                        coluna=3,
                        valor_iso="2026-04-03",
                        contexto_linha="Eletroduto PVC",
                    )
                ],
            )
        ],
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="ITEM A",
                unidade="M2",
                quantidade=10.0,
                preco_unitario_sem_bdi=50.0,
                total_sem_bdi=500.0,
                formulas={"quantidade": "=MEMORIA!B2"},
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="ITEM B",
                unidade="M2",
                quantidade=20.0,
                preco_unitario_sem_bdi=50.0,
                total_sem_bdi=1000.0,
                formulas={"quantidade": "=MEMORIA!B3"},
            ),
            NormalizedBudgetItem(
                item_numero="1.3",
                descricao="ITEM C DESACOPLADO",
                unidade="M2",
                quantidade=15.0,
                preco_unitario_sem_bdi=50.0,
                total_sem_bdi=750.0,
                formulas={},
            ),
        ],
    )
    report = auditor.audit(wb)
    assert any(f.regra_codigo == "DET-04" for f in report.achados)
    det05 = [f for f in report.achados if f.regra_codigo == "DET-05"]
    assert len(det05) == 2
    assert any("#REF!" in f.titulo for f in det05)
    assert any("desacoplado" in f.titulo.lower() for f in det05)


def test_det06_electrical_overload_nema_and_missing_dr_dps(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det06.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="QUADRO DE DISTRIBUICAO DIN PARA 8 DISJUNTORES",
                unidade="UN",
                quantidade=1.0,
                preco_unitario_sem_bdi=220.0,
                total_sem_bdi=220.0,
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="DISJUNTOR DIN MONOPOLAR 16A",
                unidade="UN",
                quantidade=8.0,
                preco_unitario_sem_bdi=18.0,
                total_sem_bdi=144.0,
            ),
            NormalizedBudgetItem(
                item_numero="1.3",
                descricao="DISJUNTOR NEMA BIPOLAR 40A",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=45.0,
                total_sem_bdi=90.0,
            ),
        ],
    )
    report = auditor.audit(wb)
    det06 = [f for f in report.achados if f.regra_codigo == "DET-06"]
    titulos = " | ".join(f.titulo for f in det06)
    assert "Sobrecarga física" in titulos
    assert "NEMA" in titulos
    assert "DR" in titulos
    assert "DPS" in titulos


def test_det07_literal_exclusions_flagged_and_compensated(auditor: DeterministicAuditor) -> None:
    wb_sem_comp = NormalizedWorkbook(
        arquivo="teste_det07_falta.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="JANELA DE ALUMINIO CORRER (VIDROS NÃO INCLUSOS)",
                unidade="M2",
                quantidade=12.0,
                preco_unitario_sem_bdi=450.0,
                total_sem_bdi=5400.0,
            )
        ],
    )
    rep_falta = auditor.audit(wb_sem_comp)
    assert any(f.regra_codigo == "DET-07" for f in rep_falta.achados)

    wb_com_comp = NormalizedWorkbook(
        arquivo="teste_det07_ok.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="JANELA DE ALUMINIO CORRER (VIDROS NÃO INCLUSOS)",
                unidade="M2",
                quantidade=12.0,
                preco_unitario_sem_bdi=450.0,
                total_sem_bdi=5400.0,
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="VIDRO TEMPERADO INCOLOR 8MM FORNECIMENTO E INSTALACAO",
                unidade="M2",
                quantidade=12.0,
                preco_unitario_sem_bdi=280.0,
                total_sem_bdi=3360.0,
            ),
        ],
    )
    rep_ok = auditor.audit(wb_com_comp)
    assert not any(f.regra_codigo == "DET-07" for f in rep_ok.achados)


def test_det08_bdi_band_item_inflation_and_regime_contradiction(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det08.xlsx",
        tipo_arquivo="xlsx",
        bdi_declarado_pct=38.0,  # fora da faixa 20–28%
        secoes_texto=[
            NormalizedDocumentSection(
                titulo="Cabeçalho",
                conteudo="Regime: SINAPI COM DESONERAÇÃO (CPRB 4,5%) | Encargos Sociais: NÃO DESONERADO 112%",
            )
        ],
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="SERVICO COM BDI INFLADO",
                unidade="M2",
                quantidade=10.0,
                preco_unitario_sem_bdi=100.0,
                preco_unitario_com_bdi=150.0,  # 50% efetivo vs 38% declarado
                total_sem_bdi=1000.0,
                total_com_bdi=1500.0,
            )
        ],
    )
    report = auditor.audit(wb)
    det08 = [f for f in report.achados if f.regra_codigo == "DET-08"]
    titulos = " | ".join(f.titulo for f in det08)
    assert "fora da faixa" in titulos
    assert "BDI efetivo do item" in titulos
    assert "Contradição de regime" in titulos


def test_det09_and_det10_curva_abc_zero_item_and_ghost_group(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "teste_det09_10.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ORÇAMENTO"
    ws.append(["Item", "Descrição", "Und", "Quant.", "Valor Unit", "Total"])
    ws.append(["1", "GRUPO FANTASMA SEM SUBITENS", None, None, None, 15000.0])
    ws.append(["2", "SERVICOS REGULARES", None, None, None, 10000.0])
    ws.append(["2.1", "ITEM MAJORITARIO A", "M2", 100, 85.0, 8500.0])
    ws.append(["2.2", "ITEM INTERMEDIARIO B", "M2", 20, 60.0, 1200.0])
    ws.append(["2.3", "ITEM MENOR C", "UN", 10, 30.0, 300.0])
    ws.append(["2.4", "COMPOSICAO PROPRIA ZERADA", "UN", 5, 0.0, 0.0])

    ws_abc = wb.create_sheet("CURVA ABC")
    ws_abc.append(["Item", "Descrição", "Total"])
    ws_abc.append(["2.1", "ITEM MAJORITARIO A", 8500.0])
    ws_abc.append(["2.2", "ITEM INTERMEDIARIO B", 1200.0])
    wb.save(xlsx_path)

    parsed = ingest_document(xlsx_path)
    report = audit_deterministic(parsed)

    assert report.curva_abc.total_geral == pytest.approx(10000.0)
    assert report.curva_abc.itens[0].faixa == "A"
    assert any(f.regra_codigo == "DET-09" for f in report.achados)

    det10 = [f for f in report.achados if f.regra_codigo == "DET-10"]
    assert len(det10) == 2
    assert any("zerada" in f.titulo.lower() for f in det10)
    assert any("fantasma" in f.titulo.lower() for f in det10)


def test_det10_divergent_cnpj_and_det06_exact_qdc_count(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_cnpj_qdc.xlsx",
        tipo_arquivo="xlsx",
        abas=[
            NormalizedSheet(nome="ORÇAMENTO", linhas=[NormalizedRow(linha_excel=1, valores=["CNPJ: 11.111.111/0001-11"])]),
            NormalizedSheet(nome="BDI", linhas=[NormalizedRow(linha_excel=1, valores=["CNPJ: 22.222.222/0001-22"])]),
        ],
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="QUADRO DE DISTRIBUICAO DIN PARA 12 DISJUNTORES",
                unidade="UN",
                quantidade=1.0,
                preco_unitario_sem_bdi=250.0,
                total_sem_bdi=250.0,
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="DISJUNTOR DIN MONOPOLAR 20A",
                unidade="UN",
                quantidade=10.0,
                preco_unitario_sem_bdi=20.0,
                total_sem_bdi=200.0,
            ),
            NormalizedBudgetItem(
                item_numero="1.3",
                descricao="DISJUNTOR DIN BIPOLAR 40A",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=40.0,
                total_sem_bdi=80.0,
            ),
        ],
    )
    report = auditor.audit(wb)
    assert any(f.regra_codigo == "DET-10" and "CNPJ" in f.titulo for f in report.achados)
    overload = next(f for f in report.achados if f.regra_codigo == "DET-06" and "Sobrecarga" in f.titulo)
    assert "14 módulos DIN" in overload.descricao


def test_det05_groups_repeated_formula_errors_per_sheet(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det05_agrupamento.xlsx",
        tipo_arquivo="xlsx",
        abas=[
            NormalizedSheet(
                nome="CRONOGRAMA",
                linhas=[NormalizedRow(linha_excel=i, valores=[f"Tarefa {i}", "#NAME?", "#DIV/0!"]) for i in range(1, 21)],
            )
        ],
    )
    report = auditor.audit(wb)
    det05 = [f for f in report.achados if f.regra_codigo == "DET-05"]
    assert len(det05) == 2  # 1 consolidado para #NAME? + 1 consolidado para #DIV/0!
    assert any("20 erros de fórmula Excel (#NAME?)" in f.titulo for f in det05)
    assert any("20 erros de fórmula Excel (#DIV/0!)" in f.titulo for f in det05)


def test_det03_ignores_non_numeric_placeholder_codes(auditor: DeterministicAuditor) -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_det03_generico.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                codigo="Genérico",
                descricao="INSTALACAO DE PORTA DE MADEIRA",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=500.0,
                total_sem_bdi=1000.0,
            ),
            NormalizedBudgetItem(
                item_numero="2.1",
                codigo="Genérico",
                descricao="PINTURA ACRILICA PAREDES INTERNAS",
                unidade="M2",
                quantidade=80.0,
                preco_unitario_sem_bdi=35.0,
                total_sem_bdi=2800.0,
            ),
        ],
    )
    report = auditor.audit(wb)
    assert not any(f.regra_codigo == "DET-03" for f in report.achados)


def test_mode_b_generic_dimensional_duplicates_exclusions_and_transparency(auditor: DeterministicAuditor) -> None:
    from src.ingestion.models import TriageResult

    wb = NormalizedWorkbook(
        arquivo="proposta_modo_b.pdf",
        tipo_arquivo="pdf",
        triagem=TriageResult(
            modo="MODO_B_SIMPLIFICADO",
            confianca=0.95,
            justificativa="Sem PU e sem SINAPI",
            possui_codigos_referencia=False,
            possui_precos_unitarios=False,
            possui_estrutura_tabular=True,
            total_itens_extraidos=9,
        ),
        itens=[
            NormalizedBudgetItem(item_numero="1", descricao="Rodapé poliestireno h=10cm", unidade="M2", quantidade=200.0, total_sem_bdi=60000.0),
            NormalizedBudgetItem(item_numero="2", descricao="Remoção de impermeabilização existente", unidade="KG", quantidade=150.0, total_sem_bdi=12000.0),
            NormalizedBudgetItem(item_numero="3", descricao="Impermeabilização manta asfáltica - SEM proteção mecânica", unidade="M2", quantidade=150.0, total_sem_bdi=45000.0),
            NormalizedBudgetItem(item_numero="4", descricao="Porcelanato cinza (custo material até R$ 70,00/m²)", unidade="M2", quantidade=20.0, total_sem_bdi=12000.0),
            NormalizedBudgetItem(item_numero="5", descricao="Tapume com chapa compensada 10mm h=2,20m", unidade="M2", quantidade=90.0, total_sem_bdi=9000.0),
            NormalizedBudgetItem(item_numero="6", descricao="Fechamento provisório com chapa compensada 10mm altura 2,20m", unidade="M2", quantidade=90.0, total_sem_bdi=9000.0),
            NormalizedBudgetItem(item_numero="7", descricao="Caçamba entulho Classe C", unidade="UN", quantidade=1.0, total_sem_bdi=1700.0),
            NormalizedBudgetItem(item_numero="8", descricao="Caçamba entulho Classe C", unidade="UN", quantidade=2.0, total_sem_bdi=2200.0),
            NormalizedBudgetItem(item_numero="9", descricao="Cerquite provisório", unidade="VB", quantidade=5.0, total_sem_bdi=4500.0),
        ],
    )
    report = auditor.audit(wb)
    titulos = " | ".join(f.titulo for f in report.achados)
    assert "serviço linear" in titulos
    assert "serviço de superfície" in titulos
    assert "Verba (VB)" in titulos
    assert "teto de material" in titulos
    assert "descrições equivalentes" in titulos
    assert "Preços unitários divergentes" in titulos
    assert any(f.regra_codigo == "DET-07" for f in report.achados)
    assert any(f.regra_codigo == "DET-08" and "sem preços unitários" in f.titulo for f in report.achados)


def test_indice_item_and_explicit_bdi_column_audit(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "proposta_sienge_bdi.xlsx"
    wb = openpyxl.Workbook()
    ws_capa = wb.active
    ws_capa.title = "Proposta"
    ws_capa.append(["Condições Gerais", "BDI único aplicado: 35%"])

    ws_orc = wb.create_sheet("Orçamento")
    ws_orc.append(["Índice", "Item", "Qtd.", "Unid.", "BDI (%)", "Vlr. unit. venda", "Total venda", "Taxas (R$)", "Total venda+taxas"])
    ws_orc.append(["1", "Serviços Gerais", None, None, 49, None, 10000, 0, 10000])
    ws_orc.append(["1.1", "Pintura acrílica interna", 100, "M2", 49, 50.0, 5000.0, 0, 5000.0])
    ws_orc.append(["1.2", "Repintura forro", 50, "M2", 49, 40.0, 2000.0, 0, 2000.0])
    ws_orc.append(["1.3", "Telha metálica termoacústica", 100, "M2", 72, 380.0, 38000.0, 0, 38000.0])
    ws_orc.append(["1.4", "Limpeza final", 1, "VB", 49, 1500.0, 1500.0, 0, 1500.0])
    wb.save(xlsx_path)

    parsed = ingest_document(xlsx_path)
    assert parsed.aba_orcamento_principal == "Orçamento"
    assert len(parsed.itens) == 4
    assert parsed.itens[2].bdi_item_pct == pytest.approx(72.0)

    report = audit_deterministic(parsed)
    det08 = [f for f in report.achados if f.regra_codigo == "DET-08"]
    titulos = " | ".join(f.titulo for f in det08)
    assert "capa/resumo e BDI aplicado na planilha" in titulos
    assert "BDI divergente/inflado em item específico" in titulos


def test_multilevel_parent_group_and_subtotal_mismatch(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "hierarquia_2_niveis.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orçamento"
    ws.append(["Índice", "Item", "Qtd.", "Unid.", "Vlr. unit. venda", "Total venda"])
    ws.append(["1", "Bloco Principal", None, None, None, 15000.0])
    ws.append(["1.1", "Demolições", None, None, None, 15000.0])  # Soma real = 10.500 -> diff 4.500!
    ws.append(["1.1.1", "Demolição de piso cerâmico", 100, "M2", 60.0, 6000.0])
    ws.append(["1.1.2", "Demolição de contrapiso", 100, "M2", 45.0, 4500.0])
    wb.save(xlsx_path)

    parsed = ingest_document(xlsx_path)
    report = audit_deterministic(parsed)
    # Grupo pai "1" seguido de "1.1" NÃO pode ser acusado de grupo fantasma
    assert not any("fantasma" in f.titulo.lower() for f in report.achados)
    # Grupo "1.1" com subtotal 15.000 vs soma 10.500 deve disparar DET-01
    sub_err = [f for f in report.achados if f.regra_codigo == "DET-01" and "subtotal" in f.titulo.lower()]
    assert len(sub_err) == 1
    assert sub_err[0].estimativa_risco_brl == pytest.approx(4500.0)

