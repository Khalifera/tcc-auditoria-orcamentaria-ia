"""Testes unitários do Sprint 1 — Camada 1 (Ingestão Universal) e Passo 0 (Triagem)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import docx
import openpyxl
import pytest

from src.ingestion import ingest_document, parse_pdf_document


def _write_minimal_multipage_table_pdf(dest: Path) -> None:
    """Gera um PDF sintético de 2 páginas com tabela com linhas de grade (sem deps externas)."""

    def _page_stream(header_text: str, rows: list[list[str]]) -> bytes:
        col_x = [30, 65, 120, 175, 345, 385, 435, 495, 565]
        y_top = 740
        row_h = 22
        y_bottom = y_top - len(rows) * row_h

        cmds: list[str] = []
        # Texto de cabeçalho acima da tabela
        cmds.append(f"BT /F1 10 Tf 30 765 Td ({header_text}) Tj ET")
        # Linhas horizontais
        cmds.append("0.5 w")
        for r in range(len(rows) + 1):
            y = y_top - r * row_h
            cmds.append(f"{col_x[0]} {y} m {col_x[-1]} {y} l S")
        # Linhas verticais
        for x in col_x:
            cmds.append(f"{x} {y_top} m {x} {y_bottom} l S")
        # Texto das células
        for r_idx, row in enumerate(rows):
            y_text = y_top - (r_idx + 1) * row_h + 7
            for c_idx, val in enumerate(row):
                safe = val.replace("(", "[").replace(")", "]")
                cmds.append(f"BT /F1 8 Tf {col_x[c_idx] + 3} {y_text} Td ({safe}) Tj ET")
        return "\n".join(cmds).encode("latin-1")

    p1_rows = [
        ["Item", "Codigo", "Banco", "Descricao", "Und", "Quant.", "Valor Unit", "Total"],
        ["1.0", "", "", "SERVICOS PRELIMINARES", "", "", "", ""],
        ["1.1", "74209", "SINAPI", "PLACA DE OBRA EM CHAPA", "M2", "4,00", "350,00", "1400,00"],
        ["1.2", "97622", "SINAPI", "DEMOLICAO DE ALVENARIA", "M3", "10,00", "85,00", "850,00"],
    ]
    p2_rows = [
        ["2.0", "", "", "ESTRUTURA E ALVENARIA", "", "", "", ""],
        ["2.1", "103324", "SINAPI", "ALVENARIA DE VEDACAO BLOCO", "M2", "120,00", "95,50", "11460,00"],
        ["2.2", "92720", "SINAPI", "CONCRETO FCK 25 MPA", "M3", "15,00", "520,00", "7800,00"],
    ]

    s1 = _page_stream("ORCAMENTO SINTETICO - BDI: 25,00%", p1_rows)
    s2 = _page_stream("CONTINUACAO ORCAMENTO", p2_rows)

    objects = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R >> >> /Contents 6 0 R >> endobj\n",
        b"4 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R >> >> /Contents 7 0 R >> endobj\n",
        b"5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n",
        f"6 0 obj << /Length {len(s1)} >> stream\n".encode("latin-1") + s1 + b"\nendstream endobj\n",
        f"7 0 obj << /Length {len(s2)} >> stream\n".encode("latin-1") + s2 + b"\nendstream endobj\n",
    ]

    buf = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = []
    for obj in objects:
        offsets.append(len(buf))
        buf.extend(obj)
    xref_pos = len(buf)
    buf.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode("latin-1"))
    for off in offsets:
        buf.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    buf.extend(
        f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1")
    )
    dest.write_bytes(bytes(buf))


def test_excel_dual_mode_hidden_sheet_pruning_and_date_anomaly(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "orcamento_sintetico.xlsx"
    wb = openpyxl.Workbook()

    ws_orc = wb.active
    ws_orc.title = "ORÇAMENTO"
    ws_orc.append(["Item", "Código", "Banco", "Descrição", "Und", "Quant.", "Valor Unit s/ BDI", "Total s/ BDI"])
    ws_orc.append(["1", None, None, "SERVIÇOS PRELIMINARES", None, None, None, None])
    ws_orc.append(["1.1", 104658, "SINAPI", "PISO PODOTÁTIL DE ALERTA", "M2", "=MEMORIA!B2", 210.0, "=F3*G3"])
    ws_orc.append(["1.2", 89985, "SINAPI", "REGISTRO DE GAVETA BRUTO", "UN", 4, 95.5, 382.0])
    ws_orc.append(["1.3", 91924, "SINAPI", "CABO DE COBRE FLEXÍVEL 2,5 MM2", "M", 150, 4.2, 630.0])
    ws_orc.append(["1.4", 92720, "SINAPI", "CONCRETO USINADO FCK 25 MPA", "M3", 12, 510.0, 6120.0])
    ws_orc.append(["TOTAL", None, None, "TOTAL GERAL", None, None, None, 9232.0])

    # Injeta 300 linhas vazias/zeradas de template + colunas extras zeradas
    for r in range(20, 320):
        ws_orc.cell(r, 1, 0)
        ws_orc.cell(r, 15, None)

    # Aba oculta de memória de cálculo + erro de data simulando "3/4" -> date
    ws_mem = wb.create_sheet("MEMÓRIA DE CÁLCULO")
    ws_mem.sheet_state = "hidden"
    ws_mem.append(["Ambiente", "Área (m²)", "Especificação Eletroduto"])
    ws_mem.append(["Sala", 10.0, dt.date(2026, 4, 3)])

    # Aba de BDI
    ws_bdi = wb.create_sheet("BDI")
    ws_bdi.append(["Parâmetro", "Valor"])
    ws_bdi.append(["BDI Aplicado", 0.245])

    wb.save(xlsx_path)

    result = ingest_document(xlsx_path)

    assert result.tipo_arquivo == "xlsx"
    assert result.aba_orcamento_principal == "ORÇAMENTO"
    assert result.abas_ocultas == ["MEMÓRIA DE CÁLCULO"]
    assert result.bdi_declarado_pct == pytest.approx(24.5)

    # Verifica poda de linhas vazias/zeradas
    orc_sheet = next(s for s in result.abas if s.nome == "ORÇAMENTO")
    assert orc_sheet.linhas_originais >= 300
    assert orc_sheet.linhas_uteis == 7

    # Verifica captura de anomalia de data na aba oculta
    mem_sheet = next(s for s in result.abas if s.nome == "MEMÓRIA DE CÁLCULO")
    assert mem_sheet.visivel is False
    assert len(mem_sheet.celulas_com_data_suspeita) == 1
    assert mem_sheet.celulas_com_data_suspeita[0].celula == "C2"

    # Verifica extração de itens + fórmulas preservadas
    assert len(result.itens) == 4
    first = result.itens[0]
    assert first.codigo == "104658"
    assert first.grupo_origem == "1 - SERVIÇOS PRELIMINARES"
    assert first.formulas["quantidade"] == "=MEMORIA!B2"
    assert first.formulas["total_sem_bdi"] == "=F3*G3"

    # Verifica triagem Modo A
    assert result.triagem is not None
    assert result.triagem.modo == "MODO_A_ANALITICO"
    assert result.triagem.possui_codigos_referencia is True


def test_excel_informal_lump_sum_triaged_as_mode_b(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "proposta_empreiteiro.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Proposta"
    ws.append(["Item", "Descrição", "Und", "Total"])
    ws.append(["1", "Mão de obra alvenaria e reboco geral", "VB", 45000.0])
    ws.append(["2", "Instalações elétricas e hidráulicas completas", "VB", 28000.0])
    ws.append(["3", "Pintura geral interna e externa", "VB", 19000.0])
    wb.save(xlsx_path)

    result = ingest_document(xlsx_path)
    assert result.triagem is not None
    assert result.triagem.modo == "MODO_B_SIMPLIFICADO"
    assert result.triagem.possui_precos_unitarios is False


def test_csv_budget_semicolon_brazilian_numbers(tmp_path: Path) -> None:
    csv_path = tmp_path / "orcamento.csv"
    csv_path.write_text(
        "Item;Código;Descrição;Unidade;Quant.;Valor Unit;Total\n"
        "1.1;88309;PEDREIRO COM ENCARGOS;H;100,00;32,50;3.250,00\n"
        "1.2;88316;SERVENTE COM ENCARGOS;H;100,00;24,10;2.410,00\n"
        "1.3;92720;CONCRETO FCK 25 MPA;M3;10,50;500,00;5.250,00\n",
        encoding="utf-8",
    )

    result = ingest_document(csv_path)
    assert result.tipo_arquivo == "csv"
    assert len(result.itens) == 3
    assert result.total_sem_bdi_extraido == pytest.approx(10910.0)
    assert result.triagem is not None
    assert result.triagem.modo == "MODO_A_ANALITICO"


def test_docx_memorial_mode_b_and_docx_table_mode_a(tmp_path: Path) -> None:
    # 1) Memorial descritivo puramente textual -> Modo B
    memorial_path = tmp_path / "memorial_descritivo.docx"
    d1 = docx.Document()
    d1.add_heading("1. Fundações e Estrutura", level=1)
    d1.add_paragraph("Fundações em sapatas isoladas com concreto fck 25 MPa e baldrame impermeabilizado.")
    d1.add_heading("2. Instalações Elétricas", level=1)
    d1.add_paragraph("Quadro de distribuição padrão DIN com dispositivos DR e DPS conforme NBR 5410.")
    d1.save(str(memorial_path))

    res_mem = ingest_document(memorial_path)
    assert res_mem.tipo_arquivo == "docx"
    assert len(res_mem.secoes_texto) == 2
    assert res_mem.secoes_texto[0].titulo == "1. Fundações e Estrutura"
    assert res_mem.triagem is not None
    assert res_mem.triagem.modo == "MODO_B_SIMPLIFICADO"

    # 2) Proposta DOCX com tabela analítica -> Modo A
    prop_path = tmp_path / "proposta_tabela.docx"
    d2 = docx.Document()
    d2.add_paragraph("Proposta Comercial — BDI: 22,5%")
    tbl = d2.add_table(rows=4, cols=6)
    headers = ["Item", "Código", "Descrição", "Und", "Quant.", "Valor Unit"]
    rows_data = [
        ["1.1", "104658", "PISO PODOTÁTIL", "M2", "10", "210,00"],
        ["1.2", "92720", "CONCRETO FCK 25", "M3", "8", "510,00"],
        ["1.3", "88309", "PEDREIRO", "H", "40", "32,50"],
    ]
    for c, h in enumerate(headers):
        tbl.cell(0, c).text = h
    for r_i, row_vals in enumerate(rows_data, start=1):
        for c_i, val in enumerate(row_vals):
            tbl.cell(r_i, c_i).text = val
    d2.save(str(prop_path))

    res_prop = ingest_document(prop_path)
    assert len(res_prop.itens) == 3
    assert res_prop.bdi_declarado_pct == pytest.approx(22.5)
    assert res_prop.triagem is not None
    assert res_prop.triagem.modo == "MODO_A_ANALITICO"


def test_multipage_pdf_budget_extraction_and_triage(tmp_path: Path) -> None:
    pdf_path = tmp_path / "orcamento_multipaginas.pdf"
    _write_minimal_multipage_table_pdf(pdf_path)

    result = ingest_document(pdf_path)
    assert result.tipo_arquivo == "pdf"
    assert len(result.secoes_texto) == 2
    assert result.bdi_declarado_pct == pytest.approx(25.0)
    assert len(result.itens) == 4
    assert result.itens[0].pagina_origem == 1
    assert result.itens[0].grupo_origem == "1.0 - SERVICOS PRELIMINARES"
    assert result.itens[2].pagina_origem == 2
    assert result.itens[2].grupo_origem == "2.0 - ESTRUTURA E ALVENARIA"
    assert result.total_sem_bdi_extraido == pytest.approx(21510.0)
    assert result.triagem is not None
    assert result.triagem.modo == "MODO_A_ANALITICO"


def test_ingest_unsupported_extension_raises(tmp_path: Path) -> None:
    bad_file = tmp_path / "planta.dwg"
    bad_file.write_bytes(b"fake")
    with pytest.raises(ValueError, match="não suportada"):
        ingest_document(bad_file)


def test_single_total_column_with_pu_com_bdi_maps_to_total_com_bdi(tmp_path: Path) -> None:
    csv_path = tmp_path / "orcamento_padrao_br.csv"
    csv_path.write_text(
        "Item;Código;Descrição;Und;Quant.;Valor Unit;Valor Unit com BDI;Total\n"
        "1.1;104658;PISO PODOTATIL;M2;10,00;200,00;250,00;2.500,00\n"
        "1.2;92720;CONCRETO FCK 25;M3;5,00;500,00;625,00;3.125,00\n"
        "1.3;88309;PEDREIRO;H;20,00;30,00;37,50;750,00\n",
        encoding="utf-8",
    )
    wb = ingest_document(csv_path)
    assert len(wb.itens) == 3
    assert wb.itens[0].total_sem_bdi is None
    assert wb.itens[0].total_com_bdi == pytest.approx(2500.0)
    assert wb.total_com_bdi_extraido == pytest.approx(6375.0)


def test_schedule_sheet_bdi_factor_and_unlabelled_sinapi_column(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "cronograma_e_bdi_fator.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ORÇAMENTO"
    # Coluna 1 sem cabeçalho (códigos SINAPI), Coluna 2 chamada "Código" (mas trazendo 1.1, 1.2, 1.3)
    ws.append([None, "Código", "Descrição", "Unidade", "Quantidade", "Valor Unitário", "Total sem BDI", "Total com BDI"])
    ws.append([98445, "1.1", "TAPUME DE MADEIRA", "m²", 20.0, 120.0, 2400.0, 3073.20])
    ws.append([90930, "1.2", "CONTRAPISO ACUSTICO", "m²", 50.0, 90.0, 4500.0, 5762.25])
    ws.append([88485, "1.3", "FUNDO SELADOR ACRILICO", "m²", 100.0, 5.0, 500.0, 640.25])

    ws_bdi = wb.create_sheet("BDI")
    ws_bdi.append(["Imprevistos", 0.01])
    ws_bdi.append(["BDI", 1.2805])

    ws_crono = wb.create_sheet("CRONOGRAMA")
    ws_crono.append(["Tarefa", "Início", "Término"])
    ws_crono.append(["Serviços Preliminares", dt.date(2026, 6, 25), dt.date(2026, 7, 10)])
    wb.save(xlsx_path)

    res = ingest_document(xlsx_path)
    assert res.bdi_declarado_pct == pytest.approx(28.05)
    assert res.itens[0].codigo == "98445"
    assert res.itens[0].item_numero == "1.1"
    crono = next(s for s in res.abas if s.nome == "CRONOGRAMA")
    assert crono.celulas_com_data_suspeita == []


def test_item_as_description_and_split_total_pdf_header() -> None:
    from src.ingestion.doc_parser import _row_to_budget_item
    from src.ingestion.excel_parser import _detect_column_map, _header_score

    header = [None, "Nº", "Índice", "Item", "Unid.", "Qtd.", "To", "tal (R$)", "", ""]
    col_map = _detect_column_map(header)
    assert col_map["item_numero"] == 1
    assert col_map["descricao"] == 3
    assert col_map["unidade"] == 4
    assert col_map["quantidade"] == 5
    assert col_map["total_sem_bdi"] == 7
    assert _header_score(col_map) >= 5

    # Linha normal com total na coluna 7
    item_a, _ = _row_to_budget_item(
        ["", "1", "5.8.1", "Piso vinílico em manta", "M2", "100,00", "", "20.000,00", "", ""],
        col_map,
        current_group=None,
        page_num=1,
    )
    assert item_a is not None
    assert item_a.descricao == "Piso vinílico em manta"
    assert item_a.total_sem_bdi == pytest.approx(20000.0)

    # Linha de quebra de página com total deslocado para a célula adjacente vazia (coluna 6)
    item_b, _ = _row_to_budget_item(
        ["", "56", "6.1.2", "Proteção de piso com granito", "M2", "130,86", "5.264,50", "", "", ""],
        col_map,
        current_group=None,
        page_num=2,
    )
    assert item_b is not None
    assert item_b.total_sem_bdi == pytest.approx(5264.50)
