# Auditoria Orçamentária Residencial com IA (SINAPI-PR)

**TCC — Engenharia Civil (UTFPR Campus Curitiba)**  
**Autor:** Luis Guilherme Demamann Rodrigues

Ferramenta e protocolo híbrido de **auditoria orçamentária pré-contrato** e **equalização de propostas** para obras residenciais (casas térreas, sobrados e reformas), combinando verificação determinística em Python, base normativa oficial (**SINAPI-PR 03/2026**, **ABNT NBR 12721 / 5410 / 5626 / 8160 / 9575 / 6118 / 15575**, **NR-10**, **NR-18** e legislação municipal de Curitiba) e **Entrevista Diagnóstica Interativa (Camada 3.5)**.

## Arquitetura em Camadas
- **Passo 0 — Triagem (`src/ingestion/triage.py`):** separa **Modo A** (planilha/PDF analítico) de **Modo B** (empreiteiro informal / preço global).
- **Camada 1 — Ingestão Universal (`src/ingestion/`):** leitura de Excel em modo duplo (`valores + fórmulas`, incluindo abas ocultas), CSV, PDF multipáginas (`pdfplumber`) e DOCX (`python-docx`).
- **Camada 2 — Motor Determinístico (`src/engine/deterministic_auditor.py`):** regras `DET-01` a `DET-10` com custo de API R$ 0,00 e lookup em `< 1 ms` no índice SQLite do **SINAPI-PR 03/2026**.
- **Camada 3 — Motor Semântico (`src/engine/eap_classifier.py`, `semantic_auditor.py`):** EAP residencial de 10 macroetapas, Checklist `R01`–`R18`, conflitos semânticos, cruzamento com memorial descritivo e cliente LLM plugável com JSON Schema estrito.
- **Camada 3.5 — Entrevista Diagnóstica (`src/engine/diagnostic_interview.py`):** 3 a 6 perguntas de 1 clique que eliminam falsos positivos contextuais e classificam todo achado nos **4 Graus de Certeza**.
- **Camada 4 — Equalização & Relatórios (`src/engine/equalizer.py`, `src/reporting/exporters.py`):** equalização de 2 a 5 propostas na EAP, detector de *Jogo de Planilha*, Relatório Executivo HTML/PDF e Planilha XLSX (*Human-in-the-Loop*).

## Executar Localmente
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn src.web.app:app --reload
```
Acesse `http://127.0.0.1:8000` no navegador.

## Testes Automatizados
```bash
pip install pytest httpx
pytest -v
```

## Deploy no Vercel (Pronto em 1 Clique)
1. Acesse [vercel.com/new](https://vercel.com/new) e importe este repositório do GitHub.
2. O arquivo `vercel.json` já configura automaticamente o entrypoint FastAPI (`api/index.py`) e empacota o índice SQLite SINAPI-PR (`src/knowledge/cache/sinapi_pr_2026_03.sqlite`).
3. Clique em **Deploy** (nenhuma variável de ambiente é obrigatória para rodar as Camadas 1, 2, 3 offline, 3.5 e 4).
