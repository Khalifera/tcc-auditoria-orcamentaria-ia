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


---

## Histórico de evolução e validações

### Etapa 1 — Segurança e confiabilidade

Alterações integradas à branch `main` pelo PR #1:

- Tratamento seguro de conteúdo HTML para reduzir risco de injeção/XSS na interface.
- Limites e validação de arquivos enviados.
- Deduplicação de riscos financeiros para evitar somas repetidas do mesmo achado.
- Correção do fallback de classificação EAP: itens sem correspondência não devem ser atribuídos arbitrariamente ao primeiro grupo.
- Ampliação de termos de administração local e gestão de canteiro na classificação EAP 01.
- Teste de regressão para administração local, engenheiro residente e mestre de obras.

**Referência:** [PR #1 — Segurança, uploads, riscos e classificação EAP](https://github.com/Khalifera/tcc-auditoria-orcamentaria-ia/pull/1).

### Etapa 1.1 — Integração contínua

Workflow adicionado no PR #2:

- GitHub Actions executa em pull requests direcionados à `main` e em pushes para `main`.
- Ambiente Python 3.11.
- Instalação das dependências de desenvolvimento por `pip install -e ".[dev]"`.
- Execução da suíte com `pytest -q`.

**Validação registrada:** a primeira execução do workflow no PR #2 foi concluída com sucesso. O PR permanece sujeito à revisão e integração.

**Referência:** [PR #2 — GitHub Actions e pytest](https://github.com/Khalifera/tcc-auditoria-orcamentaria-ia/pull/2).

### Etapa 2 — Precisão da auditoria (em desenvolvimento)

Objetivo: reduzir falsos positivos, melhorar a rastreabilidade das evidências e tornar a equalização comercial tecnicamente defensável.

Escopo:

1. Revisar individualmente as 18 regras semânticas R01–R18, incluindo gatilhos, evidências de presença, condições de aplicabilidade, exceções e referências.
2. Melhorar a entrevista diagnóstica para perguntar apenas o que altera a conclusão, registrar respostas e evitar descartes automáticos sem evidência suficiente.
3. Diferenciar explicitamente:
   - omissão confirmada;
   - omissão provável;
   - serviço não aplicável;
   - serviço incluído em composição ou item equivalente;
   - informação insuficiente / dependente de projeto.
4. Melhorar a correspondência SINAPI considerando código, descrição, unidade, tipo (insumo/composição), localidade, competência e regime de encargos.
5. Revisar o detector de jogo de planilha para separar alerta estatístico de evidência de desbalanceamento, considerando distribuição por etapa, preços unitários, quantitativos e cenários de medição/aditivos quando os dados estiverem disponíveis.

**Critério de qualidade:** nenhuma ausência textual isolada deve ser apresentada como omissão confirmada. Toda conclusão deve apontar a evidência, a regra aplicada, as limitações e o grau de certeza. A referência SINAPI deve informar competência e regime utilizados.

