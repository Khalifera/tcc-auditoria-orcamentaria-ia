"""Indexador SQLite para a planilha oficial SINAPI_Referência_2026_03.xlsx.

Converte as abas ISD, ICD, ISE, CSD, CCD, CSE e Analítico para um banco SQLite
local com índices por (aba, uf, codigo), reduzindo consultas de minutos para
sub-milissegundo.
"""

from __future__ import annotations

import argparse
import sqlite3
import time
from pathlib import Path
from typing import Iterable

import openpyxl

from src.knowledge.loader import (
    DEFAULT_SINAPI_PATH,
    SHEET_METADATA,
    _normalize_code,
    _to_float,
)

DEFAULT_SQLITE_PATH = Path(__file__).resolve().parent / "cache" / "sinapi_pr_2026_03.sqlite"

SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS sinapi_meta (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS sinapi_encargos (
    aba TEXT NOT NULL,
    uf TEXT NOT NULL,
    localidade TEXT,
    competencia TEXT,
    horista REAL,
    mensalista REAL,
    PRIMARY KEY (aba, uf)
);

CREATE TABLE IF NOT EXISTS sinapi_itens (
    aba TEXT NOT NULL,
    uf TEXT NOT NULL,
    codigo TEXT NOT NULL,
    tipo TEXT NOT NULL,
    regime TEXT NOT NULL,
    localidade TEXT,
    competencia TEXT,
    grupo_ou_classificacao TEXT,
    descricao TEXT NOT NULL,
    unidade TEXT NOT NULL,
    custo_unitario REAL,
    origem_preco_ou_as TEXT,
    PRIMARY KEY (aba, uf, codigo)
);

CREATE TABLE IF NOT EXISTS sinapi_analitico_cabecalho (
    codigo TEXT PRIMARY KEY,
    grupo TEXT,
    descricao TEXT NOT NULL,
    unidade TEXT NOT NULL,
    situacao TEXT
);

CREATE TABLE IF NOT EXISTS sinapi_analitico_itens (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo_composicao TEXT NOT NULL,
    tipo_item TEXT NOT NULL,
    codigo_item TEXT NOT NULL,
    descricao TEXT NOT NULL,
    unidade TEXT NOT NULL,
    coeficiente REAL,
    situacao TEXT
);

CREATE INDEX IF NOT EXISTS idx_sinapi_itens_codigo_uf
    ON sinapi_itens (codigo, uf, aba);

CREATE INDEX IF NOT EXISTS idx_sinapi_analitico_comp
    ON sinapi_analitico_itens (codigo_composicao);
"""


def build_sinapi_sqlite_index(
    xlsx_path: Path | str | None = None,
    sqlite_path: Path | str | None = None,
    *,
    ufs: Iterable[str] = ("PR",),
) -> dict[str, int | float | str]:
    """Lê o Excel SINAPI uma única vez e grava o índice SQLite otimizado."""
    t0 = time.perf_counter()
    src_path = Path(xlsx_path) if xlsx_path is not None else DEFAULT_SINAPI_PATH
    dst_path = Path(sqlite_path) if sqlite_path is not None else DEFAULT_SQLITE_PATH

    if not src_path.exists():
        raise FileNotFoundError(f"Planilha SINAPI não encontrada em: {src_path}")

    target_ufs = {u.strip().upper() for u in ufs if u.strip()}
    include_all_ufs = "ALL" in target_ufs

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = dst_path.with_suffix(".sqlite.tmp")
    if tmp_path.exists():
        tmp_path.unlink()

    conn = sqlite3.connect(tmp_path)
    wb = openpyxl.load_workbook(src_path, read_only=True, data_only=True)
    total_itens = 0
    total_analitico_comp = 0
    total_analitico_itens = 0

    try:
        conn.execute("PRAGMA synchronous = OFF;")
        conn.execute("PRAGMA journal_mode = MEMORY;")
        conn.executescript(SCHEMA_SQL)

        competencia_global = ""

        for sheet_name, (tipo, regime) in SHEET_METADATA.items():
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            uf_row_idx = 10 if tipo == "insumo" else 9

            competencia: str | None = None
            uf_cols: dict[str, int] = {}
            localidades: dict[str, str | None] = {}
            horistas: dict[str, float | None] = {}
            mensalistas: dict[str, float | None] = {}
            batch: list[tuple] = []

            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if row_idx == 3 and len(row) > 1 and row[1] is not None:
                    competencia = str(row[1]).strip()
                    if competencia:
                        competencia_global = competencia
                elif row_idx == 4:
                    start_col = 5 if tipo == "insumo" else 4
                    for col_idx in range(start_col, len(row)):
                        cell = row[col_idx]
                        if cell is None:
                            continue
                        uf_code = str(cell).strip().upper()
                        if len(uf_code) == 2 and uf_code.isalpha():
                            if include_all_ufs or uf_code in target_ufs:
                                uf_cols[uf_code] = col_idx
                elif row_idx == 5 and uf_cols:
                    for uf_code, col_idx in uf_cols.items():
                        if len(row) > col_idx and row[col_idx] is not None:
                            localidades[uf_code] = str(row[col_idx]).strip()
                elif row_idx == 6 and uf_cols:
                    for uf_code, col_idx in uf_cols.items():
                        if len(row) > col_idx:
                            horistas[uf_code] = _to_float(row[col_idx])
                elif row_idx == 7 and uf_cols:
                    for uf_code, col_idx in uf_cols.items():
                        if len(row) > col_idx:
                            mensalistas[uf_code] = _to_float(row[col_idx])
                elif row_idx == uf_row_idx:
                    start_col = 5 if tipo == "insumo" else 4
                    for col_idx in range(start_col, len(row)):
                        cell = row[col_idx]
                        if cell is None:
                            continue
                        uf_code = str(cell).strip().upper()
                        if len(uf_code) == 2 and uf_code.isalpha():
                            if include_all_ufs or uf_code in target_ufs:
                                uf_cols[uf_code] = col_idx
                elif row_idx >= 11:
                    if not uf_cols or len(row) < 4:
                        continue
                    code = _normalize_code(row[1])
                    desc = str(row[2]).strip() if row[2] is not None else ""
                    unit = str(row[3]).strip().upper() if row[3] is not None else ""
                    if not code or not desc:
                        continue
                    grupo = str(row[0]).strip() if row[0] is not None else None
                    origem_insumo = (
                        str(row[4]).strip()
                        if tipo == "insumo" and len(row) > 4 and row[4] is not None
                        else None
                    )

                    for uf_code, col_idx in uf_cols.items():
                        custo = _to_float(row[col_idx]) if len(row) > col_idx else None
                        if tipo == "insumo":
                            extra = origem_insumo
                        else:
                            as_val = _to_float(row[col_idx + 1]) if len(row) > col_idx + 1 else None
                            extra = str(as_val) if as_val is not None else None

                        batch.append(
                            (
                                sheet_name,
                                uf_code,
                                code,
                                tipo,
                                regime,
                                localidades.get(uf_code),
                                competencia,
                                grupo,
                                desc,
                                unit,
                                custo,
                                extra,
                            )
                        )

                    if len(batch) >= 5000:
                        conn.executemany(
                            "INSERT OR REPLACE INTO sinapi_itens VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                            batch,
                        )
                        total_itens += len(batch)
                        batch.clear()

            if batch:
                conn.executemany(
                    "INSERT OR REPLACE INTO sinapi_itens VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    batch,
                )
                total_itens += len(batch)
                batch.clear()

            for uf_code in uf_cols:
                conn.execute(
                    "INSERT OR REPLACE INTO sinapi_encargos VALUES (?,?,?,?,?,?)",
                    (
                        sheet_name,
                        uf_code,
                        localidades.get(uf_code),
                        competencia,
                        horistas.get(uf_code),
                        mensalistas.get(uf_code),
                    ),
                )

        if "Analítico" in wb.sheetnames:
            ws_an = wb["Analítico"]
            cab_batch: list[tuple] = []
            item_batch: list[tuple] = []

            for row_idx, row in enumerate(ws_an.iter_rows(values_only=True), start=1):
                if row_idx < 11 or len(row) < 6:
                    continue
                comp_code = _normalize_code(row[1])
                if not comp_code:
                    continue
                tipo_item = str(row[2]).strip().upper() if row[2] is not None else ""
                if not tipo_item:
                    cab_batch.append(
                        (
                            comp_code,
                            str(row[0]).strip() if row[0] is not None else None,
                            str(row[4]).strip() if row[4] is not None else "",
                            str(row[5]).strip().upper() if row[5] is not None else "",
                            str(row[7]).strip() if len(row) > 7 and row[7] is not None else None,
                        )
                    )
                    if len(cab_batch) >= 5000:
                        conn.executemany(
                            "INSERT OR REPLACE INTO sinapi_analitico_cabecalho VALUES (?,?,?,?,?)",
                            cab_batch,
                        )
                        total_analitico_comp += len(cab_batch)
                        cab_batch.clear()
                else:
                    item_batch.append(
                        (
                            comp_code,
                            tipo_item,
                            _normalize_code(row[3]) or "",
                            str(row[4]).strip() if row[4] is not None else "",
                            str(row[5]).strip().upper() if row[5] is not None else "",
                            _to_float(row[6]) if len(row) > 6 else None,
                            str(row[7]).strip() if len(row) > 7 and row[7] is not None else None,
                        )
                    )
                    if len(item_batch) >= 10000:
                        conn.executemany(
                            """INSERT INTO sinapi_analitico_itens
                               (codigo_composicao, tipo_item, codigo_item, descricao, unidade, coeficiente, situacao)
                               VALUES (?,?,?,?,?,?,?)""",
                            item_batch,
                        )
                        total_analitico_itens += len(item_batch)
                        item_batch.clear()

            if cab_batch:
                conn.executemany(
                    "INSERT OR REPLACE INTO sinapi_analitico_cabecalho VALUES (?,?,?,?,?)",
                    cab_batch,
                )
                total_analitico_comp += len(cab_batch)
            if item_batch:
                conn.executemany(
                    """INSERT INTO sinapi_analitico_itens
                       (codigo_composicao, tipo_item, codigo_item, descricao, unidade, coeficiente, situacao)
                       VALUES (?,?,?,?,?,?,?)""",
                    item_batch,
                )
                total_analitico_itens += len(item_batch)

        conn.executemany(
            "INSERT OR REPLACE INTO sinapi_meta VALUES (?,?)",
            [
                ("source_file", src_path.name),
                ("competencia", competencia_global),
                ("ufs_indexed", "ALL" if include_all_ufs else ",".join(sorted(target_ufs))),
            ],
        )
        conn.commit()
    finally:
        wb.close()
        conn.close()

    tmp_path.replace(dst_path)
    elapsed = round(time.perf_counter() - t0, 2)
    return {
        "sqlite_path": str(dst_path),
        "size_mb": round(dst_path.stat().st_size / (1024 * 1024), 2),
        "total_itens": total_itens,
        "total_analitico_composicoes": total_analitico_comp,
        "total_analitico_itens": total_analitico_itens,
        "elapsed_seconds": elapsed,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Indexa SINAPI_Referência_2026_03.xlsx em SQLite.")
    parser.add_argument("--xlsx", type=Path, default=DEFAULT_SINAPI_PATH)
    parser.add_argument("--out", type=Path, default=DEFAULT_SQLITE_PATH)
    parser.add_argument("--ufs", nargs="+", default=["PR"], help="UFs para indexar (ex: PR ou ALL).")
    args = parser.parse_args()
    stats = build_sinapi_sqlite_index(args.xlsx, args.out, ufs=args.ufs)
    print(stats)


if __name__ == "__main__":
    main()
