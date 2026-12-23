"""Camada de persistência (SQLite). A planilha é só uma *visão* destes dados."""
import json
import os
import sqlite3
from datetime import datetime

SCHEMA = """
CREATE TABLE IF NOT EXISTS submissions (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    equipamento      TEXT    NOT NULL,
    operador         TEXT    NOT NULL,
    turno            TEXT    NOT NULL,
    data             TEXT    NOT NULL,          -- ISO yyyy-mm-dd
    horimetro_inicio REAL    NOT NULL,
    horimetro_fim    REAL    NOT NULL,
    respostas        TEXT    NOT NULL,          -- JSON: ["C","NC","NA",...]
    observacao       TEXT    NOT NULL DEFAULT '',
    criado_em        TEXT    NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_sub_eq_data ON submissions (equipamento, data);
-- uma única garantia de "sem duplicidade", feita pelo próprio banco (vale mesmo com envios simultâneos)
CREATE UNIQUE INDEX IF NOT EXISTS uq_sub_eq_data_turno ON submissions (equipamento, data, turno);
"""


class DuplicateError(Exception):
    """Já existe check-list deste equipamento nesta data e turno."""


def connect(path):
    con = sqlite3.connect(path, timeout=10)
    con.row_factory = sqlite3.Row
    return con


def init_db(path):
    con = connect(path)
    try:
        with con:
            con.executescript(SCHEMA)
    finally:
        con.close()
    try:  # o arquivo guarda nomes de operadores: só o dono do processo deve ler
        os.chmod(path, 0o600)
    except OSError:
        pass  # Windows ou volume que não aceita chmod


def insert_submission(path, s):
    con = connect(path)
    try:
        with con:
            cur = con.execute(
                """INSERT INTO submissions
                   (equipamento, operador, turno, data, horimetro_inicio,
                    horimetro_fim, respostas, observacao, criado_em)
                   VALUES (?,?,?,?,?,?,?,?,?)""",
                (s["equipamento"], s["operador"], s["turno"], s["data"],
                 s["horimetro_inicio"], s["horimetro_fim"],
                 json.dumps(s["respostas"]), s["observacao"],
                 datetime.now().isoformat(timespec="seconds")),
            )
            return cur.lastrowid
    except sqlite3.IntegrityError as exc:
        raise DuplicateError from exc
    finally:
        con.close()


def _row(r):
    d = dict(r)
    d["respostas"] = json.loads(d["respostas"])
    return d


def list_submissions(path, equipamento, month=None):
    """Registros de um equipamento (opcionalmente de um mês 'YYYY-MM'), em ordem cronológica."""
    sql, args = "SELECT * FROM submissions WHERE equipamento = ?", [equipamento]
    if month:
        sql += " AND substr(data, 1, 7) = ?"
        args.append(month)
    sql += " ORDER BY data, id"
    con = connect(path)
    try:
        return [_row(r) for r in con.execute(sql, args)]
    finally:
        con.close()


def last_horimetro(path, equipamento):
    con = connect(path)
    try:
        r = con.execute(
            "SELECT horimetro_fim FROM submissions WHERE equipamento = ? "
            "ORDER BY data DESC, id DESC LIMIT 1", (equipamento,)).fetchone()
    finally:
        con.close()
    return r["horimetro_fim"] if r else None
