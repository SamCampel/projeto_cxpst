# -*- coding: utf-8 -*-
"""
Adaptador fino sobre o psycopg (Postgres) que imita o trecho de sqlite3 usado pelo sistema:
  conn.execute(sql_com_?, params) -> cursor com .fetchone() / .fetchall() / iteração / .rowcount / .lastrowid
Linhas são dicionários (r["campo"], dict(r)).
"""
import re

import psycopg
from psycopg.rows import dict_row

# tabelas cuja chave é "id" serial (para preencher lastrowid)
TABELAS_ID = {"imoveis", "caixas", "atribuicoes", "historico", "sugestoes_ia", "importacoes",
              "usuarios", "login_falhas", "backups"}

_RE_INSERT = re.compile(r"^\s*INSERT\s+(OR\s+IGNORE\s+)?INTO\s+(\w+)", re.I)
_RE_LIKE = re.compile(r"\bLIKE\b", re.I)


def traduzir(sql):
    """SQLite -> Postgres. Retorna (sql, quer_lastrowid)."""
    quer_id = False
    m = _RE_INSERT.match(sql)
    if m:
        tabela = m.group(2).lower()
        if m.group(1):
            sql = _RE_INSERT.sub(lambda x: f"INSERT INTO {x.group(2)}", sql, count=1).rstrip().rstrip(";") + " ON CONFLICT DO NOTHING"
        elif tabela in TABELAS_ID and "RETURNING" not in sql.upper():
            sql = sql.rstrip().rstrip(";") + " RETURNING id"
            quer_id = True
    sql = _RE_LIKE.sub("ILIKE", sql)
    sql = sql.replace("%", "%%").replace("?", "%s")
    return sql, quer_id


class Cursor:
    def __init__(self, cur, quer_id):
        self._c = cur
        self.lastrowid = None
        if quer_id and cur.description:
            r = cur.fetchone()
            self.lastrowid = r["id"] if r else None

    @property
    def rowcount(self):
        return self._c.rowcount

    def fetchone(self):
        return self._c.fetchone() if self._c.description else None

    def fetchall(self):
        return self._c.fetchall() if self._c.description else []

    def __iter__(self):
        return iter(self.fetchall())


class Conexao:
    def __init__(self, url):
        # autocommit + BEGIN/COMMIT explícitos (mesmo estilo do sqlite3 com isolation_level=None).
        # prepare_threshold=None: compatível com o pooler (PgBouncer) do Neon/Supabase.
        self._c = psycopg.connect(url, autocommit=True, row_factory=dict_row, prepare_threshold=None,
                                  connect_timeout=10)

    def execute(self, sql, params=()):
        sql, quer_id = traduzir(sql)
        cur = self._c.execute(sql, tuple(params))
        return Cursor(cur, quer_id)

    def executescript(self, script):
        for parte in [p.strip() for p in script.split(";\n") if p.strip()]:
            self._c.execute(parte)

    def close(self):
        try:
            self._c.close()
        except Exception:
            pass
