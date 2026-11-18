# -*- coding: utf-8 -*-
"""
Copia os dados do sistema local (dados/caixas.db, SQLite) para o Postgres da Vercel.

Uso (no seu computador, com DATABASE_URL apontando para o Postgres de produção):
    pip install -r requirements.txt
    set DATABASE_URL=postgresql://...            (Windows)   |   export DATABASE_URL=...   (Mac/Linux)
    python migrar_sqlite_para_postgres.py caminho\\para\\caixas.db

O SQLite é aberto somente para leitura e não é alterado. Se o Postgres já tiver empresas, o script para.
"""
import os
import sqlite3
import sys

os.environ.setdefault("SECRET_KEY", "migracao")
import app as sistema  # noqa: E402  (reaproveita schema e conexão)

ORDEM = ["imoveis", "caixas", "empresas", "importacoes", "atribuicoes", "historico", "sugestoes_ia"]


def main():
    if len(sys.argv) < 2 or not os.path.isfile(sys.argv[1]):
        sys.exit("Informe o caminho do arquivo caixas.db.  Ex.: python migrar_sqlite_para_postgres.py dados\\caixas.db")
    forcar = "--forcar" in sys.argv
    origem = sqlite3.connect(f"file:{sys.argv[1]}?mode=ro", uri=True)
    origem.row_factory = sqlite3.Row
    sistema._inicializado["ok"] = False
    sistema.init_db()
    dst = sistema.conectar()
    if dst.execute("SELECT 1 FROM empresas LIMIT 1").fetchone() and not forcar:
        sys.exit("O Postgres já tem empresas cadastradas. Nada foi copiado (use --forcar para apagar e substituir).")
    sistema.backup_db("antes-migracao", dst)
    with sistema.tx(dst):
        dst.execute("TRUNCATE " + ", ".join(ORDEM) + " RESTART IDENTITY CASCADE")
        for t in ORDEM:
            try:
                cols_src = [r[1] for r in origem.execute(f"PRAGMA table_info({t})")]
            except sqlite3.Error:
                continue
            cols_dst = {r["column_name"] for r in dst.execute(
                "SELECT column_name FROM information_schema.columns WHERE table_name=?", (t,))}
            cols = [c for c in cols_src if c in cols_dst]
            n = 0
            for r in origem.execute(f"SELECT {','.join(cols)} FROM {t}"):
                dst.execute(f"INSERT INTO {t}({','.join(cols)}) VALUES ({','.join('?' * len(cols))})", list(r))
                n += 1
            print(f"{t}: {n} registros")
        for t in ORDEM:
            if t != "empresas":
                dst.execute(f"SELECT setval(pg_get_serial_sequence('{t}','id'), COALESCE((SELECT MAX(id) FROM {t}),1), "
                            f"(SELECT MAX(id) FROM {t}) IS NOT NULL)")
    print("Migração concluída. Confira o Painel no sistema.")


if __name__ == "__main__":
    main()
