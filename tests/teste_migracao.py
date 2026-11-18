import os, sys, io, subprocess, tempfile, importlib.util, importlib.machinery, sqlite3
PSQL = ["psql", "-h", "/tmp", "-p", "5544", "-U", "pgt", "-At"]
for q in ("DROP DATABASE IF EXISTS migr", "CREATE DATABASE migr"):
    subprocess.run(PSQL + ["-d", "postgres", "-qc", q], check=True)
dados = tempfile.mkdtemp(); os.environ["CAIXAS_DADOS"] = dados
spec = importlib.util.spec_from_loader("orig", importlib.machinery.SourceFileLoader("orig", "/home/claude/tests/app_orig.py"))
old = importlib.util.module_from_spec(spec); spec.loader.exec_module(old)
cli = old.app.test_client()
def cnpj(n):
    d = [int(c) for c in f"{10000000+n}0001"]
    dv = lambda a, w: (0 if sum(x*y for x, y in zip(a, w)) % 11 < 2 else 11 - sum(x*y for x, y in zip(a, w)) % 11)
    w1 = [5,4,3,2,9,8,7,6,5,4,3,2]; d.append(dv(d, w1)); d.append(dv(d, [6]+w1)); return "".join(map(str, d))
csv = "CNPJ;Razão Social;Situação Cadastral;Logradouro;Número;Complemento;Cidade;UF;CEP\n" + "".join(
    f"{cnpj(i)};Empresa {i};Ativa;Av. da Liberdade;91;Sala 14{i%3+4} CXPST {i:03d};São Paulo;SP;01503-000\n" for i in range(1, 21))
r = cli.post("/api/importar", data={"arquivo": (io.BytesIO(csv.encode("utf-8-sig")), "p.csv")}, content_type="multipart/form-data")
cli.post(f"/api/importacoes/{r.get_json()['id']}/confirmar", json={})
cli.put(f"/api/empresas/{cnpj(3)}", json={"razao_social": "Corrigida à mão"})
db = os.path.join(dados, "caixas.db")
sq = sqlite3.connect(db); cont = {t: sq.execute(f"select count(*) from {t}").fetchone()[0] for t in ["imoveis","caixas","empresas","atribuicoes","historico","importacoes"]}
env = dict(os.environ, DATABASE_URL="postgresql://pgt@/migr?host=/tmp&port=5544", SECRET_KEY="x")
env.pop("CAIXAS_DADOS", None)
p = subprocess.run([sys.executable, "migrar_sqlite_para_postgres.py", db], env=dict(env, PYTHONPATH="."), capture_output=True, text=True, cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
print(p.stdout[-600:], p.stderr[-600:] if p.returncode else "")
res = []
def ok(c, m): print(("PASS " if c else "FAIL ") + m); res.append(bool(c))
ok(p.returncode == 0, "script de migração executou")
for t, n in cont.items():
    got = int(subprocess.run(PSQL + ["-d", "migr", "-c", f"select count(*) from {t}"], capture_output=True, text=True).stdout.strip() or -1)
    ok(got == n, f"{t}: {n} registros copiados (Postgres: {got})")
ok("Corrigida à mão" in subprocess.run(PSQL + ["-d", "migr", "-c", "select razao_social from empresas"], capture_output=True, text=True).stdout, "edição manual e acentos preservados")
ok("campos_manuais" and "razao_social" in subprocess.run(PSQL + ["-d", "migr", "-c", f"select campos_manuais from empresas where cnpj='{cnpj(3)}'"], capture_output=True, text=True).stdout, "campos manuais preservados")
p2 = subprocess.run([sys.executable, "migrar_sqlite_para_postgres.py", db], env=dict(env, PYTHONPATH="."), capture_output=True, text=True, cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ok(p2.returncode != 0 and "já tem empresas" in (p2.stderr + p2.stdout), "segunda execução é recusada (não sobrescreve)")
print(f"\n{sum(res)}/{len(res)} passaram"); sys.exit(0 if all(res) else 1)
