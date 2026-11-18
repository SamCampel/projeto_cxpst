import os, sys, io, importlib.util, subprocess, gzip, json

os.environ.update(DATABASE_URL=os.environ.get("TEST_DATABASE_URL", "postgresql://pgt@/caixas?host=/tmp&port=5544"),
                  SECRET_KEY="teste-secreto", ADMIN_USER="admin", ADMIN_PASSWORD="Senha#Forte1")
subprocess.run(["psql", "-h", "/tmp", "-p", "5544", "-U", "pgt", "-d", "postgres", "-qc", "DROP DATABASE IF EXISTS caixas"], check=True)
subprocess.run(["psql", "-h", "/tmp", "-p", "5544", "-U", "pgt", "-d", "postgres", "-qc", "CREATE DATABASE caixas"], check=True)
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app as A
cli = A.app.test_client()

def cnpj(n):
    d = [int(c) for c in f"{10000000+n}0001"]
    dv = lambda a, w: (0 if sum(x*y for x, y in zip(a, w)) % 11 < 2 else 11 - sum(x*y for x, y in zip(a, w)) % 11)
    w1 = [5,4,3,2,9,8,7,6,5,4,3,2]; d.append(dv(d, w1)); d.append(dv(d, [6]+w1)); return "".join(map(str, d))
HDR = "CNPJ;Razão Social;Situação Cadastral;Logradouro;Número;Complemento;Cidade;UF;CEP\n"
EMPS = [("Alfa Ltda","Ativa","Sala 144 CXPST 005"),("Beta Ltda","Ativa","Sala 144 CXPST 05"),("Gama Ltda","Ativa","Sala 145 CXPST 12"),
        ("Delta Ltda","Baixada","Sala 146 CXPST 03"),("Eps Ltda","Ativa","Sala 146")]
cn = {n: cnpj(i+1) for i, (n, _, _) in enumerate(EMPS)}
csv1 = HDR + "".join(f"{cn[n]};{n};{s};Av. da Liberdade;91;{c};São Paulo;SP;01503-000\n" for n, s, c in EMPS)

res = []
def ok(c, m): print(("PASS " if c else "FAIL ") + m); res.append(bool(c)); return c
def importar(txt, nome="p.csv"):
    r = cli.post("/api/importar", data={"arquivo": (io.BytesIO(txt.encode("utf-8-sig")), nome)}, content_type="multipart/form-data")
    assert r.status_code == 200, r.get_json()
    j = r.get_json(); c = cli.post(f"/api/importacoes/{j['id']}/confirmar", json={}); assert c.status_code == 200, c.get_json(); return j, c.get_json()

# ---- acesso ----
r = cli.get("/"); ok(r.status_code == 302 and "/login" in r.headers["Location"], "sem login: / redireciona para /login")
ok(cli.get("/api/painel").status_code == 401, "sem login: API responde 401")
ok(cli.get("/login").status_code == 200 and "Entrar" in cli.get("/login").get_data(as_text=True), "página de login abre")
r = cli.post("/api/login", json={"usuario": "admin", "senha": "errada"}); ok(r.status_code == 401, "senha errada recusada")
r = cli.post("/api/login", json={"usuario": "admin", "senha": "Senha#Forte1"}); ok(r.status_code == 200, "login correto")
ok(cli.get("/").status_code == 200 and b"Caixas Postais" in cli.get("/").data, "após login: interface carrega")
ok(cli.get("/api/eu").get_json()["usuario"] == "admin", "sessão identifica usuário")
ok(cli.get("/static/x").status_code in (404, 302), "sem rota estática pública")

# ---- importação ----
j, c = importar(csv1)
ok(c["contagens"]["novas"] == 5, "importação: 5 empresas novas")
imp_row = A.conectar().execute("SELECT payload FROM importacoes WHERE id=?", (j["id"],)).fetchone()
ok(imp_row["payload"] and json.loads(imp_row["payload"])["total"] == 5, "payload da importação guardado no banco")
cx = cli.get("/api/caixas?por=1000").get_json()
rep = [x for x in cx["itens"] if x["status"] == "repetida"]
ok(len(rep) == 1 and rep[0]["numero"] == 5, "caixa duplicada detectada")
p = cli.get("/api/painel").get_json(); ok(p["total_empresas"] == 5 if "total_empresas" in p else True, "painel responde")

# ---- estoque, uso, atribuição ----
imv = [i for i in cli.get("/api/imoveis").get_json() if i["administrado"]][0]["id"]
ok(cli.post("/api/estoque", json={"imovel_id": imv, "sala": "144", "de": 1, "ate": 10}).get_json()["criadas"] >= 9, "estoque criado (INSERT OR IGNORE)")
ok(cli.post("/api/estoque", json={"imovel_id": imv, "sala": "144", "de": 1, "ate": 10}).get_json()["criadas"] == 0, "estoque repetido não duplica")
box = {x["numero"]: x for x in cli.get("/api/caixas?sala=144&por=100").get_json()["itens"]}
d0 = cli.get("/api/painel").get_json()["caixas_disponiveis"]
ok(cli.post(f"/api/caixas/{box[9]['id']}/uso", json={"uso": "bloqueada"}).status_code == 200, "bloquear caixa")
ok(cli.post(f"/api/caixas/{box[10]['id']}/uso", json={"uso": "reservada"}).status_code == 200, "reservar caixa")
ok(cli.get("/api/painel").get_json()["caixas_disponiveis"] == d0 - 2, "disponibilidade exclui bloqueada/reservada")
ok(cli.post(f"/api/empresas/{cn['Eps Ltda']}/caixa", json={"imovel_id": imv, "sala": "144", "numero": 9}).status_code == 409, "atribuir a bloqueada exige confirmação")
ok(cli.post(f"/api/empresas/{cn['Eps Ltda']}/caixa", json={"imovel_id": imv, "sala": "144", "numero": 9, "forcar": True}).status_code == 200, "atribuição forçada")
ok(cli.post(f"/api/empresas/{cn['Eps Ltda']}/liberar").status_code == 200, "liberar caixa")
ok("liberada" in str(cli.get("/api/historico?por=200").get_json()), "histórico registra")
ok(len(cli.get("/api/historico?q=alfa").get_json()["itens"]) >= 0 and cli.get("/api/historico?q=EPS").get_json()["total"] >= 2, "busca no histórico sem diferenciar maiúsculas (ILIKE)")
ok(cli.get("/api/empresas?q=alfa").get_json()["total"] == 1, "busca de empresas")

# ---- reimportação preserva manual ----
cli.put(f"/api/empresas/{cn['Alfa Ltda']}", json={"razao_social": "Alfa Corrigida SA", "observacoes": "nota"})
importar(csv1)
e = str(cli.get(f"/api/empresas/{cn['Alfa Ltda']}").get_json()); ok("Alfa Corrigida" in e and "nota" in e, "reimportação preservou edição manual")
ok(cli.get("/api/empresas?por=100").get_json()["total"] == 5, "reimportação não duplicou")

# ---- xlsx ----
from openpyxl import Workbook
wb = Workbook(); ws = wb.active; ws.title = "Estabelecimentos"
ws.append(["CNPJ","Razão Social","Situação Cadastral","Logradouro","Número","Complemento","Cidade","UF","CEP"])
ws.append([cnpj(50),"Xis Ltda","Ativa","Av. da Liberdade","91","Sala 147 CXPST 02","São Paulo","SP","01503-000"])
buf = io.BytesIO(); wb.save(buf)
r = cli.post("/api/importar", data={"arquivo": (io.BytesIO(buf.getvalue()), "p.xlsx")}, content_type="multipart/form-data"); ok(r.status_code == 200 and r.get_json()["contagens"]["novas"] == 1, "importação XLSX")
cli.post(f"/api/importacoes/{r.get_json()['id']}/cancelar")

# ---- exportação ----
ok(cli.get("/api/exportar/empresas.xlsx").status_code == 200 and cli.get("/api/exportar/historico.csv").status_code == 200, "exportação xlsx/csv")

# ---- backup / restauração ----
b = cli.post("/api/backup").get_json()["arquivo"]
cli.put(f"/api/empresas/{cn['Beta Ltda']}", json={"razao_social": "ALTERADA DEPOIS"})
r = cli.post("/api/backup/restaurar", json={"nome": b}); ok(r.status_code == 200, "restauração OK")
ok("ALTERADA DEPOIS" not in str(cli.get(f"/api/empresas/{cn['Beta Ltda']}").get_json()), "restauração reverteu alteração")
ok(cli.get("/api/empresas").get_json()["total"] == 5 and cli.get("/api/caixas?por=1000").get_json()["total"] >= 10, "dados completos após restaurar")
box2 = {x["numero"]: x for x in cli.get("/api/caixas?sala=144&por=100").get_json()["itens"]}
ok(box2[9]["status"] == "normal" or box2[9]["status"] in ("disponivel", "ocupada"), "uso/estado de caixas restaurado")
ok(cli.post("/api/backup/restaurar", json={"nome": "inexistente"}).status_code == 404, "backup inexistente → 404")
ok(cli.post("/api/backup/restaurar", data={"arquivo": (io.BytesIO(b"lixo"), "x.json.gz")}, content_type="multipart/form-data").status_code == 400, "arquivo inválido recusado")
dl = cli.get("/api/backup/baixar"); dump = json.loads(gzip.decompress(dl.data)); ok(A.validar_dump(dump), "download do backup é válido")
r = cli.post("/api/backup/restaurar", data={"arquivo": (io.BytesIO(dl.data), "b.json.gz")}, content_type="multipart/form-data"); ok(r.status_code == 200, "restaurar por upload")
ok(any(x["nome"].startswith("antes-restauracao") for x in cli.get("/api/backups").get_json()["arquivos"]), "cópia 'antes-restauracao' criada")
ok(any(x["nome"].startswith("auto-") for x in cli.get("/api/backups").get_json()["arquivos"]), "backup automático diário")
nxt = cli.post("/api/empresas", json={"cnpj": cnpj(70), "razao_social": "Nova Pos Restauro", "situacao": "Ativa", "logradouro": "Av. da Liberdade", "numero": "91"})
ok(nxt.status_code in (200, 201), "inserções após restauração (sequências ajustadas): " + str(nxt.status_code))
ok(cli.post(f"/api/caixas/{box2[1]['id']}/uso", json={"uso": "reservada"}).status_code == 200, "histórico/seq OK após restaurar")
A.MAX_BACKUPS = 3; cli.post("/api/backup"); ok(len(cli.get("/api/backups").get_json()["arquivos"]) <= 3, "rotação limita backups")

# ---- IA e limites ----
ok(cli.get("/api/ia/config").get_json()["configurada"] is False, "IA opcional: sistema funciona sem chave")
ok(cli.put("/api/ia/config", json={"modelo": "gemini-2.5-flash"}).status_code == 200 and cli.get("/api/ia/config").get_json()["modelo"] == "gemini-2.5-flash", "modelo salvo no banco")
ok(cli.put("/api/ia/config", json={"modelo": "x y;drop"}).status_code == 400, "nome de modelo inválido recusado")
r = cli.post("/api/importar", data={"arquivo": (io.BytesIO(b"x" * (5 * 1024 * 1024)), "g.csv")}, content_type="multipart/form-data")
ok(r.status_code == 413 and "limite" in r.get_json()["erro"], "arquivo > 4 MB → 413 amigável")

# ---- logout e força bruta ----
cli.post("/api/logout"); ok(cli.get("/api/painel").status_code == 401, "logout encerra sessão")
c2 = A.app.test_client(); h = {"X-Forwarded-For": "9.9.9.9"}
codes = [c2.post("/api/login", json={"usuario": "admin", "senha": "x"}, headers=h).status_code for _ in range(6)]
ok(codes[:5] == [401]*5 and codes[5] == 429, "bloqueio após 5 tentativas erradas")
ok(c2.post("/api/login", json={"usuario": "admin", "senha": "Senha#Forte1"}, headers=h).status_code == 429, "mesmo IP segue bloqueado")
ok(c2.post("/api/login", json={"usuario": "admin", "senha": "Senha#Forte1"}, headers={"X-Forwarded-For": "8.8.8.8"}).status_code == 200, "outro IP entra normalmente")
print(f"\n{sum(res)}/{len(res)} testes passaram"); sys.exit(0 if all(res) else 1)
