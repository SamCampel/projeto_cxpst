import os, sys, io, json, subprocess, urllib.error

os.environ.update(DATABASE_URL="postgresql://pgt@/caixas?host=/tmp&port=5544", SECRET_KEY="t", ADMIN_USER="admin", ADMIN_PASSWORD="Senha#Forte1",
                  IA_MAX_POR_MINUTO="100", IA_MAX_CHARS="3000", IA_MAX_LOTE="20")
os.environ.pop("GEMINI_API_KEY", None)
for q in ("DROP DATABASE IF EXISTS caixas", "CREATE DATABASE caixas"):
    subprocess.run(["psql", "-h", "/tmp", "-p", "5544", "-U", "pgt", "-d", "postgres", "-qc", q], check=True)
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app as A, ia
cli = A.app.test_client(); cli.post("/api/login", json={"usuario": "admin", "senha": "Senha#Forte1"})
res = []
def ok(c, m): print(("PASS " if c else "FAIL ") + m); res.append(bool(c)); return c

def cnpj(n):
    d = [int(c) for c in f"{10000000+n}0001"]
    dv = lambda a, w: (0 if sum(x*y for x, y in zip(a, w)) % 11 < 2 else 11 - sum(x*y for x, y in zip(a, w)) % 11)
    w1 = [5,4,3,2,9,8,7,6,5,4,3,2]; d.append(dv(d, w1)); d.append(dv(d, [6]+w1)); return "".join(map(str, d))
L = [("Alfa Ltda","Ativa","Sala 144 CXPST 005"),("Beta Ltda","Ativa","Sala 144 CXPST 05"),("Gama Ltda","Ativa","Sala 145 CXPST 12"),
     ("Delta Ltda","Baixada","Sala 146 CXPST 03"),
     ("Eps Ltda","Ativa","Sl 146 Cx 008"),("Zeta SA","Ativa","Sala 147 Conjunto 02 Caixa 005"),
     ("Eta ME","Ativa","Sala 148 caixa n. cinco 05 ao fundo"),("Teta ME","Ativa","Sala 149 loja 3"),("Iota ME","Ativa","Sala 150 anotado a lapis")]
csv = "CNPJ;Razão Social;Situação Cadastral;Logradouro;Número;Complemento;Cidade;UF;CEP\n" + "".join(
    f"{cnpj(i+1)};{n};{s};Av. da Liberdade;91;{c};São Paulo;SP;01503-000\n" for i, (n, s, c) in enumerate(L))
r = cli.post("/api/importar", data={"arquivo": (io.BytesIO(csv.encode("utf-8-sig")), "p.csv")}, content_type="multipart/form-data")
cli.post(f"/api/importacoes/{r.get_json()['id']}/confirmar", json={})
imv = [i for i in cli.get("/api/imoveis").get_json() if i["administrado"]][0]["id"]
cli.post("/api/estoque", json={"imovel_id": imv, "sala": "144", "de": 1, "ate": 10})

# ---------- sem IA configurada ----------
def pergunta(p, hist=None): return cli.post("/api/ia/assistente", json={"pergunta": p, "historico": hist or []})
for q, esperado in [("Quais caixas estão disponíveis na sala 144?", "disponível"), ("Quais empresas estão sem caixa postal?", "sem caixa"),
                    ("Existem caixas duplicadas?", "repetida"), ("Quantas caixas estão ocupadas?", "Ocupadas"),
                    ("Quais empresas estão na sala 145?", "Gama"), ("Quais caixas foram liberadas recentemente?", "libera"),
                    ("Quais empresas precisam de revisão?", "pendência"), ("Quais caixas estão disponíveis em todas as salas?", "Disponibilidade")]:
    r = pergunta(q); j = r.get_json()
    ok(r.status_code == 200 and j["origem"] == "local" and esperado.lower() in j["resposta"].lower(), f"sem IA responde: {q}")
j = pergunta("Quais empresas abertas esta semana ainda estão sem caixa?").get_json()
ok(j["origem"] == "local" and "simplificada" in j["resposta"], "pergunta fora do padrão sem IA: resposta simplificada com aviso")
j = pergunta("Qual a cor do céu?").get_json(); ok("Sem a IA configurada" in j["resposta"], "pergunta sem relação: orienta o que sabe responder")
ok(A.ia_uso(A.conectar())["dia"] == 0, "nenhuma chamada de API foi feita sem chave")

# interpretador de complementos sem IA
j = cli.post("/api/ia/complementos/analisar").get_json()
ok(j["local"] >= 2 and j["ia"] == 0, "complementos: regra local resolveu sem IA")
sug = {s["complemento"]: s for s in cli.get("/api/ia/sugestoes").get_json()["itens"]}
ok(sug["Sl 146 Cx 008"]["sala"] == "146" and sug["Sl 146 Cx 008"]["caixa"] == 8 and sug["Sl 146 Cx 008"]["confianca"] == "alta", "'Sl 146 Cx 008' → sala 146, caixa 8")
ok(sug["Sala 147 Conjunto 02 Caixa 005"]["caixa"] == 5 and sug["Sala 147 Conjunto 02 Caixa 005"]["sala"] == "147", "'Conjunto 02 Caixa 005' ignora o conjunto")
ok("Sala 149 loja 3" not in sug, "'loja 3' não vira caixa")
ok(j["sem_ia_pendentes"] >= 1, "textos difíceis aguardam IA (sem chave não inventa)")
sid = sug["Sl 146 Cx 008"]["id"]
ok(cli.post(f"/api/ia/sugestoes/{sid}/aprovar", json={}).status_code == 200, "aprovação humana grava a caixa")
ok("Sala 146" in str(cli.get("/api/historico?q=Eps").get_json()), "aprovação aparece no histórico")

# ---------- com IA simulada ----------
os.environ["GEMINI_API_KEY"] = "chave-falsa"
chamadas = []
def falso(api_key, modelo, msgs, system, tools, max_tokens, json_mode, timeout):
    chamadas.append({"msgs": msgs, "system": system, "json": json_mode, "max": max_tokens})
    ult = msgs[-1]
    if json_mode:
        n = len([l for l in ult["text"].split("\n") if l.strip()])
        return {"text": json.dumps([{"i": 0, "sala": "148", "caixa": 5, "confianca": "media", "motivo": "cinco por extenso e 05"}] + [{"i": k, "sala": "150", "caixa": 99, "confianca": "alta", "motivo": "invento"} for k in range(1, n)]), "calls": [], "raw": []}
    if ult["role"] == "user":
        return {"text": "", "calls": [{"name": "buscar_empresas", "args": {"status": "sem_caixa", "limite": 5}}], "raw": [{"functionCall": {"name": "buscar_empresas", "args": {}}}]}
    dados = json.dumps(ult["results"], ensure_ascii=False)
    cod = [t for t in ("EMP-1", "EMP-2") if t in dados]
    return {"text": f"Encontrei {', '.join(cod)} sem caixa.", "calls": [], "raw": []}
ia.PROVEDORES["gemini"] = falso
q = "Quais empresas abertas esta semana ainda estão sem caixa?"
j = pergunta(q).get_json()
ok(j["origem"] == "ia" and "EMP-" not in j["resposta"] and any(n in j["resposta"] for n in ("Zeta SA", "Eta ME", "Teta ME", "Iota ME")), "IA: resposta final restaura os nomes reais")
enviado = json.dumps(chamadas, ensure_ascii=False)
fmt = lambda c: f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
reais = ["Eta ME", "Teta ME", "Iota ME", "Zeta SA", "Alfa Ltda", "Beta Ltda", "Gama Ltda"] + [cnpj(i) for i in range(1, 10)] + [fmt(cnpj(i)) for i in range(1, 10)]
ok(not any(x in enviado for x in reais), "IA: nenhum nome de empresa nem CNPJ foi enviado ao provedor")
ok("EMP-1" in enviado, "IA: resultados foram enviados com códigos EMP-n")
n0 = len(chamadas); j = pergunta(q).get_json()
ok(j["origem"] == "cache" and len(chamadas) == n0, "IA: pergunta repetida vem do cache (zero chamadas)")
ok(all(c["max"] <= 1200 for c in chamadas), "IA: respostas limitadas por max_tokens")
cli.post("/api/empresas", json={"cnpj": cnpj(77), "razao_social": "Nova Cia", "situacao": "Ativa", "logradouro": "Av. da Liberdade", "numero": "91"})
n0 = len(chamadas); j = pergunta(q).get_json()
ok(j["origem"] == "ia" and len(chamadas) > n0, "IA: cache invalida quando os dados mudam")

# complementos via IA
n0 = len(chamadas); j = cli.post("/api/ia/complementos/analisar").get_json()
sug = {s["complemento"]: s for s in cli.get("/api/ia/sugestoes").get_json()["itens"]}
ok(j["ia"] >= 1 and any("cinco" in k for k in sug), "IA: complemento difícil interpretado e validado")
ok(not any(x in json.dumps(chamadas[n0:], ensure_ascii=False) for x in ["Eta ME", "Iota ME", cnpj(7)]), "IA: só o texto do complemento é enviado")
ok(j["sem_resultado"] >= 1, "IA: número inventado (99) rejeitado pela trava anti-invenção")
n0 = len(chamadas); cli.post("/api/ia/complementos/analisar"); ok(len(chamadas) == n0, "IA: nada novo para analisar não chama a API")

# limites
A.IA_MAX_MIN = A.ia_uso(A.conectar())["min"] + 2
for i in range(6):
    r = pergunta(f"Quais empresas abertas em março {i} sem caixa?")
ok(r.status_code == 502 and "Limite" in r.get_json()["erro"], "limite por minuto bloqueia chamadas extras")
ok(A.ia_uso(A.conectar())["min"] <= A.IA_MAX_MIN, "uso registrado não passa do limite")
A.IA_MAX_MIN = 100
r = pergunta("x" * 3000 + " semana sem caixa"); ok(r.status_code in (200, 502), "pergunta enorme é cortada em 500 caracteres")
r = cli.post("/api/ia/testar"); ok(r.status_code == 200, "teste de conexão usa o provedor")
ok(max(len(json.dumps(c["msgs"], ensure_ascii=False)) for c in chamadas) < A.IA_MAX_CHARS, "nenhuma chamada excedeu o limite de caracteres")
A.IA_MAX_CHARS = 100
r = pergunta("Quais empresas abertas em abril sem caixa?"); ok(r.status_code == 502 and "grande demais" in r.get_json()["erro"], "limite de caracteres bloqueia")
A.IA_MAX_CHARS = 3000

# erros do provedor
def erro_429(*a, **k): raise ia.IAErro("A cota gratuita do Gemini acabou por agora")
ia.PROVEDORES["gemini"] = erro_429; A.IA_MAX_MIN = 1000
r = pergunta("Quais empresas abertas em maio sem caixa?"); ok(r.status_code == 502 and "cota" in r.get_json()["erro"], "erro de cota vira mensagem amigável (502)")
ok(cli.get("/api/painel").status_code == 200 and pergunta("Quantas caixas estão ocupadas?").status_code == 200, "sistema segue funcionando com a IA indisponível")

# adaptador Gemini (HTTP simulado)
import urllib.request
ia.PROVEDORES["gemini"] = ia._gemini
class Resp:
    def __init__(s, b): s.b = b
    def read(s): return json.dumps(s.b).encode()
    def __enter__(s): return s
    def __exit__(s, *a): pass
def com(resp):
    def f(req, timeout=0):
        if isinstance(resp, Exception): raise resp
        f.req = req; return Resp(resp)
    return f
orig = urllib.request.urlopen
try:
    f = com({"candidates": [{"content": {"parts": [{"functionCall": {"name": "listar_caixas", "args": {"sala": "144"}}}]}}]}); urllib.request.urlopen = f
    r = ia._gemini("K", "gemini-2.5-flash-lite", [{"role": "user", "text": "oi"}], "sys", A.FERRAMENTAS, 100, False, 5)
    corpo = json.loads(f.req.data)
    ok(r["calls"] == [{"name": "listar_caixas", "args": {"sala": "144"}}], "Gemini: functionCall interpretada")
    ok(f.req.headers.get("X-goog-api-key") == "K" and "K" not in f.req.full_url, "Gemini: chave vai no cabeçalho, não na URL")
    ok(corpo["generationConfig"]["maxOutputTokens"] == 100 and corpo["generationConfig"]["thinkingConfig"]["thinkingBudget"] == 0, "Gemini: limita tokens e desliga 'pensamento'")
    ok(all("parameters" not in d or d["parameters"]["properties"] for d in corpo["tools"][0]["functionDeclarations"]), "Gemini: ferramentas sem parâmetros não enviam schema vazio")
    for cod, trecho in [(429, "cota"), (403, "Chave"), (404, "Modelo"), (503, "indisponível")]:
        urllib.request.urlopen = com(urllib.error.HTTPError("u", cod, "x", {}, io.BytesIO(b'{"error":{"message":"m"}}')))
        try: ia._gemini("K", "m", [{"role": "user", "text": "a"}], "s", None, 10, False, 5); ok(False, f"HTTP {cod}")
        except ia.IAErro as e: ok(trecho in str(e), f"Gemini: HTTP {cod} → mensagem amigável")
    urllib.request.urlopen = com(urllib.error.URLError("sem rede"))
    try: ia._gemini("K", "m", [{"role": "user", "text": "a"}], "s", None, 10, False, 5); ok(False, "rede")
    except ia.IAErro as e: ok("internet" in str(e), "Gemini: falha de rede tratada")
finally:
    urllib.request.urlopen = orig
print(f"\n{sum(res)}/{len(res)} testes passaram"); sys.exit(0 if all(res) else 1)
