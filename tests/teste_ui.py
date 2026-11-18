import os, sys, subprocess, time, io, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
env = dict(os.environ, DATABASE_URL="postgresql://pgt@/caixas?host=/tmp&port=5544", SECRET_KEY="t", ADMIN_USER="admin", ADMIN_PASSWORD="Senha#Forte1", PYTHONPATH=".")
for q in ("DROP DATABASE IF EXISTS caixas", "CREATE DATABASE caixas"):
    subprocess.run(["psql", "-h", "/tmp", "-p", "5544", "-U", "pgt", "-d", "postgres", "-qc", q], check=True)
srv = subprocess.Popen([sys.executable, "-c", "import app;app.app.run(port=5055)"], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
time.sleep(3)
def cnpj(n):
    d = [int(c) for c in f"{10000000+n}0001"]
    dv = lambda a, w: (0 if sum(x*y for x, y in zip(a, w)) % 11 < 2 else 11 - sum(x*y for x, y in zip(a, w)) % 11)
    w1 = [5,4,3,2,9,8,7,6,5,4,3,2]; d.append(dv(d, w1)); d.append(dv(d, [6]+w1)); return "".join(map(str, d))
csv = "CNPJ;Razão Social;Situação Cadastral;Logradouro;Número;Complemento;Cidade;UF;CEP\n" + "".join(
    f"{cnpj(i)};Empresa {chr(64+i)} Ltda;{'Ativa' if i%5 else 'Baixada'};Av. da Liberdade;91;Sala 14{i%3+4} CXPST {i%7+1:02d};São Paulo;SP;01503-000\n" for i in range(1, 16))
from playwright.sync_api import sync_playwright
erros, res = [], []
def ok(c, m): print(("PASS " if c else "FAIL ") + m); res.append(bool(c))
try:
    with sync_playwright() as p:
        b = p.chromium.launch(executable_path="/usr/bin/google-chrome", args=["--no-sandbox"])
        pg = b.new_page(viewport={"width": 1360, "height": 760})
        pg.on("pageerror", lambda e: erros.append(str(e))); pg.on("console", lambda m: m.type == "error" and "401" not in m.text and erros.append(m.text))
        pg.goto("http://127.0.0.1:5055/"); ok("/login" in pg.url, "sem login abre a tela de login")
        pg.fill("#u", "admin"); pg.fill("#s", "errada"); pg.click("button"); pg.wait_for_timeout(600)
        ok("incorretos" in pg.inner_text("#e"), "login inválido mostra erro")
        pg.fill("#s", "Senha#Forte1"); pg.click("button"); pg.wait_for_selector("#nav a", timeout=8000); ok(True, "login correto abre o sistema")
        r = pg.request.post("http://127.0.0.1:5055/api/importar", multipart={"arquivo": {"name": "p.csv", "mimeType": "text/csv", "buffer": csv.encode("utf-8-sig")}})
        iid = r.json()["id"]; pg.request.post(f"http://127.0.0.1:5055/api/importacoes/{iid}/confirmar", data=json.dumps({}), headers={"content-type": "application/json"})
        for v, esperado in [("painel", "Painel de controle"), ("empresas", "Empresas"), ("caixas", "Caixas"), ("pendencias", "Pend"), ("importar", "Importar"), ("estoque", "Estoque"), ("historico", "Hist"), ("exportar", "backup"), ("config", "Configurações"), ("ia", "Assistente")]:
            pg.goto(f"http://127.0.0.1:5055/#{v}"); pg.wait_for_timeout(900)
            ok(esperado.lower() in pg.inner_text("#main").lower() and "Erro:" not in pg.inner_text("#main"), f"tela '{v}' carrega sem erro")
        pg.goto("http://127.0.0.1:5055/#caixas"); pg.wait_for_selector("#tbl table"); pg.wait_for_timeout(500)
        antes = pg.inner_text("#tbl tbody tr:first-child td:nth-child(3)")
        pg.click("#tbl th:nth-child(3)"); pg.click("#tbl th:nth-child(3)"); pg.wait_for_timeout(200)
        depois = pg.inner_text("#tbl tbody tr:first-child td:nth-child(3)")
        ok(pg.inner_text("#tbl th:nth-child(3)").endswith("▼"), "clicar no cabeçalho ordena (indicador ▼)")
        ok(any(f.text_content().startswith("Reserv") for f in pg.query_selector_all("#chips .chip")) and any(f.text_content().startswith("Bloq") for f in pg.query_selector_all("#chips .chip")), "filtros Reservadas/Bloqueadas aparecem")
        pg.goto("http://127.0.0.1:5055/#ia"); pg.wait_for_selector("#pg"); pg.fill("#pg", "Quais empresas estão sem caixa postal?"); pg.click("#env"); pg.wait_for_selector(".msg.a table, .msg.a p, .msg.a", timeout=8000); pg.wait_for_timeout(800)
        txt = pg.inner_text("#chat"); ok("sem IA" in txt and "sem caixa" in txt.lower(), "assistente responde localmente e indica 'sem IA'")
        pg.screenshot(path="/tmp/ui_assistente.png")
        pg.goto("http://127.0.0.1:5055/#ia?aba=config"); pg.wait_for_timeout(800); ok("Gemini" in pg.inner_text("#main") and "Anthropic" not in pg.inner_text("#main"), "configuração de IA mostra Gemini")
        pg.goto("http://127.0.0.1:5055/#ia?aba=sugestoes"); pg.wait_for_selector("#an"); pg.click("#an"); pg.wait_for_timeout(1500); ok("Erro" not in pg.inner_text("#main")[:80], "analisar complementos sem IA não quebra")
        pg.goto("http://127.0.0.1:5055/#config"); pg.wait_for_timeout(800); pg.screenshot(path="/tmp/ui_config.png")
        pg.click("#sair"); pg.wait_for_timeout(1200); ok("/login" in pg.url, "Sair volta ao login")
        pg.set_viewport_size({"width": 390, "height": 800}); pg.goto("http://127.0.0.1:5055/login"); ok(pg.is_visible("#f"), "login utilizável em tela estreita")
        b.close()
finally:
    srv.terminate()
ok(not erros, "nenhum erro de JavaScript/console: " + "; ".join(erros)[:300])
print(f"\n{sum(res)}/{len(res)} testes passaram"); sys.exit(0 if all(res) else 1)
