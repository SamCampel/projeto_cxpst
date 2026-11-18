# Controle de Caixas Postais — versão Vercel

Flask + Postgres, com login. Alimentado pela planilha semanal do CNPJá (XLSX/CSV). A interface está em `ui/index.html`.

## Publicar (resumo)
1. **Banco:** Neon ou Supabase (Postgres gratuito). No **Supabase**: Project → *Connect* → *Transaction pooler* (porta 6543, funciona em IPv4) e use essa string em `DATABASE_URL`; troque `[YOUR-PASSWORD]` pela senha (se tiver caracteres especiais, codifique-os, ex.: `@` vira `%40`). O sistema liga o RLS em todas as tabelas sozinho, para que a API pública do Supabase não exponha os dados.
2. **Código:** envie esta pasta para um repositório no GitHub (o `.gitignore` já protege `.env`) e importe-o na Vercel (*Add New → Project*). Ou, com a CLI: `npm i -g vercel` e `vercel --prod` dentro da pasta.
3. **Variáveis de ambiente** (Vercel → Project → Settings → Environment Variables), conforme `.env.example`:
   - `DATABASE_URL` — string do Postgres
   - `SECRET_KEY` — texto longo aleatório (`python -c "import secrets;print(secrets.token_hex(32))"`)
   - `ADMIN_USER` e `ADMIN_PASSWORD` — seu acesso (use senha forte)
   - `GEMINI_API_KEY` — opcional (IA; chave gratuita no [Google AI Studio](https://aistudio.google.com))
4. Faça o deploy e abra o endereço do projeto. As tabelas são criadas sozinhas no primeiro acesso.
5. Para trocar a senha: altere `ADMIN_PASSWORD` e faça um novo deploy.

## Trazer os dados do sistema local (opcional, uma vez)
No seu computador, dentro desta pasta, com Python instalado:
```
pip install -r requirements.txt
set DATABASE_URL=postgresql://...        (Windows; no Mac/Linux use export)
python migrar_sqlite_para_postgres.py caminho\para\dados\caixas.db
```
O SQLite é só lido. Se o Postgres já tiver empresas, o script recusa (nada é apagado sem `--forcar`).

## Diferenças em relação à versão local
- **Login obrigatório**; 5 senhas erradas bloqueiam o IP por 15 minutos.
- **Backups ficam no banco** (tabela `backups`, últimos 40, um automático por dia de uso e um antes de cada importação). Em *Exportar e backup* é possível criar, baixar (`.json.gz`), enviar e restaurar. O backup não inclui usuários nem a chave de IA. Neon/Supabase também têm recuperação própria; confira o prazo no seu plano.
- **Upload de planilha até 4 MB** (limite da Vercel). Se passar, envie em CSV ou remova colunas.
- **Chave da IA** só por variável de ambiente (`GEMINI_API_KEY`).
- **Logs de erro** ficam no painel *Logs* do projeto na Vercel (não há arquivo `sistema.log`).
- Horários em America/Sao_Paulo (`CAIXAS_TZ` altera).

## Inteligência artificial (opcional, Gemini)
Sem `GEMINI_API_KEY` o sistema é completo; a IA só entra quando as regras locais não resolvem.
- **Interpretador de endereços** (Sugestões de caixa): formatos como `Sl 146 Cx 008` ou `Sala 144 Conjunto 02 Caixa 005` são lidos por **regra local**. Só os casos difíceis vão ao Gemini, e só o **texto do complemento** é enviado (sem nome nem CNPJ). Cada sugestão traz sala, caixa, confiança e motivo, passa por uma trava anti-invenção (o número precisa estar no texto) e **só grava após sua aprovação**.
- **Assistente**: as perguntas comuns (caixas disponíveis por sala, sem caixa, duplicadas, ocupadas, empresas na sala, liberadas recentemente, revisão) são respondidas **por SQL/Python, sem IA**. As demais vão ao Gemini com razão social e CNPJ trocados por códigos, restaurados só na resposta. É somente leitura.
- **Economia**: limite por minuto (`IA_MAX_POR_MINUTO`, padrão 8) e por 24 h (`IA_MAX_POR_DIA`, 150), caracteres por chamada (`IA_MAX_CHARS`, 8000), complementos por clique (`IA_MAX_LOTE`, 20), respostas curtas, cache de respostas repetidas e nunca chama a IA automaticamente na importação.
- **Provedor trocável**: `ia.py` isola o provedor (`IA_PROVIDER`, hoje só `gemini`). Modelo padrão `gemini-2.5-flash-lite`, alterável em Configurações → IA (aceita outro ID de modelo).
- **Privacidade**: no plano gratuito o Google pode usar o conteúdo enviado para melhorar produtos; por isso o envio é mínimo.

## Regras do sistema (inalteradas)
Chave da empresa = CNPJ. A caixa vem do *Complemento* (`Sala 144 CXPST 05`); a numeração é por sala. Campos corrigidos à mão e caixas atribuídas manualmente não são sobrescritos pela planilha; campo vazio nunca apaga dado. Caixas podem ser *reservadas* ou *bloqueadas (não utilizar)*. Todo ato de atribuir, alterar, liberar, reservar ou bloquear vai para o Histórico.

## Desenvolvimento local
`pip install -r requirements.txt`, defina as variáveis do `.env.example` e rode `python app.py` (http://127.0.0.1:5000). Testes (precisam de um Postgres local; veja o topo de cada arquivo): `tests/teste_vercel.py` (sistema, login, backup), `tests/teste_ia.py` (IA simulada, limites, cache, anonimização), `tests/teste_migracao.py` e `tests/teste_ui.py` (navegador, requer Playwright e Chrome).
