# -*- coding: utf-8 -*-
"""
Camada de provedores de IA. O resto do sistema só chama `gerar(...)`; trocar de provedor = registrar outro
adaptador em PROVEDORES e definir IA_PROVIDER. Hoje: Google Gemini (tem cota gratuita).

Formato neutro de mensagens:
  {"role": "user", "text": "..."}
  {"role": "assistant", "text": "...", "calls": [{"name","args"}], "raw": <opaco do provedor>}
  {"role": "tool", "results": [{"name": "...", "data": {...}}]}
Retorno de gerar(): {"text": str, "calls": [{"name","args"}], "raw": <opaco>}
"""
import json
import os
import re
import urllib.error
import urllib.request


class IAErro(Exception):
    pass


MODELOS_SUGERIDOS = ["gemini-2.5-flash-lite", "gemini-2.5-flash"]
MODELO_PADRAO = "gemini-2.5-flash-lite"
RE_MODELO = re.compile(r"^[A-Za-z0-9._-]{3,60}$")


def provedor_ativo():
    return (os.environ.get("IA_PROVIDER") or "gemini").lower()


def chave():
    return os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or ""


def modelo_padrao():
    return os.environ.get("GEMINI_MODEL") or MODELO_PADRAO


# ---------------------------------------------------------------- Gemini
def _traduz_msgs(msgs):
    out = []
    for m in msgs:
        if m["role"] == "user":
            out.append({"role": "user", "parts": [{"text": m["text"]}]})
        elif m["role"] == "assistant":
            parts = m.get("raw") or ([{"text": m["text"]}] if m.get("text") else [])
            if not parts:
                parts = [{"text": "…"}]
            out.append({"role": "model", "parts": parts})
        elif m["role"] == "tool":
            out.append({"role": "user", "parts": [
                {"functionResponse": {"name": r["name"], "response": {"resultado": r["data"]}}} for r in m["results"]]})
    return out


def _traduz_ferramentas(tools):
    decl = []
    for t in tools or []:
        d = {"name": t["name"], "description": t["description"]}
        props = (t.get("input_schema") or {}).get("properties")
        if props:
            d["parameters"] = t["input_schema"]
        decl.append(d)
    return [{"functionDeclarations": decl}] if decl else None


def _gemini(api_key, modelo, msgs, system, tools, max_tokens, json_mode, timeout):
    cfg = {"maxOutputTokens": max_tokens, "temperature": 0.2}
    if json_mode:
        cfg["responseMimeType"] = "application/json"
    if modelo.startswith("gemini-2.5"):
        cfg["thinkingConfig"] = {"thinkingBudget": 0}      # sem "pensamento" interno: menos tokens e mais rápido
    corpo = {"systemInstruction": {"parts": [{"text": system}]}, "contents": _traduz_msgs(msgs), "generationConfig": cfg}
    ft = _traduz_ferramentas(tools)
    if ft:
        corpo["tools"] = ft
    req = urllib.request.Request(
        f"https://generativelanguage.googleapis.com/v1beta/models/{modelo}:generateContent",
        data=json.dumps(corpo).encode("utf-8"), method="POST",
        headers={"content-type": "application/json", "x-goog-api-key": api_key})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            j = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            msg = json.loads(e.read().decode("utf-8")).get("error", {}).get("message", "")
        except Exception:
            msg = ""
        if e.code == 429:
            raise IAErro("A cota gratuita do Gemini acabou por agora (limite por minuto ou por dia). Tente novamente mais tarde.")
        if e.code in (401, 403) or (e.code == 400 and "api key" in msg.lower()):
            raise IAErro("Chave do Gemini inválida ou sem permissão. Confira GEMINI_API_KEY nas variáveis de ambiente.")
        if e.code == 404:
            raise IAErro(f"Modelo indisponível para esta chave ({modelo}). Escolha outro em Configurações.")
        if e.code >= 500:
            raise IAErro("O serviço do Gemini está indisponível no momento. Tente novamente em alguns minutos.")
        raise IAErro(f"O Gemini recusou a requisição ({e.code}). {msg[:160]}".strip())
    except (urllib.error.URLError, TimeoutError, OSError):
        raise IAErro("Não foi possível conectar ao Gemini (internet ou tempo esgotado). O sistema segue funcionando sem a IA.")
    cands = j.get("candidates") or []
    if not cands:
        bloqueio = (j.get("promptFeedback") or {}).get("blockReason")
        raise IAErro("O Gemini não devolveu resposta" + (f" (bloqueada: {bloqueio})." if bloqueio else "."))
    parts = (cands[0].get("content") or {}).get("parts") or []
    texto = "".join(p.get("text", "") for p in parts if "text" in p and not p.get("thought"))
    calls = [{"name": p["functionCall"]["name"], "args": p["functionCall"].get("args") or {}} for p in parts if "functionCall" in p]
    return {"text": texto, "calls": calls, "raw": parts}


PROVEDORES = {"gemini": _gemini}


def gerar(msgs, system, tools=None, max_tokens=600, json_mode=False, modelo=None, timeout=15):
    k = chave()
    if not k:
        raise IAErro("A IA não está configurada. Defina GEMINI_API_KEY nas variáveis de ambiente (opcional: o sistema funciona sem ela).")
    fn = PROVEDORES.get(provedor_ativo())
    if not fn:
        raise IAErro(f"Provedor de IA desconhecido: {provedor_ativo()}")
    return fn(k, modelo or modelo_padrao(), msgs, system, tools, max_tokens, json_mode, timeout)
