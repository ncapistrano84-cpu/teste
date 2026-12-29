"""Confere na API pública do CNJ (DataJud) quais sentenças do painel já foram
assinadas e quais processos já foram arquivados. NÃO grava nada no painel: gera
um relatório (relatorio.md) e, se houver baixa a dar, os arquivos para o
db_write_files (chamadas.json: uma lista de "files" por chamada).

Uso:
    python3 scripts/verificar_cnj.py <saida> --sent <arq.txt> [...] --mov <arq.txt> [...]

Os arquivos são os salvos por db_list (as_file) das coleções gab_sentencas e
gab_mov, completas. Regras:
- Sentença: movimento de julgamento (código E nome conhecidos) na data do
  cadastro no painel ou depois, e do mesmo tipo cadastrado (mérito, extinção
  ou embargos). Tipo diferente vai para "conferir".
- Extinção – arquivamento: arquivamento definitivo ou baixa definitiva.
- Arquivar sem baixa: também aceita arquivamento provisório.
- Reativação ou andamento posterior ao arquivamento, valor a expedir pendente
  ou movimento parecido mas não reconhecido: vai para "conferir", sem baixa.
"""
import argparse
import datetime as dt
import html
import json
import os
import re
import sys
import time
import unicodedata
import urllib.request
from concurrent.futures import ThreadPoolExecutor

WIKI = "https://datajud-wiki.cnj.jus.br/api-publica/acesso/"
API = "https://api-publica.datajud.cnj.jus.br/api_publica_tjrj/_search"
AUTOR = "Automático (base do CNJ)"
SP = dt.timezone(dt.timedelta(hours=-3))
LOTE = 40

EMB = ({198, 200, 871, 15162, 15163, 15164}, re.compile(r"acolhimento.*embargos de declaracao"))
# encerram a fase tanto como mérito quanto como extinção
AMBOS = ({455, 466, 471, 14099}, re.compile(
    r"homologacao de transacao|homologacao de acordo|decadencia|prescricao|renuncia ao direito"))
MERITO = ({219, 220, 221, 11402, 11403, 11404, 11405, 11406, 11407, 11408, 11409}, re.compile(
    r"^(im)?procedencia"))
EXTINCAO = ({196, 454, 456, 457, 458, 459, 460, 461, 462, 463, 464, 465}, re.compile(
    r"extincao da execucao|indeferimento da peticao inicial|abandono da causa|negligencia das partes|"
    r"pressupostos processuais|litispendencia|condicoes da acao|convencao de arbitragem|^desistencia$|"
    r"acao intransmissivel|confusao entre autor"))
ACEITOS = {"merito": (MERITO, AMBOS), "extincao": (EXTINCAO, AMBOS), "embargos": (EMB,)}
ARQ_DEF = {22: r"baixa definitiva", 246: r"definitivo"}
ARQ_PROV = {245: r"provisorio"}
REATIVA = {849, 893}
ANDAMENTO = {26, 36, 51, 85, 11010, 12164}


def norm(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower().strip()


def ler(arquivos):
    docs = {}
    for a in arquivos:
        with open(a, encoding="utf-8") as fh:
            for linha in fh:
                i = linha.find('{"')
                if i >= 0:
                    d, _ = json.JSONDecoder().raw_decode(linha[i:])
                    if "id" in d and isinstance(d.get("data"), dict):
                        docs[d["id"]] = d
    return list(docs.values())


def dia_sp(iso):
    """Dia (AAAA-MM-DD) no fuso de São Paulo a partir da data gravada no painel."""
    if not iso:
        return ""
    if len(iso) == 10:
        return iso
    return dt.datetime.fromisoformat(iso.replace("Z", "+00:00")).astimezone(SP).date().isoformat()


def dia_mov(v):
    v = str(v or "")
    return v[:10] if "-" in v else (f"{v[:4]}-{v[4:6]}-{v[6:8]}" if len(v) >= 8 else "")


def br(d):
    return dt.date.fromisoformat(d).strftime("%d/%m/%Y") if d else "—"


def chave():
    with urllib.request.urlopen(WIKI, timeout=40) as r:
        t = html.unescape(re.sub(r"<[^>]+>", " ", r.read().decode("utf-8", "ignore")))
    m = re.search(r"APIKey\s+([A-Za-z0-9+/=_-]{30,})", t)
    if not m:
        raise SystemExit("Não encontrei a chave pública na página do CNJ.")
    return m.group(1)


def busca(key, corpo, tentativas=3):
    for t in range(tentativas):
        try:
            req = urllib.request.Request(API, data=json.dumps(corpo).encode(), headers={
                "Authorization": "APIKey " + key, "Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=90) as r:
                j = json.load(r)
            if not j.get("timed_out"):
                return j["hits"]["hits"]
        except Exception as e:  # rede instável: tenta de novo, com pausa
            print("  tentativa", t + 1, "falhou:", type(e).__name__, getattr(e, "code", ""), flush=True)
        time.sleep(5 * (t + 1))
    return None


def consultar(key, numeros, desde):
    lotes = [numeros[i:i + LOTE] for i in range(0, len(numeros), LOTE)]
    campos = ["numeroProcesso", "grau", "dataHoraUltimaAtualizacao", "movimentos.codigo",
              "movimentos.nome", "movimentos.dataHora"]

    def um(lote):
        return busca(key, {"size": 1000, "_source": campos, "query": {"bool": {"filter": [
            {"terms": {"numeroProcesso": lote}},
            {"range": {"dataHoraUltimaAtualizacao": {"gte": desde}}}]}}})

    achados, falhos = {}, []
    with ThreadPoolExecutor(2) as ex:
        for lote, hits in zip(lotes, ex.map(um, lotes)):
            if hits is None:
                falhos += lote
                continue
            for x in hits:
                s = x["_source"]
                if s.get("grau") == "G2":
                    continue
                ms = achados.setdefault(s["numeroProcesso"], [])
                ms += [(dia_mov(m.get("dataHora")), int(m.get("codigo") or 0), m.get("nome") or "")
                       for m in s.get("movimentos") or []]
    return {n: sorted(set(ms)) for n, ms in achados.items()}, falhos


def achar_sentenca(movs, tipo, base):
    """(segura, duvidosa): primeiro julgamento na data base ou depois."""
    segura = duvida = None
    for d, c, nome in movs:
        if d < base:
            continue
        n = norm(nome)
        if any(c in cods and rx.search(n) for cods, rx in ACEITOS.get(tipo, ())):
            segura = segura or (d, c, nome)
        elif any(rx.search(n) for _, rx in (EMB, AMBOS, MERITO, EXTINCAO)):
            duvida = duvida or (d, c, nome)
    return segura, duvida


def achar_arquivo(movs, categoria, base):
    todos = {**ARQ_DEF, **ARQ_PROV}
    aceitos = todos if categoria == "arqsembaixa" else ARQ_DEF
    seg = duv = None
    for d, c, nome in movs:
        if d >= base and c in todos:
            ok = c in aceitos and re.search(aceitos[c], norm(nome))
            seg, duv = ((d, c, nome), None) if ok else (seg, (d, c, nome))
    if seg and any((c in REATIVA and d >= seg[0]) or (c in ANDAMENTO and d > seg[0]) for d, c, _ in movs):
        return None, seg
    return seg, duv


def analisar(sent, mov, base_cnj, agora):
    hoje = agora.astimezone(SP).date().isoformat()
    iso = agora.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")
    dig = lambda n: re.sub(r"\D", "", n or "")
    com_mov = {m["data"].get("origemSentenca") for m in mov} | {m["id"][2:] for m in mov if m["id"].startswith("MS")}
    ext_ativa = {dig(m["data"]["n"]) for m in mov if m["data"].get("status") == "ativo" and m["data"].get("categoria") == "extincao"}
    grupos, baixas, conferir = [], [], []
    for s in sent:
        x = s["data"]
        if x.get("status") == "assinada":
            continue
        num = dig(x["n"])
        seg, duv = achar_sentenca(base_cnj.get(num, []), x.get("tipo"), dia_sp(x["cadastradoEm"]))
        rot = f"{x['n']} ({x.get('sistema')}, {x.get('tipo')})"
        if not seg:
            if duv:
                conferir.append(f"{rot}: movimento \"{duv[2]}\" em {br(duv[0])} – conferir se é a sentença cadastrada")
            continue
        d, c, nome = seg
        ops = [{"op": "update", "path": "gab_sentencas/" + s["id"], "ifVersion": s["version"], "data": {
            "status": "assinada", "statusPor": AUTOR, "statusEm": d + "T15:00:00.000Z",
            "baixaFonte": f"CNJ: {nome} ({c}) em {br(d)}; baixa em {br(hoje)}"}}]
        extra = ""
        if x.get("tipo") == "extincao" and s["id"] not in com_mov and num not in ext_ativa:
            val = [v for v in x.get("expedir") or []]
            nomes = {"mandado": "Mandado de pagamento", "rpv": "RPV", "precatorio": "Precatório"}
            obs = f"Sentença de extinção assinada pelo juiz em {br(d)} (conforme a base do CNJ)."
            if val:
                obs += " Valor a expedir: " + ", ".join(nomes.get(v, v) for v in val) + "."
            ops.append({"op": "set", "path": "gab_mov/MS" + s["id"], "data": {
                "n": x["n"], "info": "", "sistema": x.get("sistema", ""), "categoria": "extincao",
                "conclusao": x.get("conclusao", ""), "expedir": val, "expedidos": [],
                "motivo": x.get("obs") or "Sentença de extinção", "ultimo": d, "prazo": 10,
                "averiguacao": (dt.date.fromisoformat(hoje) + dt.timedelta(days=10)).isoformat(),
                "situacao": "Expedir valores antes de arquivar" if val else "Aguardando arquivar",
                "obs": obs, "responsavel": "", "cadastradoPor": "Automático (sentença assinada)",
                "cadastradoEm": iso, "status": "ativo", "concluidoEm": "", "concluidoPor": "",
                "origemSentenca": s["id"]}})
            ext_ativa.add(num)
            extra = " → foi para Extinção – arquivamento" + (" (há valor a expedir)" if val else "")
        grupos.append(ops)
        baixas.append(f"{rot}: \"{nome}\" em {br(d)}{extra}")
    arquivados = []
    for m in mov:
        x = m["data"]
        if x.get("status") != "ativo" or x.get("categoria") not in ("extincao", "arqsembaixa"):
            continue
        base = min(v for v in (dia_sp(x["cadastradoEm"]), x.get("ultimo") or "9999") if v)
        seg, duv = achar_arquivo(base_cnj.get(dig(x["n"]), []), x["categoria"], base)
        rot = f"{x['n']} ({x.get('sistema')}, {'Extinção – arquivamento' if x['categoria'] == 'extincao' else 'Arquivar sem baixa'})"
        falta = set(x.get("expedir") or []) - set(x.get("expedidos") or [])
        if seg and falta:
            conferir.append(f"{rot}: arquivado em {br(seg[0])}, mas há valor a expedir pendente no painel")
        elif seg:
            grupos.append([{"op": "update", "path": "gab_mov/" + m["id"], "ifVersion": m["version"], "data": {
                "status": "concluido", "concluidoEm": iso, "concluidoPor": AUTOR,
                "baixaFonte": f"CNJ: {seg[2]} ({seg[1]}) em {br(seg[0])}"}}])
            arquivados.append(f"{rot}: arquivado em {br(seg[0])}")
        elif duv:
            conferir.append(f"{rot}: \"{duv[2]}\" em {br(duv[0])}, com andamento posterior ou tipo diferente do esperado")
    chamadas, atual = [], []
    for g in grupos:  # sentença e movimentação dela sempre na mesma chamada
        if len(atual) + len(g) > 50:
            chamadas.append(atual)
            atual = []
        atual += g
    return chamadas + ([atual] if atual else []), baixas, arquivados, conferir


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("saida")
    ap.add_argument("--sent", nargs="+", required=True)
    ap.add_argument("--mov", nargs="+", required=True)
    a = ap.parse_args()
    sent, mov = ler(a.sent), ler(a.mov)
    pend = [s for s in sent if s["data"].get("status") != "assinada"]
    arq = [m for m in mov if m["data"].get("status") == "ativo" and m["data"].get("categoria") in ("extincao", "arqsembaixa")]
    if not pend and not arq:
        print("Nada pendente para conferir.")
        return
    alvo = pend + arq
    numeros = sorted({re.sub(r"\D", "", d["data"]["n"]) for d in alvo})
    desde = min(dia_sp(d["data"]["cadastradoEm"]) for d in alvo)
    ultimos = [m["data"]["ultimo"] for m in arq if m["data"].get("ultimo")]
    desde = min([desde] + ultimos)
    key = chave()
    topo = busca(key, {"size": 1, "sort": [{"dataHoraUltimaAtualizacao": "desc"}], "_source": ["dataHoraUltimaAtualizacao"]})
    ate = dia_mov(topo[0]["_source"]["dataHoraUltimaAtualizacao"]) if topo else ""
    base_cnj, falhos = consultar(key, numeros, desde)
    chamadas, baixas, arquivados, conferir = analisar(sent, mov, base_cnj, dt.datetime.now(dt.timezone.utc))
    ult = max((ms[-1][0] for ms in base_cnj.values() if ms), default="")
    pasta = os.path.abspath(os.path.join(a.saida, "arquivos"))
    os.makedirs(pasta, exist_ok=True)
    listas, k = [], 0
    for ops in chamadas:
        files = []
        for o in ops:
            k += 1
            f = os.path.join(pasta, f"{k:03d}.json")
            with open(f, "w", encoding="utf-8") as fh:
                json.dump(o["data"], fh, ensure_ascii=False)
            files.append({"op": o["op"], "path": o["path"], "file_path": f, **({"ifVersion": o["ifVersion"]} if "ifVersion" in o else {})})
        listas.append(files)
    with open(os.path.join(a.saida, "chamadas.json"), "w", encoding="utf-8") as fh:
        json.dump(listas, fh, ensure_ascii=False, indent=1)
    lin = [f"Conferidos: {len(pend)} sentenças aguardando e {len(arq)} processos em arquivamento.",
           f"Última carga do TJRJ na base do CNJ: {br(ate)}. Processos do painel com atualização desde {br(desde)}: {len(base_cnj)}"
           + (f" (movimento mais recente em {br(ult)})." if ult else "."),
           f"Sentenças a baixar: {len(baixas)}. Arquivados a concluir: {len(arquivados)}. Para conferir: {len(conferir)}."]
    if falhos:
        lin.append(f"ATENÇÃO: {len(falhos)} número(s) não puderam ser consultados (falha na API).")
    for tit, itens in (("Sentenças assinadas", baixas), ("Processos arquivados", arquivados), ("Conferir manualmente (sem baixa)", conferir)):
        if itens:
            lin += ["", "## " + tit] + ["- " + i for i in itens]
    with open(os.path.join(a.saida, "relatorio.md"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lin) + "\n")
    print("\n".join(lin))
    if falhos and len(falhos) == len(numeros):
        sys.exit(2)


if __name__ == "__main__":
    main()
