"""Converte os arquivos salvos pelas ferramentas db_list / db_get (as_file) na
estrutura de pastas que o backup_gabinete.py lê.

Uso:
    python3 scripts/converter_dados_painel.py <pasta_com_dados> <coleção>=<arquivo.txt> [...]

Cada linha do arquivo traz um aviso seguido de um objeto JSON com id, data,
version e updatedAt. Grava <pasta>/<coleção>/<id>.json. Para a equipe, use
gab_config=<arquivo do db_get gab_config/equipe>. Repita a coleção se houver
mais de uma página.
"""
import json
import os
import sys


def ler(arquivo):
    docs = []
    with open(arquivo, encoding="utf-8") as fh:
        for num, linha in enumerate(fh, 1):
            if not linha.strip():
                continue
            ini = linha.find('{"')
            if ini < 0:
                continue
            doc, _ = json.JSONDecoder().raw_decode(linha[ini:])
            if not isinstance(doc.get("data"), dict):
                raise SystemExit(f"{arquivo}, linha {num}: documento sem dados")
            docs.append(doc)
    return docs


def main():
    if len(sys.argv) < 3:
        raise SystemExit(__doc__)
    pasta = sys.argv[1]
    total = {}
    for par in sys.argv[2:]:
        colecao, arquivo = par.split("=", 1)
        os.makedirs(os.path.join(pasta, colecao), exist_ok=True)
        for doc in ler(arquivo):
            nome = str(doc.get("id") or "equipe").split("/")[-1]
            with open(os.path.join(pasta, colecao, nome + ".json"), "w", encoding="utf-8") as fh:
                json.dump(doc["data"], fh, ensure_ascii=False)
            total[colecao] = total.get(colecao, 0) + 1
    print("; ".join(f"{c}: {n}" for c, n in total.items()))


if __name__ == "__main__":
    main()
