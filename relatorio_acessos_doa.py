#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOA – Relatório de acessos aos documentos (roda no a-Shell do iPad ou no computador)
------------------------------------------------------------------------------------
Lê, no OneDrive, quantas vezes cada documento da pasta do DOA foi aberto e por
quantas pessoas (total e últimos 7 dias). Não coleta nenhum dado novo das famílias:
usa só a contagem que o próprio OneDrive do CPII já faz. O OneDrive não informa
QUEM abriu, só quantas vezes e quantas pessoas diferentes.

Marca como ALERTA o documento INDIVIDUAL aberto por muitas pessoas diferentes,
sinal de que o link pode ter sido repassado. É um sinal para conferir, não uma prova:
as contagens incluem os professores e você mesmo.

Precisa ficar na mesma pasta do gerar_links_doa.py (usa o login dele).
    python3 relatorio_acessos_doa.py
    python3 relatorio_acessos_doa.py "LINK_DA_PASTA"     (se a pasta não estiver em Meus arquivos)

Resultado: DOA_RELATORIO_VISUALIZACOES.csv (abre no Excel), também guardado na
pasta _SISTEMA do OneDrive, sem link público.
"""
import csv, io, re, sys, time, unicodedata
from datetime import datetime

from gerar_links_doa import entrar, graph, pasta_raiz, filhos, enviar_arquivo

# ======================= AJUSTE AQUI SE PRECISAR =======================
LIMITE_PESSOAS = 6       # documento individual aberto por mais pessoas que isso = ALERTA
SAIDA = "DOA_RELATORIO_VISUALIZACOES.csv"
EXTENSOES = (".pdf", ".docx", ".mp4", ".m4v", ".mov", ".webm")
# =======================================================================

DEPTS = {"DEI", "DAV", "DEF", "DEM", "DIED", "NAPNE", "CAPA"}
GENERICO = {"DOA", "II", "I", "AVALIACAO", "RELATORIO", "DOCUMENTO", "OFICIAL", "FINAL", "TURMA", "T",
            "GRUPAMENTO", "GRUPO", "G", "III", "IV", "V", "COLETIVO", "COLETIVA", "INDIVIDUAL", "LIBRAS",
            "VIDEO", "PARTE", "ACESSIBILIDADE", "VERSAO", "REV", "CORRIGIDO", "CORRIGIDA", "MANHA", "TARDE",
            "COPIA", "COPY", "MASTER", "DE", "DA", "DO", "DOS", "DAS", "E", "D"}


def _tokens(nome):
    s = "".join(c for c in unicodedata.normalize("NFD", nome) if unicodedata.category(c) != "Mn").upper()
    return [t for t in re.split(r"[^A-Z0-9]+", s.rsplit(".", 1)[0]) if t]


def tipo_do_arquivo(caminho):
    """individual = tem um nome além de turma/departamento (mesma ideia do gerador)."""
    nome = caminho.split("/")[-1]
    if "CAPA_MASTER" in nome.upper():
        return "coletivo"
    resto = [t for t in _tokens(nome) if t not in DEPTS and t not in GENERICO and not t.isdigit()]
    return "individual" if resto else "coletivo"


def estatistica(drive, item_id, periodo):
    try:
        a = graph(f"/drives/{drive}/items/{item_id}/analytics/{periodo}").get("access", {})
        return a.get("actionCount", 0) or 0, a.get("actorCount", 0) or 0
    except RuntimeError:
        return None, None


def main():
    entrar()
    raiz = pasta_raiz()
    drive, nome_raiz = raiz["parentReference"]["driveId"], raiz["name"]
    print(f"Pasta encontrada: {nome_raiz}\nLendo as contagens do OneDrive (pode levar alguns minutos)…\n")
    linhas, pilha, n = [], [(raiz["id"], "")], 0
    while pilha:
        pid, caminho = pilha.pop()
        for it in filhos(drive, pid):
            c = (caminho + "/" + it["name"]).lstrip("/")
            if "folder" in it:
                if it["name"].upper() != "_SISTEMA":
                    pilha.append((it["id"], c))
                continue
            if it["name"].startswith("~$") or not it["name"].lower().endswith(EXTENSOES):
                continue
            ab_t, pe_t = estatistica(drive, it["id"], "allTime")
            ab_7, pe_7 = estatistica(drive, it["id"], "lastSevenDays")
            tipo = tipo_do_arquivo(c)
            alerta = "ALERTA" if (tipo == "individual" and (pe_t or 0) > LIMITE_PESSOAS) else ""
            partes = c.split("/")
            linhas.append([partes[0] if len(partes) > 1 else "", partes[1] if len(partes) > 2 else "", c, tipo,
                           "" if ab_t is None else ab_t, "" if pe_t is None else pe_t,
                           "" if ab_7 is None else ab_7, "" if pe_7 is None else pe_7, alerta])
            n += 1
            if n % 25 == 0:
                print(f"   {n} arquivos lidos…")
    linhas.sort(key=lambda l: (l[8] != "ALERTA", l[2]))
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";")
    w.writerow([f"Relatório de visualizações – {nome_raiz} – gerado em {datetime.now():%d/%m/%Y %H:%M}"])
    w.writerow([f"ALERTA = documento individual aberto por mais de {LIMITE_PESSOAS} pessoas diferentes. As contagens incluem professores e o responsável pelo portal; o OneDrive não informa quem abriu."])
    w.writerow(["TURMA", "PASTA", "CAMINHO", "TIPO", "ABERTURAS (TOTAL)", "PESSOAS (TOTAL)", "ABERTURAS (7 DIAS)", "PESSOAS (7 DIAS)", "ALERTA"])
    w.writerows(linhas)
    dados = buf.getvalue().encode("utf-8-sig")
    with open(SAIDA, "wb") as f:
        f.write(dados)
    alertas = [l for l in linhas if l[8]]
    sem = sum(1 for l in linhas if l[4] == "")
    nunca = sum(1 for l in linhas if l[4] == 0)
    print(f"\nPronto: {len(linhas)} arquivos em {SAIDA}")
    print(f"   {len(alertas)} em ALERTA (aparecem no topo da planilha)")
    print(f"   {nunca} ainda não foram abertos por ninguém")
    if sem:
        print(f"   {sem} sem contagem (o OneDrive não respondeu para eles)")
    print("\nGuardando o relatório na pasta _SISTEMA do OneDrive…")
    enviar_arquivo(drive, raiz["id"], "_SISTEMA/" + SAIDA, dados, "text/csv")
    print(f"Pronto: _SISTEMA/{SAIDA} atualizado.")


if __name__ == "__main__":
    main()
