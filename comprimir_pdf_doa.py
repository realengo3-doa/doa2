#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOA – Junta e comprime os documentos de uma criança para enviar por e-mail
---------------------------------------------------------------------------
Pega os PDFs de UMA criança (capa, DEI, DAV, DEF, DEM, DIED…), põe na ordem,
transforma cada página em imagem e comprime até o arquivo final caber no
tamanho máximo (padrão: 4 MB). O resultado é UM PDF leve, que abre no celular
mesmo com internet 3G, sem texto selecionável.

Roda no seu computador: os documentos não vão para a internet nem para a IA.

Instalar uma vez:
    pip3 install pymupdf          (no a-Shell do iPad: pip install pymupdf)

Usar:
    1. Baixe do OneDrive os PDFs da criança para uma pasta (ex.: Downloads/envio)
    2. No Terminal:
         cd ~/DOA
         python3 comprimir_pdf_doa.py ~/Downloads/envio
       ou indicando os arquivos um a um:
         python3 comprimir_pdf_doa.py capa.pdf 32_DEI_fulano.pdf 32_DAV_fulano.pdf
    3. O arquivo pronto aparece na mesma pasta, com o nome DOA_II_2026_<nome>.pdf

Opções:
    --max 3        tamanho máximo em MB (padrão 4)
    --nome "Fulano de Tal"   nome usado no arquivo final
"""
import os, sys, re, glob, unicodedata

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        sys.exit("Falta o pacote pymupdf. Rode:  pip3 install pymupdf   (no iPad: pip install pymupdf)")

ORDEM = ["CAPA", "DEI", "DAV", "DEF", "DEM", "DIED"]
# tentativas, da melhor qualidade para a mais leve: (pontos por polegada, qualidade JPEG 0-100, cinza?)
NIVEIS = [(120, 65, False), (110, 55, False), (100, 45, False), (90, 40, False), (80, 35, False), (72, 30, False), (72, 30, True), (60, 25, True)]


def _norm(s):
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn").upper()
    return re.split(r"[^A-Z0-9]+", s)


def posicao(caminho):
    tk = _norm(os.path.basename(caminho))
    for i, d in enumerate(ORDEM):
        if d in tk:
            return (i, os.path.basename(caminho).lower())
    return (len(ORDEM), os.path.basename(caminho).lower())


def montar(arquivos, dpi, qual, cinza):
    saida = fitz.open()
    for arq in arquivos:
        with fitz.open(arq) as doc:
            for pg in doc:
                pix = pg.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY if cinza else fitz.csRGB, alpha=False)
                jpg = pix.tobytes("jpeg", jpg_quality=qual)
                r = pg.rect
                nova = saida.new_page(width=r.width, height=r.height)
                nova.insert_image(nova.rect, stream=jpg)
    saida.set_metadata({"title": "Documento Oficial de Avaliação – uso exclusivo da família", "producer": "DOA – Colégio Pedro II"})
    dados = saida.tobytes(garbage=4, deflate=True)
    saida.close()
    return dados


def main():
    args = sys.argv[1:]
    if not args or args[0] in ("-h", "--help"):
        sys.exit(__doc__)
    maximo, nome = 4.0, ""
    if "--max" in args:
        i = args.index("--max"); maximo = float(args[i + 1].replace(",", ".")); del args[i:i + 2]
    if "--nome" in args:
        i = args.index("--nome"); nome = args[i + 1]; del args[i:i + 2]
    arquivos = []
    for a in args:
        a = os.path.expanduser(a)
        if os.path.isdir(a):
            arquivos += glob.glob(os.path.join(a, "*.pdf")) + glob.glob(os.path.join(a, "*.PDF"))
        elif a.lower().endswith(".pdf") and os.path.exists(a):
            arquivos.append(a)
        else:
            print(f"   (ignorado: {a})")
    def ja_comprimido(a):  # pula um resultado de execução anterior
        try:
            with fitz.open(a) as d:
                return (d.metadata or {}).get("producer") == "DOA – Colégio Pedro II"
        except Exception:
            return False
    arquivos = sorted({os.path.abspath(a) for a in arquivos if not ja_comprimido(a)}, key=posicao)
    if not arquivos:
        sys.exit("Nenhum PDF encontrado. Confira a pasta ou os nomes dos arquivos.")
    print("Arquivos, nesta ordem:")
    total_orig = 0
    for a in arquivos:
        total_orig += os.path.getsize(a)
        print(f"   {os.path.basename(a)}  ({os.path.getsize(a) / 1e6:.1f} MB)")
    if not nome:  # tenta tirar o nome da criança de um arquivo individual (o que sobra além de turma e sigla)
        for a in arquivos:
            resto = [t for t in _norm(os.path.basename(a))[:-1] if t and not t.isdigit() and t not in ORDEM + ["NAPNE", "DOA", "II", "MASTER", "PDF"]]
            if resto:
                nome = " ".join(resto).title(); break
    base = "DOA_II_2026_" + (re.sub(r"[^A-Za-z0-9]+", "_", "".join(c for c in unicodedata.normalize("NFD", nome) if unicodedata.category(c) != "Mn")).strip("_") or "documentos")
    destino = os.path.join(os.path.dirname(arquivos[0]), base + ".pdf")
    limite = maximo * 1e6
    print(f"\nComprimindo para no máximo {maximo:g} MB…")
    dados = None
    for dpi, q, cinza in NIVEIS:
        dados = montar(arquivos, dpi, q, cinza)
        print(f"   {dpi} dpi, qualidade {q}{', preto e branco' if cinza else ''}: {len(dados) / 1e6:.1f} MB")
        if len(dados) <= limite:
            break
    with open(destino, "wb") as f:
        f.write(dados)
    print(f"\nPronto: {destino}")
    print(f"   {total_orig / 1e6:.1f} MB → {len(dados) / 1e6:.1f} MB")
    if len(dados) > limite:
        print(f"   ATENÇÃO: mesmo no nível mais leve ficou acima de {maximo:g} MB. Envie em duas partes (rode com metade dos arquivos de cada vez).")
    print("Antes de enviar, abra o arquivo e confira se dá para ler todas as páginas.")


if __name__ == "__main__":
    main()
