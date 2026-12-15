#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOA – Carimbo de uso exclusivo nos PDFs (roda no a-Shell do iPad ou no computador)
----------------------------------------------------------------------------------
Escreve no rodapé de cada página dos PDFs da pasta do DOA, em letra pequena e cinza:

    Documento de uso exclusivo da família · Compartilhamento proibido (LGPD, art. 14) ·
    Colégio Pedro II – Campus Realengo III

O arquivo é substituído NO MESMO LUGAR do OneDrive: os links do portal continuam
valendo. O OneDrive guarda a versão anterior (clique com o botão direito no arquivo →
Histórico de versões → Restaurar), então dá para desfazer.
Um PDF já carimbado é reconhecido e pulado, então pode rodar de novo sem duplicar.

Precisa ficar na mesma pasta do gerar_links_doa.py (usa o login dele) e do pacote pypdf:
    pip install pypdf          (no Mac: pip3 install pypdf)

Primeiro teste só com a capa:
    python3 carimbar_pdfs_doa.py --teste
Só uma turma:
    python3 carimbar_pdfs_doa.py --turma 42
Tudo:
    python3 carimbar_pdfs_doa.py --tudo
(se a pasta não estiver em Meus arquivos, acrescente o link dela no fim)
"""
import io, sys, urllib.request, urllib.error, json, time

try:
    from pypdf import PdfReader, PdfWriter, PageObject
    from pypdf.generic import (ContentStream, DecodedStreamObject, DictionaryObject, NameObject,
                               ArrayObject, FloatObject)
except ImportError:
    sys.exit("Falta o pacote pypdf. Rode:  pip install pypdf   (no Mac: pip3 install pypdf)")

# ======================= AJUSTE AQUI SE PRECISAR =======================
TEXTO = ("Documento de uso exclusivo da família · Compartilhamento proibido (LGPD, art. 14) · "
         "Colégio Pedro II – Campus Realengo III")
TAMANHO = 6.5        # tamanho da letra (pontos)
CINZA = 0.40         # 0 = preto, 1 = branco
MARCA = "/DOACarimbo"  # registro interno no PDF para não carimbar duas vezes
# =======================================================================

# larguras da Helvetica (1/1000 do tamanho), para centralizar e caber na página
_W = {32: 278, 33: 278, 40: 333, 41: 333, 44: 278, 45: 333, 46: 278, 58: 278, 183: 278, 150: 556}
for _c in range(48, 58): _W[_c] = 556
for _c, _v in zip(range(65, 91), [667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611]): _W[_c] = _v
for _c, _v in zip(range(97, 123), [556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500]): _W[_c] = _v


def _largura(b, tam):
    return sum(_W.get(x, 556) for x in b) * tam / 1000.0


def _pdfstr(b):
    out = []
    for x in b:
        ch = chr(x)
        if ch in "()\\":
            out.append("\\" + ch)
        elif 32 <= x < 127:
            out.append(ch)
        else:
            out.append("\\%03o" % x)
    return "(" + "".join(out) + ")"


def _linhas(texto, tam, largura_max):
    """quebra o texto em até 2 linhas, nos pontos "·", se não couber."""
    b = texto.encode("cp1252")
    if _largura(b, tam) <= largura_max:
        return [b]
    partes = [p.strip() for p in texto.split("·")]
    l1, l2 = "", ""
    for p in partes:
        cand = (l1 + " · " + p) if l1 else p
        if not l2 and _largura(cand.encode("cp1252"), tam) <= largura_max:
            l1 = cand
        else:
            l2 = (l2 + " · " + p) if l2 else p
    return [l1.encode("cp1252"), l2.encode("cp1252")]


def _carimbo(w, h):
    tam = TAMANHO
    linhas = _linhas(TEXTO, tam, w - 30)
    while any(_largura(l, tam) > w - 30 for l in linhas) and tam > 4:
        tam -= 0.5
    ops = ["q", f"{CINZA} g", "BT", f"/FDOA {tam} Tf"]
    y = 6 + (len(linhas) - 1) * (tam + 1.5)
    for l in linhas:
        x = max(15, (w - _largura(l, tam)) / 2)
        ops.append(f"1 0 0 1 {x:.2f} {y:.2f} Tm {_pdfstr(l)} Tj")
        y -= tam + 1.5
    ops += ["ET", "Q"]
    return "\n".join(ops).encode("latin-1")


def carimbar(pdf_bytes):
    """devolve (bytes novos, situação): 'carimbado' | 'ja-tinha' | 'protegido'."""
    r = PdfReader(io.BytesIO(pdf_bytes))
    if r.is_encrypted:
        return None, "protegido"
    if r.metadata and MARCA in r.metadata:
        return None, "ja-tinha"
    wr = PdfWriter(clone_from=r)
    fonte = DictionaryObject({NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/Type1"),
                              NameObject("/BaseFont"): NameObject("/Helvetica"), NameObject("/Encoding"): NameObject("/WinAnsiEncoding")})
    for pg in wr.pages:
        if pg.get("/Rotate", 0):
            pg.transfer_rotation_to_content()
        cb = pg.cropbox
        x0, y0, w, h = float(cb.left), float(cb.bottom), float(cb.width), float(cb.height)
        st = PageObject.create_blank_page(width=w, height=h)
        st[NameObject("/Resources")] = DictionaryObject({NameObject("/Font"): DictionaryObject({NameObject("/FDOA"): fonte})})
        cs = DecodedStreamObject(); cs.set_data(_carimbo(w, h))
        st[NameObject("/Contents")] = wr._add_object(cs)
        pg.merge_translated_page(st, x0, y0, over=True)
    wr.add_metadata({MARCA: time.strftime("%Y-%m-%d")})
    out = io.BytesIO(); wr.write(out)
    return out.getvalue(), "carimbado"


# ----------------------------- OneDrive -----------------------------
def baixar(drive, item_id):
    from gerar_links_doa import graph
    it = graph(f"/drives/{drive}/items/{item_id}")
    url = it.get("@microsoft.graph.downloadUrl")
    with urllib.request.urlopen(url, timeout=300) as r:
        return r.read()


def substituir(drive, item_id, dados):
    from gerar_links_doa import tok, renovar
    url = f"https://graph.microsoft.com/v1.0/drives/{drive}/items/{item_id}/content"
    for n in range(5):
        req = urllib.request.Request(url, data=dados, method="PUT", headers={"Authorization": "Bearer " + tok["access_token"], "Content-Type": "application/pdf"})
        try:
            with urllib.request.urlopen(req, timeout=300) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code == 401 and n == 0: renovar(); continue
            if e.code in (409, 423, 429, 500, 502, 503, 504): time.sleep(2 ** (n + 1)); continue
            raise RuntimeError(f"{e.code} ao enviar")
    raise RuntimeError("o OneDrive não aceitou o envio")


def main():
    args = [a for a in sys.argv[1:]]
    modo, turma = None, None
    if "--teste" in args: modo = "teste"
    elif "--tudo" in args: modo = "tudo"
    elif "--turma" in args:
        i = args.index("--turma"); turma = args[i + 1] if i + 1 < len(args) else None; modo = "turma"
    if not modo or (modo == "turma" and not turma):
        sys.exit(__doc__)
    link = [a for a in args if a.startswith("http")]
    sys.argv = [sys.argv[0]] + link  # pasta_raiz lê o link daqui
    from gerar_links_doa import entrar, pasta_raiz, filhos
    entrar()
    raiz = pasta_raiz()
    drive = raiz["parentReference"]["driveId"]
    print(f"Pasta encontrada: {raiz['name']}  ·  modo: {modo}{' ' + turma if turma else ''}\n")
    alvos, pilha = [], [(raiz["id"], "")]
    while pilha:
        pid, caminho = pilha.pop()
        for it in filhos(drive, pid):
            c = (caminho + "/" + it["name"]).lstrip("/")
            if "folder" in it:
                if it["name"].upper() != "_SISTEMA" and not it["name"].lower().endswith("originais word"):
                    pilha.append((it["id"], c))
                continue
            if not it["name"].lower().endswith(".pdf") or it["name"].startswith("~$"):
                continue
            if modo == "teste" and "CAPA_MASTER" not in it["name"].upper(): continue
            if modo == "turma" and c.split("/")[0] != turma: continue
            alvos.append((it["id"], c))
    alvos.sort(key=lambda a: a[1])
    if not alvos:
        sys.exit("Nenhum PDF encontrado para esse modo.")
    print(f"{len(alvos)} PDF(s) para carimbar.\n")
    cont = {"carimbado": 0, "ja-tinha": 0, "protegido": 0, "erro": 0}
    for i, (iid, c) in enumerate(alvos, 1):
        try:
            novo, sit = carimbar(baixar(drive, iid))
            if novo:
                substituir(drive, iid, novo)
            cont[sit] += 1
            print(f"{'✔' if sit == 'carimbado' else '·'} {i:4d}/{len(alvos)}  {c}  ({sit})")
        except Exception as e:
            cont["erro"] += 1
            print(f"✖ {i:4d}/{len(alvos)}  {c}: {e}")
    print(f"\nPronto: {cont['carimbado']} carimbado(s), {cont['ja-tinha']} já estavam carimbados, "
          f"{cont['protegido']} protegido(s) por senha (não alterados), {cont['erro']} com erro.")
    print("Os links do portal não mudam. Para desfazer um arquivo: OneDrive → Histórico de versões → Restaurar.")


if __name__ == "__main__":
    main()
