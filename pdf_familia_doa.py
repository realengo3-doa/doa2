#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOA – PDF da família, comprimido e com senha (tudo num script só)
------------------------------------------------------------------
Para UMA criança:
  1. lê na planilha ACESSOS o nome, a turma e o CÓDIGO do bilhete;
  2. entra no OneDrive (sua conta @cp2) e baixa os PDFs dela: capa, documentos
     individuais e coletivos da turma, na ordem Capa, DEI, DAV, DEF, DEM, DIED;
  3. junta tudo num PDF só, com as páginas em imagem, comprimido até caber no
     tamanho máximo (padrão 4 MB, leve para 3G);
  4. protege o PDF com SENHA = o código do bilhete (8 letras/números, MAIÚSCULAS).

Roda no seu computador: os documentos não vão para a IA nem para outro lugar.
O PDF final fica na pasta "envios_DOA", ao lado deste script.

Instalar uma vez:
    pip3 install pymupdf openpyxl            (no iPad/a-Shell: pip install pymupdf openpyxl)

Usar (no Terminal, na pasta onde estão este script e a planilha ACESSOS):
    python3 pdf_familia_doa.py --turma 32 --crianca "Murillo"
    python3 pdf_familia_doa.py --matricula M1234567
Opções:
    --acessos caminho/DOA_II_2026_ACESSOS.xlsx   (padrão: procura na pasta atual e em Downloads)
    --max 3                                      (tamanho máximo em MB; padrão 4)
    --pasta ~/Downloads/envio                    (usa PDFs já baixados, sem entrar no OneDrive)
"""
import glob, io, json, os, re, secrets, sys, time, unicodedata, urllib.error, urllib.parse, urllib.request

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        sys.exit("Falta o pacote pymupdf. Rode:  pip3 install pymupdf openpyxl")
try:
    import openpyxl
except ImportError:
    sys.exit("Falta o pacote openpyxl. Rode:  pip3 install pymupdf openpyxl")

# ======================= AJUSTE AQUI SE PRECISAR =======================
CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"   # o mesmo do gerar_links_doa.py
TENANT = "organizations"
PASTA = "Creir/2026/DOA 2.2026"                      # pasta do DOA em "Meus arquivos"
MAX_MB = 4.0
# =======================================================================

ORDEM = ["CAPA", "DEI", "DAV", "DEF", "DEM", "DIED"]
NIVEIS = [(120, 65, False), (110, 55, False), (100, 45, False), (90, 40, False), (80, 35, False), (72, 30, False), (72, 30, True), (60, 25, True)]
GENERICO = {"DOA", "II", "I", "III", "IV", "V", "AVALIACAO", "RELATORIO", "DOCUMENTO", "OFICIAL", "FINAL", "TURMA", "T", "G",
            "GRUPAMENTO", "GRUPO", "COLETIVO", "COLETIVA", "INDIVIDUAL", "PARTE", "VERSAO", "REV", "CORRIGIDO", "CORRIGIDA",
            "MANHA", "TARDE", "COPIA", "COPY", "MASTER", "NAPNE", "LIBRAS", "ACESSIBILIDADE", "PDF"}
PARTICULAS = {"DE", "DA", "DO", "DOS", "DAS", "E", "D"}

# ---- código do bilhete: a MESMA conta da planilha e do gerador (caso a célula não tenha o valor) ----
ALFA = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"
CA = [811, 709, 953, 617, 883, 743, 971, 661]; CB = [937, 601, 827, 769, 991, 673, 859, 733]
CC = [104729, 130363, 155921, 181081, 206407, 231841, 257591, 283009]; CD = [877, 947, 739, 821, 997, 683, 919, 757]


def codigo_por_chaves(k1, k2, s):
    out = ""
    for i in range(8):
        u = (k1 * CA[i] + s * CB[i] + CC[i]) % 1000003
        v = (u * CD[i] + k2) % 1000033
        out += ALFA[v % 31]
    return out


def norm(s):
    s = "".join(c for c in unicodedata.normalize("NFD", str(s or "")) if unicodedata.category(c) != "Mn")
    return s.upper().strip()


def tokens(s):
    return [t for t in re.split(r"[^A-Z0-9]+", norm(s)) if t]


# ------------------------------- planilha -------------------------------
def achar_planilha(arg):
    if arg:
        return os.path.expanduser(arg)
    for p in ["DOA_II_2026_ACESSOS.xlsx", "*ACESSOS*.xlsx", "~/Downloads/*ACESSOS*.xlsx", "~/DOA/*ACESSOS*.xlsx"]:
        achados = sorted(glob.glob(os.path.expanduser(p)), key=os.path.getmtime, reverse=True)
        if achados:
            return achados[0]
    sys.exit("Não achei a planilha ACESSOS. Rode de novo com:  --acessos caminho/da/planilha.xlsx")


def ler_criancas(caminho):
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=True)
    criancas = []
    for ws in wb.worksheets:
        if re.search(r"OCULT|PROFESSOR", ws.title, re.I):
            continue
        tm = re.search(r"(\d+)", ws.title)
        if not tm:
            continue
        linhas = [[("" if c is None else str(c).strip()) for c in r] for r in ws.iter_rows(values_only=True)]
        h = next((i for i, r in enumerate(linhas) if any(re.match(r"^LOGIN\b", norm(c)) and len(c) < 40 for c in r)), -1)
        if h < 0:
            continue
        cab = [norm(c) for c in linhas[h]]
        col = lambda rx: next((i for i, c in enumerate(cab) if re.search(rx, c)), -1)
        cN, cL = col(r"^NOME$|^NOME DA CRIANCA|^NOME DO ALUNO"), col(r"^LOGIN")
        cA, cC = col(r"NOME NOS ARQUIVOS|APELIDO"), col(r"^CODIGO")
        cK1, cK2, cS = col(r"^CHAVE A"), col(r"^CHAVE B"), col(r"N. DA SENHA|NUMERO DA SENHA|^N DA SENHA")
        for r in linhas[h + 1:]:
            pega = lambda i: r[i] if 0 <= i < len(r) else ""
            login = re.sub(r"\s", "", norm(pega(cL)))
            nome = pega(cN)
            if not re.match(r"^M1\d{7}$", login) or not nome:
                continue
            cod = re.sub(r"[^A-Z0-9]", "", norm(pega(cC)))
            if len(cod) != 8:
                try:
                    k1, k2, s = (int(re.sub(r"\D", "", pega(i))) for i in (cK1, cK2, cS))
                    cod = codigo_por_chaves(k1, k2, s)
                except ValueError:
                    cod = ""
            criancas.append({"turma": tm.group(1), "nome": nome, "login": login, "alias": pega(cA), "codigo": cod})
    return criancas


def escolher(criancas, turma, busca, matricula):
    if matricula:
        m = re.sub(r"\s", "", norm(matricula))
        if not m.startswith("M1"):
            m = "M1" + m.lstrip("M")
        achadas = [c for c in criancas if c["login"] == m]
    else:
        bt = [t for t in tokens(busca) if t not in PARTICULAS]
        achadas = [c for c in criancas if (not turma or c["turma"] == turma) and all(t in tokens(c["nome"] + " " + c["alias"]) for t in bt)]
    if not achadas:
        sys.exit("Nenhuma criança encontrada com esses dados na planilha ACESSOS.")
    if len(achadas) > 1:
        print("Mais de uma criança encontrada:")
        for i, c in enumerate(achadas, 1):
            print(f"  {i}) Turma {c['turma']} · {c['nome']}")
        n = input("Digite o NÚMERO da criança e toque Enter: ").strip()
        if not n.isdigit() or not 1 <= int(n) <= len(achadas):
            sys.exit("Opção inválida.")
        achadas = [achadas[int(n) - 1]]
    c = achadas[0]
    if len(c["codigo"]) != 8:
        sys.exit(f"Não encontrei o código do bilhete de {c['nome']} na planilha. Abra e salve a planilha no Excel e tente de novo.")
    return c


# ------------------------------- OneDrive -------------------------------
GRAPH = "https://graph.microsoft.com/v1.0"
LOGIN = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0"
ESCOPO = "Files.Read offline_access"
tok = {}


def _post(url, dados):
    req = urllib.request.Request(url, data=urllib.parse.urlencode(dados).encode(), method="POST")
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        return json.load(e)


def entrar():
    d = _post(LOGIN + "/devicecode", {"client_id": CLIENT_ID, "scope": ESCOPO})
    if "device_code" not in d:
        sys.exit("Não foi possível iniciar o login: " + d.get("error_description", str(d)))
    print("\n" + "=" * 60)
    print("1) Abra no navegador:  " + d["verification_uri"])
    print("2) Digite o código:    " + d["user_code"])
    print("3) Entre com a sua conta @cp2 e aceite.")
    print("=" * 60 + "\nAguardando o login…")
    espera = d.get("interval", 5)
    while True:
        time.sleep(espera)
        t = _post(LOGIN + "/token", {"grant_type": "urn:ietf:params:oauth:grant-type:device_code", "client_id": CLIENT_ID, "device_code": d["device_code"]})
        if "access_token" in t:
            tok.update(t); print("Login feito.\n"); return
        if t.get("error") == "authorization_pending": continue
        if t.get("error") == "slow_down": espera += 5; continue
        sys.exit("Login não concluído: " + t.get("error_description", str(t)))


def graph(caminho):
    url = caminho if caminho.startswith("http") else GRAPH + caminho
    for n in range(6):
        req = urllib.request.Request(url, headers={"Authorization": "Bearer " + tok["access_token"]})
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503, 504):
                time.sleep(int(e.headers.get("Retry-After", 2 ** (n + 1)))); continue
            raise RuntimeError(f"{e.code} ao ler {caminho[:60]}")
    raise RuntimeError("o OneDrive não respondeu")


def filhos(item_id):
    url = f"/me/drive/items/{item_id}/children?$top=200&$select=id,name,folder,file"
    while url:
        j = graph(url)
        yield from j.get("value", [])
        url = j.get("@odata.nextLink")


def baixar(item_id):
    it = graph(f"/me/drive/items/{item_id}")
    with urllib.request.urlopen(it["@microsoft.graph.downloadUrl"], timeout=300) as r:
        return r.read()


def nomes_da_turma(criancas, turma):
    return [c for c in criancas if c["turma"] == turma]


def dono_do_arquivo(nome_arq, turma, colegas):
    """'' = coletivo (sem nome de criança); login = individual; None = de outra criança ou dúvida."""
    sobra = [t for t in tokens(os.path.splitext(nome_arq)[0])
             if t not in GENERICO and t not in ORDEM and t not in PARTICULAS and not t.isdigit() and t != "T" + turma]
    if not sobra:
        return ""
    melhor, pontos, empate = None, 0, False
    for c in colegas:
        alvo = set(t for t in tokens(c["nome"] + " " + c["alias"]) if t not in PARTICULAS)
        p = sum(1 for t in sobra if t in alvo)
        if p > pontos:
            melhor, pontos, empate = c["login"], p, False
        elif p == pontos and p > 0:
            empate = True
    return melhor if pontos and not empate else None


def baixar_documentos(crianca, colegas):
    raiz = graph("/me/drive/root:/" + urllib.parse.quote(PASTA))
    docs = []  # (ordem, coletivo?, nome, bytes)
    for it in filhos(raiz["id"]):
        if "file" in it and it["name"].lower().endswith(".pdf") and "CAPA" in tokens(it["name"]):
            docs.append((0, 0, it["name"], baixar(it["id"])))
    pasta_turma = next((it for it in filhos(raiz["id"]) if "folder" in it and it["name"].strip() == crianca["turma"]), None)
    if not pasta_turma:
        sys.exit(f"Não achei a pasta da turma {crianca['turma']} no OneDrive.")
    duvidas = []
    for dep in filhos(pasta_turma["id"]):
        if "folder" not in dep:
            continue
        sigla = tokens(dep["name"])[0] if tokens(dep["name"]) else ""
        for it in filhos(dep["id"]):
            if "file" not in it or not it["name"].lower().endswith(".pdf") or it["name"].startswith("~$"):
                continue
            ordem = next((i for i, d in enumerate(ORDEM) if d in tokens(it["name"])), ORDEM.index(sigla) if sigla in ORDEM else len(ORDEM))
            dono = dono_do_arquivo(it["name"], crianca["turma"], colegas)
            if dono == crianca["login"]:
                docs.append((ordem, 0, it["name"], baixar(it["id"])))
            elif dono == "" and sigla != "NAPNE":
                docs.append((ordem, 1, it["name"], baixar(it["id"])))
            elif dono is None:
                duvidas.append(f"{dep['name']}/{it['name']}")
    if duvidas:
        print("Atenção: estes arquivos não puderam ser ligados a uma criança com certeza e ficaram de fora:")
        for d in duvidas: print("   " + d)
    docs.sort(key=lambda d: (d[0], d[1], d[2].lower()))
    return docs


def ler_pasta(pasta):
    arqs = sorted(glob.glob(os.path.join(os.path.expanduser(pasta), "*.pdf")))
    docs = []
    for a in arqs:
        tk = tokens(os.path.basename(a))
        ordem = next((i for i, d in enumerate(ORDEM) if d in tk), len(ORDEM))
        with open(a, "rb") as f:
            docs.append((ordem, 0, os.path.basename(a), f.read()))
    docs.sort(key=lambda d: (d[0], d[2].lower()))
    return docs


# --------------------------- imagem + compressão ---------------------------
def montar(docs, dpi, qual, cinza):
    saida = fitz.open()
    for _, _, _, dados in docs:
        with fitz.open(stream=dados, filetype="pdf") as doc:
            for pg in doc:
                pix = pg.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY if cinza else fitz.csRGB, alpha=False)
                nova = saida.new_page(width=pg.rect.width, height=pg.rect.height)
                nova.insert_image(nova.rect, stream=pix.tobytes("jpeg", jpg_quality=qual))
    return saida


def salvar_com_senha(doc, senha):
    doc.set_metadata({"title": "Documento Oficial de Avaliação – uso exclusivo da família", "producer": "DOA – Colégio Pedro II"})
    permissoes = fitz.PDF_PERM_ACCESSIBILITY | fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ
    return doc.tobytes(garbage=4, deflate=True, encryption=fitz.PDF_ENCRYPT_AES_256,
                       user_pw=senha, owner_pw=secrets.token_urlsafe(24), permissions=permissoes)


def main():
    a = sys.argv[1:]
    def opc(nome, padrao=""):
        if nome in a:
            i = a.index(nome); v = a[i + 1] if i + 1 < len(a) else ""; del a[i:i + 2]; return v
        return padrao
    turma, busca, matricula = opc("--turma"), opc("--crianca"), opc("--matricula")
    acessos, pasta, maximo = opc("--acessos"), opc("--pasta"), float(opc("--max", str(MAX_MB)).replace(",", "."))
    if not (busca or matricula):
        sys.exit(__doc__)
    criancas = ler_criancas(achar_planilha(acessos))
    c = escolher(criancas, turma, busca, matricula)
    print(f"Criança: {c['nome']} · turma {c['turma']}  (a senha do PDF será o código do bilhete)\n")
    if pasta:
        docs = ler_pasta(pasta)
    else:
        entrar()
        print("Procurando os documentos no OneDrive…")
        docs = baixar_documentos(c, nomes_da_turma(criancas, c["turma"]))
    if not docs:
        sys.exit("Nenhum PDF encontrado para essa criança.")
    print("Documentos, nesta ordem:")
    for _, colet, nome, dados in docs:
        print(f"   {nome}{'  (coletivo da turma)' if colet else ''}  ({len(dados) / 1e6:.1f} MB)")
    print(f"\nComprimindo para no máximo {maximo:g} MB…")
    final = None
    for dpi, q, cinza in NIVEIS:
        doc = montar(docs, dpi, q, cinza)
        final = salvar_com_senha(doc, c["codigo"]); doc.close()
        print(f"   {dpi} dpi, qualidade {q}{', preto e branco' if cinza else ''}: {len(final) / 1e6:.1f} MB")
        if len(final) <= maximo * 1e6:
            break
    destino_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "envios_DOA")
    os.makedirs(destino_dir, exist_ok=True)
    nome_arq = "DOA_II_2026_T" + c["turma"] + "_" + re.sub(r"[^A-Za-z0-9]+", "_", "".join(ch for ch in unicodedata.normalize("NFD", c["nome"]) if unicodedata.category(ch) != "Mn")).strip("_") + ".pdf"
    destino = os.path.join(destino_dir, nome_arq)
    with open(destino, "wb") as f:
        f.write(final)
    with fitz.open(destino) as teste:
        ok = teste.needs_pass and teste.authenticate(c["codigo"]) and teste.page_count > 0
    print(f"\nPronto: {destino}")
    print(f"   {sum(len(d[3]) for d in docs) / 1e6:.1f} MB → {len(final) / 1e6:.1f} MB · protegido por senha: {'sim' if ok else 'NÃO — confira'}")
    if len(final) > maximo * 1e6:
        print(f"   ATENÇÃO: ficou acima de {maximo:g} MB mesmo no nível mais leve.")
    print("   A senha é o código do bilhete, em LETRAS MAIÚSCULAS. Não escreva a senha no e-mail.")
    print("   Depois de enviar, apague o arquivo da pasta envios_DOA.")


if __name__ == "__main__":
    main()
