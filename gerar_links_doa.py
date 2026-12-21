#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOA II 2026 – Gerador de links (para rodar no a-Shell do iPad)
----------------------------------------------------------------
Percorre a pasta DOA2.2026 do seu OneDrive e cria, para cada arquivo,
um link de VISUALIZAÇÃO. O resultado é a planilha DOA_II_2026_LINKS.csv,
que você envia ao site pelo painel do Editor.

O responsável NUNCA recebe esses links: só o servidor do site os usa.
Guarde o CSV com cuidado (ele dá acesso aos documentos) e não o compartilhe.

Usa só a biblioteca padrão do Python (não precisa de pip).
Windows:  py gerar_links_doa.py "LINK_DA_PASTA"
Mac:      python3 gerar_links_doa.py "LINK_DA_PASTA"
Como usar no a-Shell:
    cd ~/Documents
    python3 gerar_links_doa.py
ou, colando o link da pasta DOA2.2026 (Compartilhar → Copiar link):
    python3 gerar_links_doa.py "https://cp2gov-my.sharepoint.com/..."
"""
import csv, json, sys, time, base64, urllib.request, urllib.parse, urllib.error

# ======================= AJUSTE AQUI SE PRECISAR =======================
# Se o script do semestre passado tinha um "client_id", coloque-o aqui.
# Este padrão é o aplicativo "Microsoft Graph Command Line Tools", da própria Microsoft.
CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
TENANT = "organizations"
PASTA = "Creir/2026/DOA 2.2026"   # caminho da pasta em "Meus arquivos" (ou rode passando o LINK da pasta)
LINK_PASTA = ""          # opcional: cole aqui o link da pasta, se ela não estiver em "Meus arquivos"
VALIDADE = "2026-12-31"  # data em que os links expiram ("" = sem prazo, se a política permitir)
RENOVAR = True           # True: apaga os links "qualquer pessoa" antigos de cada arquivo e cria um novo com a VALIDADE acima
                         # (os links antigos param de funcionar na hora: gere e publique o portal logo em seguida)
BLOQUEAR_DOWNLOAD = (".pdf", ".docx")  # estes abrem só para leitura, sem baixar nem imprimir; vídeos ficam com link comum
EXTENSOES = (".docx", ".pdf", ".mp4", ".m4v", ".mov", ".webm")
SAIDA = "DOA_II_2026_LINKS.csv"
# =======================================================================

GRAPH = "https://graph.microsoft.com/v1.0"
LOGIN = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0"
ESCOPO = "Files.ReadWrite offline_access"
tok = {}


def post_form(url, data):
    req = urllib.request.Request(url, data=urllib.parse.urlencode(data).encode(), method="POST")
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        return json.load(e)


def entrar():
    d = post_form(LOGIN + "/devicecode", {"client_id": CLIENT_ID, "scope": ESCOPO})
    if "device_code" not in d:
        sys.exit("Não foi possível iniciar o login: " + d.get("error_description", str(d)))
    print("\n" + "=" * 60)
    print("1) Abra no Safari:  " + d["verification_uri"])
    print("2) Digite o código: " + d["user_code"])
    print("3) Entre com a sua conta @cp2 e aceite.")
    print("=" * 60 + "\nAguardando o login…")
    intervalo = d.get("interval", 5)
    while True:
        time.sleep(intervalo)
        t = post_form(LOGIN + "/token", {"grant_type": "urn:ietf:params:oauth:grant-type:device_code", "client_id": CLIENT_ID, "device_code": d["device_code"]})
        if "access_token" in t:
            tok.update(t); print("Login feito.\n"); return
        err = t.get("error")
        if err == "authorization_pending": continue
        if err == "slow_down": intervalo += 5; continue
        sys.exit("Login não concluído: " + t.get("error_description", err or str(t)))


def renovar():
    t = post_form(LOGIN + "/token", {"grant_type": "refresh_token", "client_id": CLIENT_ID, "refresh_token": tok.get("refresh_token", ""), "scope": ESCOPO})
    if "access_token" not in t:
        sys.exit("Sessão expirou; rode o script de novo.")
    tok.update(t)


def graph(caminho, metodo="GET", corpo=None, tentativas=6):
    url = caminho if caminho.startswith("http") else GRAPH + caminho
    for n in range(tentativas):
        dados = json.dumps(corpo).encode() if corpo is not None else None
        req = urllib.request.Request(url, data=dados, method=metodo, headers={"Authorization": "Bearer " + tok["access_token"], "Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code == 401 and n == 0:
                renovar(); continue
            if e.code in (429, 500, 502, 503, 504):
                espera = int(e.headers.get("Retry-After", 2 ** (n + 1)))
                print(f"   (o OneDrive pediu uma pausa de {espera}s)"); time.sleep(espera); continue
            try: msg = json.load(e).get("error", {}).get("message", "")
            except Exception: msg = ""
            raise RuntimeError(f"{e.code} {msg}")
    raise RuntimeError("muitas tentativas sem resposta")


def _norm(t):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn").upper().replace(" ", "")


def pasta_por_link(link):
    enc = "u!" + base64.urlsafe_b64encode(link.strip().encode()).decode().rstrip("=")
    return graph(f"/shares/{enc}/driveItem")


def pasta_raiz():
    # 1) link colado ao rodar:  python3 gerar_links_doa.py "https://cp2gov-my.sharepoint.com/..."
    alvo = sys.argv[1] if len(sys.argv) > 1 else LINK_PASTA
    if alvo.startswith("http"):
        return pasta_por_link(alvo)
    # 2) caminho exato em "Meus arquivos"
    try:
        return graph("/me/drive/root:/" + urllib.parse.quote(alvo or PASTA))
    except RuntimeError as e:
        if not str(e).startswith("404"):
            raise
    # 3) procura pastas com "DOA" no nome (inclusive dentro de outras pastas)
    print(f'Não achei "{alvo or PASTA}" em Meus arquivos. Procurando pastas com "DOA" no nome…')
    achadas = []
    url = "/me/drive/root/search(q='DOA')?$top=200&$select=id,name,folder,parentReference,webUrl"
    while url:
        j = graph(url)
        achadas += [i for i in j.get("value", []) if "folder" in i]
        url = j.get("@odata.nextLink")
    # prioriza nomes parecidos com DOA2.2026
    achadas.sort(key=lambda i: (0 if ("2026" in i["name"] and "DOA" in _norm(i["name"])) else 1, i["name"]))
    if not achadas:
        sys.exit('Nenhuma pasta encontrada. Rode de novo colando o link da pasta:\n  python3 gerar_links_doa.py "LINK_DA_PASTA"')
    print()
    for n, i in enumerate(achadas[:20], 1):
        onde = i.get("parentReference", {}).get("path", "").split("root:")[-1] or "/"
        print(f"  {n}) {i['name']}    (em: {urllib.parse.unquote(onde)})")
    esc = input("\nDigite o NÚMERO da pasta correta (ex.: 2) e toque Enter: ").strip()
    escolhida = None
    if esc.isdigit() and 1 <= int(esc) <= len(achadas):
        escolhida = achadas[int(esc) - 1]
    else:  # aceita também o nome da pasta digitado
        iguais = [i for i in achadas if _norm(i["name"]) == _norm(esc)]
        escolhida = iguais[0] if iguais else None
    if not escolhida:
        sys.exit("Opção inválida. Rode o script de novo e digite só o número.")
    d = escolhida["parentReference"]["driveId"]
    return graph(f"/drives/{d}/items/{escolhida['id']}")


def filhos(drive, item_id):
    url = f"/drives/{drive}/items/{item_id}/children?$top=200&$select=id,name,folder,file,size,lastModifiedDateTime"
    while url:
        j = graph(url)
        yield from j.get("value", [])
        url = j.get("@odata.nextLink")


def apagar_links_anonimos(drive, item_id):
    """remove os links 'qualquer pessoa com o link' que o arquivo já tinha (outros compartilhamentos ficam)."""
    apagados = 0
    for p in graph(f"/drives/{drive}/items/{item_id}/permissions").get("value", []):
        if (p.get("link") or {}).get("scope") != "anonymous":
            continue
        url = f"{GRAPH}/drives/{drive}/items/{item_id}/permissions/{p['id']}"
        for n in range(4):
            req = urllib.request.Request(url, method="DELETE", headers={"Authorization": "Bearer " + tok["access_token"]})
            try:
                urllib.request.urlopen(req, timeout=60).close(); apagados += 1; break
            except urllib.error.HTTPError as e:
                if e.code == 404: break
                if e.code == 401 and n == 0: renovar(); continue
                if e.code in (429, 500, 502, 503, 504): time.sleep(2 ** (n + 1)); continue
                raise RuntimeError(f"{e.code} ao apagar link antigo")
    return apagados


SEM_BLOQUEIO = []  # arquivos em que a Microsoft não aceitou o bloqueio de download


def _criar(drive, item_id, corpo, versao=GRAPH):
    try:
        return graph(f"{versao}/drives/{drive}/items/{item_id}/createLink", "POST", corpo)["link"]["webUrl"]
    except RuntimeError as e:
        if corpo.get("expirationDateTime") and "xpiration" in str(e):  # política não aceita prazo: tenta sem
            corpo = {k: v for k, v in corpo.items() if k != "expirationDateTime"}
            return graph(f"{versao}/drives/{drive}/items/{item_id}/createLink", "POST", corpo)["link"]["webUrl"]
        raise


def criar_link(drive, item_id, nome="", caminho=""):
    if RENOVAR:
        apagar_links_anonimos(drive, item_id)
    corpo = {"type": "view", "scope": "anonymous"}
    if VALIDADE:
        corpo["expirationDateTime"] = VALIDADE + "T23:59:59Z"
    # pasta ENVIOS: PDFs prontos, já protegidos com a senha do bilhete, que a secretaria precisa baixar
    envio = "/ENVIOS/" in ("/" + caminho.upper().replace("\\", "/") + "/")
    if nome.lower().endswith(BLOQUEAR_DOWNLOAD) and not envio:
        bloq = dict(corpo, type="blocksDownload")
        for versao in (GRAPH, GRAPH.replace("/v1.0", "/beta")):
            try:
                return _criar(drive, item_id, bloq, versao)
            except RuntimeError:
                pass
        SEM_BLOQUEIO.append(nome)  # a Microsoft recusou: cria o link comum, só de leitura
    return _criar(drive, item_id, corpo)


def enviar_arquivo(drive, pasta_id, caminho_rel, dados, tipo):
    url = f"{GRAPH}/drives/{drive}/items/{pasta_id}:/{urllib.parse.quote(caminho_rel)}:/content"
    for n in range(4):
        req = urllib.request.Request(url, data=dados, method="PUT", headers={"Authorization": "Bearer " + tok["access_token"], "Content-Type": tipo})
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code == 401 and n == 0: renovar(); continue
            if e.code in (429, 500, 502, 503, 504): time.sleep(2 ** (n + 1)); continue
            raise RuntimeError(f"{e.code} ao enviar {caminho_rel}")


def publicar_planilhas(drive, raiz_id, csv_bytes):
    """Guarda a planilha de links em <pasta>/_SISTEMA (sem criar link público para ela)."""
    print("\nGuardando a planilha de links no OneDrive (pasta _SISTEMA)…")
    enviar_arquivo(drive, raiz_id, "_SISTEMA/" + SAIDA, csv_bytes, "text/csv")
    print(f"Pronto: _SISTEMA/{SAIDA} atualizada no OneDrive.")
    print("Agora abra o gerador do portal, escolha esta planilha e a planilha de ACESSOS.")


def main():
    entrar()
    raiz = pasta_raiz()
    drive, nome_raiz = raiz["parentReference"]["driveId"], raiz["name"]
    print(f"Pasta encontrada: {nome_raiz}\n")
    linhas, erros, pilha = [], [], [(raiz["id"], nome_raiz)]
    while pilha:
        pid, caminho = pilha.pop()
        for it in filhos(drive, pid):
            c = caminho + "/" + it["name"]
            if "folder" in it:
                if it["name"].upper() != "_SISTEMA":
                    pilha.append((it["id"], c))
                continue
            if it["name"].startswith("~$") or not it["name"].lower().endswith(EXTENSOES):
                continue
            try:
                link = criar_link(drive, it["id"], it["name"], c)
                linhas.append([c, link, it.get("lastModifiedDateTime", ""), it.get("size", 0)])
                print(f"✔ {len(linhas):4d}  {c}")
            except RuntimeError as e:
                erros.append((c, str(e))); print(f"✖ {c}: {e}")
                if "anonymous" in str(e).lower() or "sharing" in str(e).lower():
                    print("\nA política do CPII parece não permitir links 'Qualquer pessoa'. Avise o professor responsável pelo site.")
                    break
    linhas.sort()
    import io
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["CAMINHO", "LINK", "MODIFICADO", "TAMANHO"])
    w.writerows(linhas)
    csv_bytes = buf.getvalue().encode("utf-8-sig")
    with open(SAIDA, "wb") as f:
        f.write(csv_bytes)
    print(f"\nPronto: {len(linhas)} links salvos em {SAIDA}")
    if erros:
        print(f"{len(erros)} arquivo(s) com erro — veja as linhas com ✖ acima.")
    if SEM_BLOQUEIO:
        print(f"\nATENÇÃO: em {len(SEM_BLOQUEIO)} documento(s) a Microsoft não aceitou bloquear o download;")
        print("eles ficaram com o link comum (só leitura, mas com botão de baixar). Me avise.")
    elif any(l[0].lower().endswith(BLOQUEAR_DOWNLOAD) for l in linhas):
        print("Documentos (PDF/Word) com download bloqueado; vídeos com link comum.")
    publicar_planilhas(drive, raiz["id"], csv_bytes)


if __name__ == "__main__":
    main()
