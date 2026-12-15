# -*- coding: utf-8 -*-
"""
Publicação automática do SAFT_EXCEL, corrida pelo GitHub Actions (.github/workflows/publicar.yml).

Segredos do repositório (Settings > Secrets and variables > Actions):
  SEGREDO_ASSINATURA  password longa de onde é derivada a chave de assinatura (Ed25519).
                      Enquanto não mudar, a chave é sempre a mesma.
  Só se o repositório for PRIVADO:
  LEITURA_TOKEN       token fine-grained só de leitura (Contents: Read-only) deste repositório.
  PASSWORD_GERAL      password de ativação que os colegas escrevem uma vez.
  Com o repositório PÚBLICO, estes dois não são usados: os colegas não precisam de token.

Só publica se SAFT_EXCEL/versao.py tiver uma versão maior do que a publicada.
"""
import base64
import hashlib
import json
import os
import shutil
import sys
import tempfile
import urllib.error
import urllib.request
import zipfile
from datetime import datetime, timezone

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from cryptography.hazmat.primitives.kdf.scrypt import Scrypt

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PROGRAMA = os.path.join(RAIZ, "SAFT_EXCEL")
FICHEIRO_VERSAO = "versao_assinada.json"
API = "https://api.github.com"
SAL_ASSINATURA = b"SAFT_EXCEL-chave-assinatura-v1"


def pedido(metodo, url, token, dados=None, tipo="application/json"):
    corpo = None
    if dados is not None:
        corpo = dados if isinstance(dados, bytes) else json.dumps(dados).encode()
    r = urllib.request.Request(url, data=corpo, method=metodo, headers={
        "Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json",
        "User-Agent": "SAFT_EXCEL-publicar", "X-GitHub-Api-Version": "2022-11-28", "Content-Type": tipo})
    try:
        with urllib.request.urlopen(r, timeout=120) as resp:
            txt = resp.read()
            return resp.status, (json.loads(txt) if txt else {})
    except urllib.error.HTTPError as e:
        txt = e.read()
        try:
            return e.code, json.loads(txt)
        except ValueError:
            return e.code, {"message": txt.decode(errors="replace")}


def chave_de(segredo):
    semente = Scrypt(salt=SAL_ASSINATURA, length=32, n=2 ** 15, r=8, p=1).derive(segredo.encode("utf-8"))
    return Ed25519PrivateKey.from_private_bytes(semente)


def main():
    seg = {n: os.environ.get(n, "").strip() for n in ("SEGREDO_ASSINATURA", "LEITURA_TOKEN", "PASSWORD_GERAL")}
    token = os.environ["GITHUB_TOKEN"]
    dono, repo = os.environ["GITHUB_REPOSITORY"].split("/")
    ramo = os.environ.get("GITHUB_REF_NAME", "main")
    st, info = pedido("GET", f"{API}/repos/{dono}/{repo}", token)
    if st != 200:
        sys.exit(f"Não consegui ler os dados do repositório ({st}): {info.get('message')}")
    privado = bool(info.get("private"))
    print("Repositório " + ("PRIVADO: o programa leva o token de leitura cifrado." if privado
                            else "PÚBLICO: os colegas não precisam de token nem de password."))
    precisos = ("SEGREDO_ASSINATURA", "LEITURA_TOKEN", "PASSWORD_GERAL") if privado else ("SEGREDO_ASSINATURA",)
    faltam = [n for n in precisos if not seg[n]]
    if faltam:
        sys.exit("Faltam segredos do repositório: " + ", ".join(faltam) +
                 ". Crie-os em Settings > Secrets and variables > Actions.")
    if len(seg["SEGREDO_ASSINATURA"]) < 16:
        sys.exit("SEGREDO_ASSINATURA demasiado curto (mínimo 16 caracteres).")
    sys.path.insert(0, PROGRAMA)
    import atualizacao
    import versao

    priv = chave_de(seg["SEGREDO_ASSINATURA"])
    pub = priv.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw).hex()
    print(f"Chave pública: {pub}")

    # repositório privado: o token de leitura tem de funcionar (é o que os colegas vão usar)
    st, info = pedido("GET", f"{API}/repos/{dono}/{repo}", seg["LEITURA_TOKEN"]) if privado else (200, {})
    if st != 200:
        sys.exit(f"O LEITURA_TOKEN não consegue ler o repositório ({st}): {info.get('message')}. "
                 "Confirme que é fine-grained, só para este repositório, com Contents: Read-only, e que não expirou.")
    perms = info.get("permissions") or {}
    if perms.get("push") or perms.get("admin"):
        sys.exit("O LEITURA_TOKEN tem permissão de escrita. Crie um token só com Contents: Read-only.")

    local, etiqueta = versao.VERSAO, versao.ETIQUETA
    st, d = pedido("GET", f"{API}/repos/{dono}/{repo}/contents/{FICHEIRO_VERSAO}?ref={ramo}", token)
    remota, sha_ficheiro = 0, None
    if st == 200:
        sha_ficheiro = d["sha"]
        env_ant = json.loads(base64.b64decode(d["content"]))
        remota = json.loads(base64.b64decode(env_ant["manifesto"]))["versao"]
    print(f"Versão no repositório: {local}   Versão publicada: {remota or 'nenhuma'}")
    if local <= remota:
        print("Nada a publicar: suba VERSAO em SAFT_EXCEL/versao.py para publicar uma versão nova.")
        return

    # cópia do programa com o distribuicao.py preenchido
    tmp = tempfile.mkdtemp()
    try:
        prog = os.path.join(tmp, "SAFT_EXCEL")
        shutil.copytree(PROGRAMA, prog, ignore=shutil.ignore_patterns("__pycache__", "*.json"))
        cifrado = ""
        if privado:
            cifrado = atualizacao.cifrar_token(seg["LEITURA_TOKEN"], seg["PASSWORD_GERAL"])
            assert atualizacao.decifrar_token(cifrado, seg["PASSWORD_GERAL"]) == seg["LEITURA_TOKEN"]
        with open(os.path.join(prog, "distribuicao.py"), "w", encoding="utf-8") as f:
            f.write('"""Onde o programa procura atualizações. Gerado na publicação (GitHub Actions)."""\n'
                    f"GITHUB_OWNER = {dono!r}\nGITHUB_REPO = {repo!r}\nCHAVE_PUBLICA = {pub!r}\n"
                    "# Token de LEITURA do repositório privado, cifrado com a password geral de ativação.\n"
                    f"TOKEN_CIFRADO = {cifrado!r}\n")

        tag, ativo = f"v{local}", f"SAFT_EXCEL-v{local}.zip"
        zp = os.path.join(tmp, ativo)
        with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
            for nome in ("Instalar_tudo.bat", "LEIA-ME.txt"):
                z.write(os.path.join(RAIZ, nome), nome)
            for n in sorted(os.listdir(prog)):
                p = os.path.join(prog, n)
                if os.path.isfile(p) and n.lower().endswith((".py", ".txt")):
                    z.write(p, f"SAFT_EXCEL/{n}")
        with open(zp, "rb") as f:
            dados = f.read()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    sha = hashlib.sha256(dados).hexdigest()
    print(f"Zip {ativo}: {len(dados) // 1024} KB, sha256 {sha}")

    st, rel = pedido("POST", f"{API}/repos/{dono}/{repo}/releases", token,
                     {"tag_name": tag, "target_commitish": ramo, "name": f"SAF-T Excel - versão {local}",
                      "body": f"{etiqueta}\n\nPara instalar: descarregar {ativo}, extrair tudo e correr Instalar_tudo.bat."})
    if st == 422:
        st, rel = pedido("GET", f"{API}/repos/{dono}/{repo}/releases/tags/{tag}", token)
    if st not in (200, 201):
        sys.exit(f"Erro a criar a release ({st}): {rel.get('message')}")
    for a in rel.get("assets", []):
        if a["name"] == ativo:
            pedido("DELETE", f"{API}/repos/{dono}/{repo}/releases/assets/{a['id']}", token)
    st, up = pedido("POST", rel["upload_url"].split("{")[0] + f"?name={ativo}", token, dados, tipo="application/zip")
    if st not in (200, 201):
        sys.exit(f"Erro a enviar o zip ({st}): {up.get('message')}")
    print(f"Release {tag} criada com o anexo {ativo}.")

    manifesto = json.dumps({"versao": local, "etiqueta": etiqueta, "tag": tag, "ativo": ativo, "sha256": sha,
                            "data": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")},
                           ensure_ascii=False, sort_keys=True).encode("utf-8")
    assinatura = priv.sign(manifesto)
    assert atualizacao.verificar_assinatura(manifesto, assinatura, pub)
    env = {"manifesto": base64.b64encode(manifesto).decode(), "assinatura": base64.b64encode(assinatura).decode()}
    corpo = {"message": f"Versão {local}: {etiqueta} [publicação automática]", "branch": ramo,
             "content": base64.b64encode(json.dumps(env, indent=1).encode()).decode()}
    if sha_ficheiro:
        corpo["sha"] = sha_ficheiro
    st, r = pedido("PUT", f"{API}/repos/{dono}/{repo}/contents/{FICHEIRO_VERSAO}", token, corpo)
    if st not in (200, 201):
        sys.exit(f"Erro a gravar {FICHEIRO_VERSAO} ({st}): {r.get('message')}")
    print(f"Publicada a versão {local} ({etiqueta}).")


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0):
            # anotação visível no resumo da execução (e pela API de check-runs)
            print(f"::error title=Publicação falhou::{e.code}")
        raise
    except Exception as e:
        print(f"::error title=Publicação falhou::{type(e).__name__}: {e}")
        raise

