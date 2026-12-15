# -*- coding: utf-8 -*-
"""
Atualizações a partir de uma pasta partilhada (rede, SharePoint/Teams sincronizado ou OneDrive partilhado).

A pasta partilhada tem uma subpasta SAFT_EXCEL com os ficheiros do programa (igual à do zip).
Ao abrir, cada computador compara o VERSAO do versao.py da pasta partilhada com o seu e,
se houver uma versão maior, oferece-se para atualizar e reinicia.

Quem mantém o programa publica uma versão nova com o botão "Publicar esta versão"
(separador Atualizações) ou copiando a pasta SAFT_EXCEL do zip novo para a pasta partilhada.
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile

EXTENSOES = (".py", ".txt")
NAO_COPIAR = {"origem_atualizacao.txt"}   # cada computador mantém a sua origem


def ler_versao(pasta):
    """Devolve (versao, etiqueta) do versao.py de uma pasta, ou (0, '') se não existir."""
    try:
        with open(os.path.join(pasta, "versao.py"), encoding="utf-8") as f:
            txt = f.read()
    except OSError:
        return 0, ""
    v = re.search(r"^VERSAO\s*=\s*(\d+)", txt, re.M)
    e = re.search(r"^ETIQUETA\s*=\s*['\"](.*)['\"]", txt, re.M)
    return (int(v.group(1)) if v else 0), (e.group(1) if e else "")


def origem_do_ficheiro(pasta_app):
    """Primeira linha útil de origem_atualizacao.txt (vem no zip; pode ser editado antes de partilhar)."""
    try:
        with open(os.path.join(pasta_app, "origem_atualizacao.txt"), encoding="utf-8") as f:
            for linha in f:
                linha = linha.strip()
                if linha and not linha.startswith("#"):
                    return linha
    except OSError:
        pass
    return ""


def expandir(caminho):
    return os.path.normpath(os.path.expandvars(caminho)) if caminho else ""


def pasta_programa(origem):
    """Aceita a pasta partilhada ou a própria subpasta SAFT_EXCEL."""
    o = expandir(origem)
    if not o:
        return ""
    if os.path.isfile(os.path.join(o, "SAFT_EXCEL", "versao.py")):
        return os.path.join(o, "SAFT_EXCEL")
    if os.path.isfile(os.path.join(o, "versao.py")):
        return o
    return ""


def verificar(origem, versao_atual):
    """Devolve (versao, etiqueta, pasta) se houver versão mais recente; senão None."""
    p = pasta_programa(origem)
    if not p:
        return None
    v, e = ler_versao(p)
    if v > versao_atual:
        return v, e, p
    return None


def _ficheiros(pasta):
    return [n for n in os.listdir(pasta)
            if n.lower().endswith(EXTENSOES) and n not in NAO_COPIAR and os.path.isfile(os.path.join(pasta, n))]


def _python_consola():
    exe = sys.executable
    if exe.lower().endswith("pythonw.exe"):
        alt = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(alt):
            return alt
    return exe


def aplicar(pasta_origem, pasta_app, log=print):
    """Copia os ficheiros da versão nova para a pasta do programa e atualiza os componentes."""
    req_antes = _ler(os.path.join(pasta_app, "requirements.txt"))
    # 1) copiar primeiro para uma pasta temporária (se a rede falhar a meio, nada fica estragado)
    tmp = tempfile.mkdtemp(prefix="saft_upd_")
    try:
        nomes = _ficheiros(pasta_origem)
        if "saft_gui.py" not in nomes or "versao.py" not in nomes:
            raise RuntimeError("A pasta de atualização está incompleta.")
        for n in nomes:
            shutil.copy2(os.path.join(pasta_origem, n), os.path.join(tmp, n))
        # 2) substituir na pasta do programa
        for n in nomes:
            shutil.copy2(os.path.join(tmp, n), os.path.join(pasta_app, n))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    shutil.rmtree(os.path.join(pasta_app, "__pycache__"), ignore_errors=True)
    # 3) componentes novos, se o requirements.txt mudou
    if _ler(os.path.join(pasta_app, "requirements.txt")) != req_antes:
        log("A atualizar componentes...")
        flags = 0x08000000 if sys.platform.startswith("win") else 0   # CREATE_NO_WINDOW
        r = subprocess.run([_python_consola(), "-m", "pip", "install", "-q", "-r",
                            os.path.join(pasta_app, "requirements.txt")], creationflags=flags)
        if r.returncode != 0:
            subprocess.run([_python_consola(), "-m", "pip", "install", "-q", "--user", "-r",
                            os.path.join(pasta_app, "requirements.txt")], creationflags=flags)


def publicar(pasta_app, origem):
    """Copia a versão instalada neste computador para a pasta partilhada."""
    o = expandir(origem)
    if not o:
        raise RuntimeError("Indique primeiro a pasta de atualizações.")
    destino = o if os.path.basename(o).upper() == "SAFT_EXCEL" else os.path.join(o, "SAFT_EXCEL")
    os.makedirs(destino, exist_ok=True)
    nomes = _ficheiros(pasta_app)
    # versao.py por último: os outros computadores só veem a versão nova quando tudo já foi copiado
    for n in sorted(nomes, key=lambda x: x == "versao.py"):
        shutil.copy2(os.path.join(pasta_app, n), os.path.join(destino, n))
    return destino


def reiniciar(pasta_app):
    exe = sys.executable
    if exe.lower().endswith("python.exe") and os.path.exists(exe[:-len("python.exe")] + "pythonw.exe"):
        exe = exe[:-len("python.exe")] + "pythonw.exe"
    subprocess.Popen([exe, os.path.join(pasta_app, "saft_gui.py")], cwd=pasta_app)


def _ler(caminho):
    try:
        with open(caminho, encoding="utf-8") as f:
            return f.read()
    except OSError:
        return ""


# --------------------------------------------------------------------------- GitHub

import base64
import hashlib
import json
import urllib.error
import urllib.request
import zipfile

FICHEIRO_VERSAO = "versao_assinada.json"
API = "https://api.github.com"


class AtualizacaoError(Exception):
    pass


def _dist():
    try:
        import importlib
        import distribuicao
        importlib.reload(distribuicao)
        return distribuicao
    except Exception:
        return None


def github_ligado():
    d = _dist()
    return bool(d and d.GITHUB_OWNER and d.GITHUB_REPO and d.CHAVE_PUBLICA)


def github_nome():
    d = _dist()
    return f"{d.GITHUB_OWNER}/{d.GITHUB_REPO}" if github_ligado() else ""


def repo_privado():
    d = _dist()
    return bool(github_ligado() and getattr(d, "TOKEN_CIFRADO", ""))


# ---- token de leitura cifrado com a password geral ------------------------------------

def _chave_da_password(password, sal):
    from cryptography.hazmat.primitives.kdf.scrypt import Scrypt
    return Scrypt(salt=sal, length=32, n=2 ** 15, r=8, p=1).derive(password.encode("utf-8"))


def cifrar_token(token, password):
    """Usado pelo ferramentas\\configurar.py. Devolve texto para o distribuicao.py."""
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    sal, nonce = os.urandom(16), os.urandom(12)
    dados = AESGCM(_chave_da_password(password, sal)).encrypt(nonce, token.encode("utf-8"), b"SAFT_EXCEL")
    return base64.b64encode(json.dumps({"sal": base64.b64encode(sal).decode(),
                                        "nonce": base64.b64encode(nonce).decode(),
                                        "dados": base64.b64encode(dados).decode()}).encode()).decode()


def decifrar_token(blob, password):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.exceptions import InvalidTag
    try:
        x = json.loads(base64.b64decode(blob))
        sal, nonce, dados = (base64.b64decode(x[k]) for k in ("sal", "nonce", "dados"))
        return AESGCM(_chave_da_password(password, sal)).decrypt(nonce, dados, b"SAFT_EXCEL").decode("utf-8")
    except (InvalidTag, ValueError, KeyError, TypeError):
        return None


def _pasta_dados():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    p = os.path.join(base, "SAFT_EXCEL", "Dados")
    os.makedirs(p, exist_ok=True)
    return p


def _dpapi(dados, proteger):
    """Proteção do Windows ligada ao utilizador (DPAPI). Fora do Windows devolve os dados como estão."""
    if not sys.platform.startswith("win"):
        return dados
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(dados, len(dados))
    entrada = BLOB(len(dados), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    saida = BLOB()
    crypt32 = ctypes.windll.crypt32
    f = crypt32.CryptProtectData if proteger else crypt32.CryptUnprotectData
    if not f(ctypes.byref(entrada), None, None, None, None, 0x1, ctypes.byref(saida)):
        raise OSError("DPAPI falhou")
    try:
        return ctypes.string_at(saida.pbData, saida.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(saida.pbData)


def _f_password():
    return os.path.join(_pasta_dados(), "ativacao.bin")


def _password_guardada():
    try:
        with open(_f_password(), "rb") as f:
            return _dpapi(f.read(), False).decode("utf-8")
    except Exception:
        return None


def _guardar_password(pw):
    with open(_f_password(), "wb") as f:
        f.write(_dpapi(pw.encode("utf-8"), True))


def token_disponivel():
    """True se o repositório é público ou se a password guardada abre o token desta versão."""
    if not repo_privado():
        return True
    pw = _password_guardada()
    return bool(pw and decifrar_token(_dist().TOKEN_CIFRADO, pw))


def ativar(password):
    """Confirma a password geral e guarda-a protegida neste computador. Devolve True/False."""
    if not repo_privado():
        return True
    if decifrar_token(_dist().TOKEN_CIFRADO, password):
        _guardar_password(password)
        return True
    return False


def token_github():
    if not repo_privado():
        return None
    pw = _password_guardada()
    tok = decifrar_token(_dist().TOKEN_CIFRADO, pw) if pw else None
    if not tok:
        raise AtualizacaoError("Atualizações por ativar: falta a password de ativação.")
    return tok


# ---- acesso ao GitHub ------------------------------------------------------------------

def _abrir(url, cabecalhos, timeout):
    pedido = urllib.request.Request(url, headers=dict({"User-Agent": "SAFT_EXCEL"}, **cabecalhos))
    with urllib.request.urlopen(pedido, timeout=timeout) as r:
        return r.read()


class Fonte:
    """Lê ficheiros e anexos de releases, do repositório público ou privado (com token)."""

    def __init__(self, token=None):
        d = _dist()
        self.dono, self.repo, self.token = d.GITHUB_OWNER, d.GITHUB_REPO, token

    def _auth(self, extra=None):
        h = {"Authorization": f"Bearer {self.token}", "X-GitHub-Api-Version": "2022-11-28"}
        h.update(extra or {})
        return h

    def ficheiro(self, nome):
        if not self.token:
            return _abrir(f"https://raw.githubusercontent.com/{self.dono}/{self.repo}/HEAD/{nome}",
                          {"Cache-Control": "no-cache"}, 15)
        return _abrir(f"{API}/repos/{self.dono}/{self.repo}/contents/{nome}",
                      self._auth({"Accept": "application/vnd.github.raw+json"}), 15)

    def anexo(self, tag, nome):
        if not self.token:
            return _abrir(f"https://github.com/{self.dono}/{self.repo}/releases/download/{tag}/{nome}", {}, 180)
        rel = json.loads(_abrir(f"{API}/repos/{self.dono}/{self.repo}/releases/tags/{tag}",
                                self._auth({"Accept": "application/vnd.github+json"}), 30))
        a = next((x for x in rel.get("assets", []) if x["name"] == nome), None)
        if not a:
            raise AtualizacaoError("O ficheiro desta versão não está no GitHub.")
        url = f"{API}/repos/{self.dono}/{self.repo}/releases/assets/{a['id']}"

        class SemRedirecionar(urllib.request.HTTPRedirectHandler):
            def redirect_request(self, *args, **kwargs):
                return None

        pedido = urllib.request.Request(url, headers=self._auth({"Accept": "application/octet-stream",
                                                                 "User-Agent": "SAFT_EXCEL"}))
        try:
            with urllib.request.build_opener(SemRedirecionar).open(pedido, timeout=180) as r:
                return r.read()
        except urllib.error.HTTPError as e:
            destino = e.headers.get("Location") if e.code in (301, 302, 303, 307, 308) else None
            if not destino:
                raise
            return _abrir(destino, {}, 180)   # endereço temporário: sem o token


def verificar_assinatura(dados, assinatura, chave_hex):
    try:
        from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
        from cryptography.exceptions import InvalidSignature
    except ImportError:
        raise AtualizacaoError("Falta o componente cryptography. Reinstale com o Instalar_tudo.bat.")
    try:
        Ed25519PublicKey.from_public_bytes(bytes.fromhex(chave_hex)).verify(assinatura, dados)
        return True
    except (InvalidSignature, ValueError):
        return False


def manifesto_github(fonte):
    """Lê e valida o versao_assinada.json (manifesto e assinatura no mesmo ficheiro,
    para a cache do GitHub nunca servir um sem o outro)."""
    try:
        env = json.loads(fonte.ficheiro(FICHEIRO_VERSAO))
        conteudo = base64.b64decode(env["manifesto"])
        assinatura = base64.b64decode(env["assinatura"])
    except (ValueError, KeyError, TypeError):
        raise AtualizacaoError("Ficheiro de versão ilegível.")
    if not verificar_assinatura(conteudo, assinatura, _dist().CHAVE_PUBLICA):
        raise AtualizacaoError("A versão publicada não tem uma assinatura válida. Nada foi instalado.")
    m = json.loads(conteudo)
    if not isinstance(m.get("versao"), int) or not m.get("sha256") or not m.get("ativo") or not m.get("tag"):
        raise AtualizacaoError("Manifesto de versão inválido.")
    return m


def verificar_github(versao_atual, fonte=None):
    """Manifesto se houver versão mais recente; None se não houver ou sem ligação."""
    if not github_ligado():
        return None
    fonte = fonte or Fonte(token_github())
    try:
        m = manifesto_github(fonte)
    except AtualizacaoError:
        raise
    except urllib.error.HTTPError as e:
        if e.code in (401, 403):
            raise AtualizacaoError("O GitHub recusou o acesso (token expirado ou sem permissão). "
                                   "Avise o responsável.")
        return None
    except Exception:
        return None   # sem internet: continua com a versão atual
    return m if m["versao"] > versao_atual else None


def instalar_github(m, pasta_app, log=print, fonte=None):
    """Descarrega o zip da release, confirma o sha256 e aplica."""
    fonte = fonte or Fonte(token_github())
    dados = fonte.anexo(m["tag"], m["ativo"])
    if hashlib.sha256(dados).hexdigest() != m["sha256"]:
        raise AtualizacaoError("O ficheiro descarregado não corresponde à versão assinada. Nada foi instalado.")
    tmp = tempfile.mkdtemp(prefix="saft_gh_")
    try:
        zp = os.path.join(tmp, "novo.zip")
        with open(zp, "wb") as f:
            f.write(dados)
        ext = os.path.normpath(os.path.join(tmp, "x"))
        with zipfile.ZipFile(zp) as z:
            for n in z.namelist():   # nada fora da pasta temporária
                if not os.path.normpath(os.path.join(ext, n)).startswith(ext + os.sep):
                    raise AtualizacaoError("Pacote inválido.")
            z.extractall(ext)
        pasta = None
        for raiz, _, nomes in os.walk(ext):
            if "saft_gui.py" in nomes and "versao.py" in nomes:
                pasta = raiz
                break
        if not pasta:
            raise AtualizacaoError("O pacote não tem o programa.")
        aplicar(pasta, pasta_app, log=log)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
