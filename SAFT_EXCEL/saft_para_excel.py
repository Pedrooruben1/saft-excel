# -*- coding: utf-8 -*-
"""
SAF-T PT (faturação) -> pasta com vários ficheiros Excel pequenos.

Uso:
    python saft_para_excel.py ficheiro.xml [outro.xml ...] [--linhas 150000] [--destino PASTA]

Aceita .xml ou .zip (com o .xml dentro). Lê o ficheiro em streaming
(não carrega o XML inteiro em memória) e cria uma pasta
"<Empresa> - <AAAA-MM>" ao lado do ficheiro, com:

    00_Resumo_e_Controlos.xlsx   cabeçalho, controlos, totais por tipo/série/dia/taxa/motivo
    01_Documentos_NNN.xlsx       um registo por documento (bases e IVA por taxa)
    02_Clientes.xlsx             totais por cliente + ficha de cliente
    03_Produtos.xlsx             vendas por produto
    04_Linhas_NNN.xlsx           detalhe de linhas, partido em ficheiros de N linhas
    05_Anomalias.xlsx            diferenças, numeração, NIF, motivos, datas
    06_Conferencia_*.xlsx        documentos de conferência (se existirem)
    07_Movimentos_*.xlsx         guias / movimentos de mercadorias (se existirem)
    08_Recibos_*.xlsx            recibos (se existirem)
"""
import argparse
import csv
import os
import re
import sys
import time
import zipfile
from collections import defaultdict
from datetime import datetime, date

try:
    from lxml import etree
except ImportError:
    sys.exit("Falta a biblioteca lxml. Instale com:  pip install lxml xlsxwriter")
try:
    import xlsxwriter
except ImportError:
    sys.exit("Falta a biblioteca xlsxwriter. Instale com:  pip install lxml xlsxwriter")


LINHAS_POR_FICHEIRO = 100_000
TAXAS = ("ISE", "RED", "INT", "NOR", "OUT")
SECOES = ("SalesInvoices", "WorkingDocuments", "MovementOfGoods", "Payments")


# --------------------------------------------------------------------------- utilitários

def ln(tag):
    """Nome local de uma tag (sem namespace)."""
    i = tag.rfind("}")
    return tag[i + 1:] if i >= 0 else tag


def kids(el):
    """Dicionário nome_local -> texto dos filhos diretos simples."""
    d = {}
    for c in el:
        if isinstance(c.tag, str):
            d[ln(c.tag)] = c.text
    return d


def child(el, name):
    for c in el:
        if isinstance(c.tag, str) and ln(c.tag) == name:
            return c
    return None


def num(s):
    if s is None or s == "":
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def inteiro(s):
    try:
        return int(s)
    except (TypeError, ValueError):
        return s


def dt(s):
    if not s:
        return None
    try:
        if "T" in s:
            return datetime.strptime(s[:19], "%Y-%m-%dT%H:%M:%S")
        return datetime.strptime(s[:10], "%Y-%m-%d")
    except ValueError:
        return None


def nif_valido(nif):
    if not nif or not re.fullmatch(r"\d{9}", nif):
        return None  # não é NIF PT de 9 dígitos (estrangeiro ou vazio)
    if nif[0] not in "123456789":
        return False
    s = sum(int(nif[i]) * (9 - i) for i in range(8))
    ctrl = 11 - s % 11
    ctrl = 0 if ctrl >= 10 else ctrl
    return ctrl == int(nif[8])


def limpar_nome(s):
    s = re.sub(r'[\\/:*?"<>|]+', " ", s or "")
    return re.sub(r"\s+", " ", s).strip().rstrip(".")[:80] or "Empresa"


def classe_taxa(code, pct):
    code = (code or "").upper()
    if code in TAXAS:
        return code
    if pct == 0:
        return "ISE"
    return "OUT"


def separar_numero(docno):
    """'FT 9002026/123' -> ('FT 9002026', 123)."""
    if not docno or "/" not in docno:
        return docno, None
    serie, n = docno.rsplit("/", 1)
    try:
        return serie, int(n)
    except ValueError:
        return serie, None


# --------------------------------------------------------------------------- escrita Excel

class Livro:
    """Livro xlsx com folhas em modo de baixa memória."""

    def __init__(self, caminho):
        self.caminho = caminho
        self.wb = xlsxwriter.Workbook(caminho, {"constant_memory": True,
                                                "strings_to_numbers": False,
                                                "strings_to_urls": False})
        self.f_head = self.wb.add_format({"bold": True, "bg_color": "#DDE4EE", "border": 1,
                                          "text_wrap": True, "valign": "top"})
        self.f_data = self.wb.add_format({"num_format": "yyyy-mm-dd"})
        self.f_dthr = self.wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"})
        self.f_num = self.wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"})
        self.f_int = self.wb.add_format({"num_format": "0"})
        self.f_tit = self.wb.add_format({"bold": True, "font_size": 12})

    def folha(self, nome, colunas, larguras=None):
        return Folha(self, nome, colunas, larguras)

    def fechar(self):
        self.wb.close()


class Folha:
    def __init__(self, livro, nome, colunas, larguras=None):
        self.l = livro
        self.ws = livro.wb.add_worksheet(nome[:31])
        self.colunas = colunas
        self.row = 0
        for i, c in enumerate(colunas):
            w = (larguras or {}).get(c) or max(10, min(40, len(c) + 2))
            self.ws.set_column(i, i, w)
        self.ws.set_row(0, 30)
        for i, c in enumerate(colunas):
            self.ws.write_string(0, i, c, livro.f_head)
        self.ws.freeze_panes(1, 0)
        self.row = 1

    def add(self, valores):
        ws, r, l = self.ws, self.row, self.l
        for i, v in enumerate(valores):
            if v is None or v == "":
                continue
            if isinstance(v, bool):
                ws.write_boolean(r, i, v)
            elif isinstance(v, int):
                ws.write_number(r, i, v, l.f_int)
            elif isinstance(v, float):
                ws.write_number(r, i, round(v, 6), l.f_num)
            elif isinstance(v, datetime):
                ws.write_datetime(r, i, v, l.f_dthr if (v.hour or v.minute or v.second) else l.f_data)
            elif isinstance(v, date):
                ws.write_datetime(r, i, datetime(v.year, v.month, v.day), l.f_data)
            else:
                ws.write_string(r, i, str(v))
        self.row += 1

    def fechar(self):
        if self.row > 1:
            self.ws.autofilter(0, 0, self.row - 1, len(self.colunas) - 1)


def escrever_bloco(caminho, nome_folha, colunas, larguras, linhas):
    """Escreve um ficheiro xlsx com uma folha (corre num processo separado)."""
    lv = Livro(caminho)
    f = lv.folha(nome_folha, colunas, larguras)
    for v in linhas:
        f.add(v)
    f.fechar()
    lv.fechar()
    return caminho


class Escritor:
    """Distribui a escrita de ficheiros por vários processos."""

    def __init__(self, processos):
        self.ex = None
        if processos > 1:
            from concurrent.futures import ProcessPoolExecutor
            self.ex = ProcessPoolExecutor(max_workers=processos)
        self.max_pend = max(2, processos * 2)
        self.pend = []

    def submeter(self, *args):
        if self.ex is None:
            escrever_bloco(*args)
            return
        while len(self.pend) >= self.max_pend:   # limita a memória usada
            self.pend.pop(0).result()
        self.pend.append(self.ex.submit(escrever_bloco, *args))

    def terminar(self):
        for f in self.pend:
            f.result()
        self.pend = []
        if self.ex:
            self.ex.shutdown()

    def abortar(self):
        if self.ex:
            self.ex.shutdown(wait=True, cancel_futures=True)
        self.pend = []


class Nulo:
    """Substitui um Repartido quando não se quer gerar esse ficheiro."""
    total = 0
    ficheiros = []

    def add(self, valores):
        self.total += 1

    def fechar(self):
        pass


class Cancelado(Exception):
    pass


class Contador:
    """Envolve um ficheiro e conta os bytes lidos (para a barra de progresso)."""

    def __init__(self, f):
        self.f = f
        self.lidos = 0

    def read(self, n=-1):
        b = self.f.read(n)
        self.lidos += len(b)
        return b

    def close(self):
        self.f.close()


class Repartido:
    """Escreve uma tabela em vários ficheiros xlsx de no máximo N linhas cada."""

    def __init__(self, pasta, prefixo, nome_folha, colunas, max_linhas, larguras=None, escritor=None):
        self.pasta, self.prefixo, self.nome_folha = pasta, prefixo, nome_folha
        self.colunas, self.max, self.larg = colunas, max_linhas, larguras
        self.escritor = escritor or Escritor(1)
        self.n_fich = 0
        self.buf = []
        self.total = 0
        self.ficheiros = []

    def _despeja(self):
        if not self.buf:
            return
        self.n_fich += 1
        caminho = os.path.join(self.pasta, f"{self.prefixo}_{self.n_fich:03d}.xlsx")
        self.ficheiros.append(caminho)
        self.escritor.submeter(caminho, self.nome_folha, self.colunas, self.larg, self.buf)
        self.buf = []

    def add(self, valores):
        self.buf.append(valores)
        self.total += 1
        if len(self.buf) >= self.max:
            self._despeja()

    def fechar(self):
        self._despeja()


# --------------------------------------------------------------------------- dados para Power Query

CLS_B = ["invoice.Line.BaseISE", "invoice.Line.BaseRED", "invoice.Line.BaseINT", "invoice.Line.BaseNOR"]
CLS_I = ["invoice.Line.IvaRED", "invoice.Line.IvaINT", "invoice.Line.IvaNOR"]

PQ_DOCS = (["Ano.Mes", "Invoice.Period", "Invoice.InvoiceNo", "Invoice.InvoiceType",
            "Invoice.DocumentStatus.InvoiceStatus", "Invoice.InvoiceDate", "Dia.Semana", "Invoice.CustomerID",
            "Customer.CustomerTaxID", "Customer.CompanyName", "Customer.Country",
            "Invoice.DocumentTotals.TaxPayable", "Invoice.DocumentTotals.NetTotal",
            "Invoice.DocumentTotals.GrossTotal"] + CLS_B + CLS_I + ["DifsBase", "DifsIva"])
PQ_TM = (["Ano.Mes", "Invoice.Period", "Invoice.InvoiceType", "Invoice.Line.Tax.TaxCode",
          "Invoice.Line.Tax.TaxPercentage", "Invoice.Line.TaxExemptionCode", "Invoice.Line.TaxExemptionReason",
          "Invoice.Line.Count", "Invoice.Line.BaseLinha", "Invoice.Line.IvaLinha"] + CLS_B + CLS_I)
PQ_PROD = (["Ano.Mes", "Invoice.Line.ProductCode", "Invoice.Line.ProductDescription", "Invoice.Line.Quantity",
            "Invoice.Line.CreditAmount", "Invoice.Line.DebitAmount", "Invoice.Line.BaseLinha",
            "Invoice.Line.IvaLinha", "Invoice.Line.BaseISE", "Invoice.Line.BaseRED", "Invoice.Line.BaseINT",
            "Invoice.Line.BaseNOR"])
# colunas de texto (as restantes são números, exceto a data)
PQ_TEXTO = {"Ano.Mes", "Invoice.InvoiceNo", "Invoice.InvoiceType", "Invoice.DocumentStatus.InvoiceStatus",
            "Dia.Semana", "Invoice.CustomerID", "Customer.CustomerTaxID", "Customer.CompanyName",
            "Customer.Country", "Invoice.Line.Tax.TaxCode", "Invoice.Line.TaxExemptionCode",
            "Invoice.Line.TaxExemptionReason", "Invoice.Line.ProductCode", "Invoice.Line.ProductDescription"}
PQ_DATA = {"Invoice.InvoiceDate"}
PQ_FICHEIROS = {"Documentos": ("documentos.csv", PQ_DOCS), "TaxasMotivos": ("taxas_motivos.csv", PQ_TM),
                "Produtos": ("produtos.csv", PQ_PROD)}


def _fmt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:.4f}".rstrip("0").rstrip(".") if v else "0"
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    return str(v)


class DadosPQ:
    """Escreve os CSV de um mês para o Power Query (documentos, taxas/motivos, produtos)."""

    def __init__(self, pasta, ano_mes):
        os.makedirs(pasta, exist_ok=True)
        self.pasta, self.am = pasta, ano_mes
        self.f_docs = open(os.path.join(pasta, "documentos.csv.tmp"), "w", encoding="utf-8", newline="")
        self.w_docs = csv.writer(self.f_docs, delimiter=";")
        self.w_docs.writerow(PQ_DOCS)
        self.tm = defaultdict(lambda: defaultdict(float))
        self.prod = defaultdict(lambda: defaultdict(float))
        self.desc = {}

    def doc(self, periodo, docno, tipo, estado, data, cid, nif, nome, pais, anulado, net, tax, gross,
            bases, ivas, dif_b, dif_i):
        z = 0.0
        if anulado:
            net = tax = gross = dif_b = dif_i = z
        self.w_docs.writerow([_fmt(x) for x in (
            [self.am, periodo, docno, tipo, estado, data, DIAS[data.weekday()] if data else "", cid, nif,
             (nome or "").replace("\n", " "), pais, tax, net, gross] +
            [bases[c] for c in ("ISE", "RED", "INT", "NOR")] + [ivas[c] for c in ("RED", "INT", "NOR")] +
            [dif_b, dif_i])])

    def linha(self, periodo, tipo, tcode, pct, mcod, mot, classe, base, iva, pcode, pdesc, qtd, cred, deb):
        t = self.tm[(periodo, tipo, tcode or "", pct, mcod or "", mot or "")]
        t["n"] += 1; t["base"] += base; t["iva"] += iva
        t["b" + classe] += base; t["i" + classe] += iva
        p = self.prod[pcode]
        p["qtd"] += qtd; p["cred"] += cred; p["deb"] += deb; p["base"] += base; p["iva"] += iva
        p["b" + classe] += base
        if pcode not in self.desc:
            self.desc[pcode] = pdesc

    def fechar(self):
        self.f_docs.close()
        os.replace(os.path.join(self.pasta, "documentos.csv.tmp"), os.path.join(self.pasta, "documentos.csv"))
        with open(os.path.join(self.pasta, "taxas_motivos.csv"), "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(PQ_TM)
            for (per, tipo, tc, pct, mc, mot), t in sorted(self.tm.items(), key=lambda x: str(x[0])):
                w.writerow([_fmt(x) for x in [self.am, per, tipo, tc, float(pct), mc, mot, int(t["n"]), t["base"],
                                              t["iva"]] + [t["b" + c] for c in ("ISE", "RED", "INT", "NOR")] +
                            [t["i" + c] for c in ("RED", "INT", "NOR")]])
        with open(os.path.join(self.pasta, "produtos.csv"), "w", encoding="utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(PQ_PROD)
            for code, p in self.prod.items():
                w.writerow([_fmt(x) for x in [self.am, code, self.desc.get(code), p["qtd"], p["cred"], p["deb"],
                                              p["base"], p["iva"]] + [p["b" + c] for c in ("ISE", "RED", "INT", "NOR")]])

    def abortar(self):
        try:
            self.f_docs.close()
            os.remove(os.path.join(self.pasta, "documentos.csv.tmp"))
        except OSError:
            pass


# --------------------------------------------------------------------------- leitura

def abrir_fonte(caminho):
    if caminho.lower().endswith(".zip"):
        z = zipfile.ZipFile(caminho)
        nomes = [n for n in z.namelist() if n.lower().endswith(".xml")]
        if not nomes:
            raise ValueError(f"O zip {caminho} não tem nenhum .xml")
        return z.open(nomes[0])
    return open(caminho, "rb")


def tamanho_fonte(caminho):
    if caminho.lower().endswith(".zip"):
        with zipfile.ZipFile(caminho) as z:
            return sum(i.file_size for i in z.infolist() if i.filename.lower().endswith(".xml"))
    return os.path.getsize(caminho)


def ler_cabecalho(caminho):
    """Lê só o Header (para saber o nome da pasta antes de processar o resto)."""
    with abrir_fonte(caminho) as f:
        for ev, el in etree.iterparse(f, events=("end",), huge_tree=True, recover=True):
            if ln(el.tag) == "Header":
                h = kids(el)
                end = child(el, "CompanyAddress")
                if end is not None:
                    h["_Morada"] = ", ".join(x for x in (kids(end).get("AddressDetail"),
                                                          kids(end).get("PostalCode"),
                                                          kids(end).get("City")) if x)
                return h
    return {}


def nome_pasta(h, caminho):
    emp = limpar_nome(h.get("CompanyName") or h.get("TaxRegistrationNumber") or "Empresa")
    ini, fim = (h.get("StartDate") or "")[:7], (h.get("EndDate") or "")[:7]
    if ini and fim and ini != fim:
        per = f"{ini} a {fim}"
    else:
        per = ini or os.path.splitext(os.path.basename(caminho))[0]
    return f"{emp} - {per}"


# --------------------------------------------------------------------------- processamento

COL_LINHAS = ["Documento", "Tipo", "Estado", "Data", "Período", "Cliente ID", "NIF Cliente", "Nome Cliente",
              "País Cliente", "Nº Linha", "Código Produto", "Descrição Produto", "Descrição Linha",
              "Quantidade", "Unidade", "Preço Unitário", "Débito", "Crédito", "Base (c/ sinal)",
              "Código Taxa", "Taxa %", "IVA calculado", "Região", "Código Isenção", "Motivo Isenção",
              "Desconto", "Data Movimento", "Referência (NC/ND)", "Motivo Ref.", "Doc. Origem"]

COL_DOCS = ["Documento", "Série", "Número", "Tipo", "Estado", "Data Estado", "Data", "Período", "Dia Semana",
            "ATCUD", "Cliente ID", "NIF Cliente", "Nome Cliente", "País Cliente", "Nº Linhas",
            "Base ISE", "Base RED", "Base INT", "Base NOR", "Base OUT",
            "IVA RED", "IVA INT", "IVA NOR", "IVA OUT",
            "Total Base (linhas)", "Total IVA (linhas)",
            "NetTotal", "TaxPayable", "GrossTotal", "Dif. Base", "Dif. IVA",
            "Moeda", "Valor Moeda", "Utilizador", "Data Sistema", "Hash Control",
            "Autofaturação", "IVA Caixa", "Fat. Terceiros"]

DIAS = ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]


def processar(caminho, destino_base=None, linhas_por_ficheiro=LINHAS_POR_FICHEIRO, processos=None,
              pasta_saida=None, gerar_linhas=True, log=print, progresso=None, cancelar=None,
              pasta_dados=None):
    """Converte um SAF-T. Devolve um dicionário com o resumo (usado no resumo anual)."""
    print = log  # noqa: A001  (mensagens vão para a consola ou para a janela)
    t0 = time.time()
    print(f"\n== {caminho}")
    h = ler_cabecalho(caminho)
    pasta = pasta_saida or os.path.join(destino_base or os.path.dirname(os.path.abspath(caminho)),
                                        nome_pasta(h, caminho))
    os.makedirs(pasta, exist_ok=True)
    total_bytes = max(1, tamanho_fonte(caminho))
    print(f"   Empresa: {h.get('CompanyName')}  NIF {h.get('TaxRegistrationNumber')}  "
          f"{h.get('StartDate')} a {h.get('EndDate')}")
    print(f"   Pasta:   {pasta}")

    ini_per, fim_per = dt(h.get("StartDate")), dt(h.get("EndDate"))
    if processos is None:
        processos = max(1, min(4, (os.cpu_count() or 2) - 1))
    escritor = Escritor(processos)

    clientes = {}
    produtos = {}
    prod_mestre = set()
    taxas_tabela = []
    secoes = {}          # totais de controlo declarados em cada secção
    anomalias = []

    # agregados
    por_tipo = defaultdict(lambda: defaultdict(float))
    por_serie = {}
    por_dia = defaultdict(lambda: defaultdict(float))
    por_taxa = defaultdict(lambda: defaultdict(float))
    por_motivo = defaultdict(lambda: defaultdict(float))
    por_cliente = defaultdict(lambda: defaultdict(float))
    por_produto = defaultdict(lambda: defaultdict(float))
    somas = {"deb": 0.0, "cred": 0.0, "n": 0}

    linhas_out = Nulo() if not gerar_linhas else Repartido(pasta, "04_Linhas", "Linhas", COL_LINHAS, linhas_por_ficheiro,
                           {"Descrição Produto": 35, "Descrição Linha": 35, "Nome Cliente": 30,
                            "Motivo Isenção": 35, "Documento": 18}, escritor)
    docs_out = Repartido(pasta, "01_Documentos", "Documentos", COL_DOCS, linhas_por_ficheiro,
                         {"Nome Cliente": 30, "Documento": 18, "Série": 14}, escritor)

    outros = {}  # WorkDocument / StockMovement / Payment -> (docs, linhas)

    def cli_info(cid):
        c = clientes.get(cid) or {}
        return c.get("CustomerTaxID"), c.get("CompanyName"), c.get("Country")

    def anomalia(tipo, doc, detalhe, valor=None):
        anomalias.append((tipo, doc, detalhe, valor))

    if pasta_dados:
        am = (h.get("StartDate") or "")[:7] or "sem-data"
        h["_pq"] = DadosPQ(os.path.join(pasta_dados, am), am)
    fonte = Contador(abrir_fonte(caminho))
    try:
        _ler(fonte, h, pasta, ini_per, fim_per, escritor, linhas_por_ficheiro, clientes, produtos,
             prod_mestre, taxas_tabela, secoes, anomalia, cli_info, linhas_out, docs_out, outros,
             por_tipo, por_serie, por_dia, por_taxa, por_motivo, por_cliente, por_produto, somas,
             total_bytes, progresso, cancelar, print, t0)
    except BaseException:
        escritor.abortar()
        if h.get("_pq"):
            h["_pq"].abortar()
        raise
    finally:
        fonte.close()
    soma_debito, soma_credito, n_inv = somas["deb"], somas["cred"], somas["n"]
    if h.get("_pq"):
        h["_pq"].fechar()
        print(f"   Dados para Power Query: {h['_pq'].pasta}")
        h.pop("_pq")
    if progresso:
        progresso(1.0)

    linhas_out.fechar()
    docs_out.fechar()
    for k, (d, l) in outros.items():
        d.fechar()
        l.fechar()
    print(f"   Leitura concluída ({time.time() - t0:.0f}s), a terminar a escrita dos ficheiros...")

    # ---- numeração por série
    for serie, s in sorted(por_serie.items()):
        nums = sorted(s["nums"])
        if not nums:
            continue
        falta = []
        conj = set(nums)
        for n in range(nums[0], nums[-1] + 1):
            if n not in conj:
                falta.append(n)
        s["falta"] = falta
        if falta:
            amostra = ", ".join(str(x) for x in falta[:30]) + (" ..." if len(falta) > 30 else "")
            anomalia("Numeração com saltos", serie, f"{len(falta)} números em falta: {amostra}", len(falta))
        rep = len(nums) - len(conj)
        if rep:
            anomalia("Numeração repetida", serie, f"{rep} números repetidos", rep)

    # ---- códigos usados nas linhas que não existem nas tabelas mestre
    sem_prod = [c for c in por_produto if c not in prod_mestre]
    if sem_prod:
        amostra = ", ".join(str(x) for x in sem_prod[:20]) + (" ..." if len(sem_prod) > 20 else "")
        anomalia("Produtos vendidos que não constam da tabela Product", f"{len(sem_prod)} códigos",
                 f"Tabela Product tem {len(prod_mestre)} códigos. Exemplos: {amostra}", len(sem_prod))
    sem_cli = [c for c in por_cliente if c not in clientes]
    for c in sem_cli:
        anomalia("Cliente do documento não consta da tabela Customer", c, "")

    # ---- clientes: NIF
    for cid, c in clientes.items():
        nif = c.get("CustomerTaxID")
        v = nif_valido(nif) if (c.get("Country") or "PT") == "PT" else None
        if v is False:
            anomalia("NIF inválido (dígito de controlo)", cid, f"{nif} - {c.get('CompanyName')}")

    # ---- controlos de secção
    controlos = []
    si = secoes.get("SalesInvoices", {})
    controlos.append(("Nº documentos (declarado / lido)", num(si.get("NumberOfEntries")), n_inv))
    controlos.append(("Total débito (declarado / soma linhas não anuladas)", num(si.get("TotalDebit")), soma_debito))
    controlos.append(("Total crédito (declarado / soma linhas não anuladas)", num(si.get("TotalCredit")), soma_credito))
    for sec, (d_out, _) in outros.items():
        nome_sec = {"WorkDocument": "WorkingDocuments", "StockMovement": "MovementOfGoods",
                    "Payment": "Payments"}[sec]
        controlos.append((f"Nº documentos {nome_sec} (declarado / lido)",
                          num(secoes.get(nome_sec, {}).get("NumberOfEntries")), d_out.total))
    for nome_c, a, b in controlos:
        if abs(a - b) > 0.01:
            anomalia("Controlo de totais do SAF-T", "SalesInvoices", f"{nome_c}: {a:,.2f} vs {b:,.2f}", a - b)

    _resumo(pasta, h, controlos, por_tipo, por_serie, por_dia, por_taxa, por_motivo, taxas_tabela,
            linhas_out, docs_out, outros, time.time() - t0)
    _clientes(pasta, clientes, por_cliente)
    _produtos(pasta, produtos, por_produto)
    _anomalias(pasta, anomalias)

    escritor.terminar()
    print(f"   {n_inv} documentos, {linhas_out.total} linhas, {len(anomalias)} anomalias")
    print(f"   Concluído em {time.time() - t0:.0f}s")
    cont_anom = defaultdict(int)
    for a in anomalias:
        cont_anom[a[0]] += 1
    return {"pasta": pasta, "header": h, "n_docs": n_inv, "n_linhas": linhas_out.total,
            "por_tipo": {k: dict(v) for k, v in por_tipo.items()},
            "por_taxa": {k: dict(v) for k, v in por_taxa.items()},
            "por_motivo": {k: dict(v) for k, v in por_motivo.items()},
            "anomalias": dict(cont_anom), "segundos": time.time() - t0}


def _ler(fonte, h, pasta, ini_per, fim_per, escritor, linhas_por_ficheiro, clientes, produtos,
         prod_mestre, taxas_tabela, secoes, anomalia, cli_info, linhas_out, docs_out, outros,
         por_tipo, por_serie, por_dia, por_taxa, por_motivo, por_cliente, por_produto, somas,
         total_bytes, progresso, cancelar, print, t0):
    ctx = etree.iterparse(fonte, events=("end",), huge_tree=True, recover=True)
    if True:
        for ev, el in ctx:
            if not isinstance(el.tag, str):
                continue
            nome = ln(el.tag)
            par = el.getparent()
            pai = ln(par.tag) if par is not None else ""

            if pai in SECOES and nome in ("NumberOfEntries", "TotalDebit", "TotalCredit", "TotalQuantityIssued"):
                secoes.setdefault(pai, {})[nome] = el.text
                continue
            if nome == "Customer" and pai == "MasterFiles":
                d = kids(el)
                b = child(el, "BillingAddress")
                if b is not None:
                    bd = kids(b)
                    d["Country"] = bd.get("Country")
                    d["City"] = bd.get("City")
                    d["PostalCode"] = bd.get("PostalCode")
                clientes[d.get("CustomerID")] = d
                el.clear()
                while el.getprevious() is not None:
                    del el.getparent()[0]
            elif nome == "Product" and pai == "MasterFiles":
                d = kids(el)
                produtos[d.get("ProductCode")] = d
                prod_mestre.add(d.get("ProductCode"))
                el.clear()
                while el.getprevious() is not None:
                    del el.getparent()[0]
            elif nome == "TaxTableEntry":
                taxas_tabela.append(kids(el))
                el.clear()
            elif nome in SECOES:
                el.clear()
            elif nome == "Invoice" and pai == "SalesInvoices":
                somas["n"] += 1
                n_inv = somas["n"]
                _invoice(el, h, ini_per, fim_per, cli_info, anomalia, linhas_out, docs_out,
                         por_tipo, por_serie, por_dia, por_taxa, por_motivo, por_cliente, por_produto,
                         produtos)
                # somatório de controlo (só documentos não anulados)
                st = child(el, "DocumentStatus")
                if st is not None and kids(st).get("InvoiceStatus") not in ("A", "F"):
                    for ln_el in el:
                        if isinstance(ln_el.tag, str) and ln(ln_el.tag) == "Line":
                            k = kids(ln_el)
                            somas["deb"] += num(k.get("DebitAmount"))
                            somas["cred"] += num(k.get("CreditAmount"))
                el.clear()
                while el.getprevious() is not None:
                    del el.getparent()[0]
                if n_inv % 2000 == 0:
                    if cancelar and cancelar():
                        raise Cancelado()
                    if progresso:
                        progresso(min(0.99, fonte.lidos / total_bytes))
                    if n_inv % 20000 == 0:
                        print(f"   ... {n_inv} documentos ({time.time() - t0:.0f}s)")
            elif (nome == "WorkDocument" and pai == "WorkingDocuments") or \
                 (nome == "StockMovement" and pai == "MovementOfGoods") or \
                 (nome == "Payment" and pai == "Payments"):
                _outro(nome, el, pasta, outros, cli_info, linhas_por_ficheiro, escritor)
                el.clear()
                while el.getprevious() is not None:
                    del el.getparent()[0]


def _invoice(el, h, ini_per, fim_per, cli_info, anomalia, linhas_out, docs_out,
             por_tipo, por_serie, por_dia, por_taxa, por_motivo, por_cliente, por_produto, produtos):
    d = kids(el)
    docno = d.get("InvoiceNo")
    tipo = d.get("InvoiceType")
    st_el = child(el, "DocumentStatus")
    st = kids(st_el) if st_el is not None else {}
    estado = st.get("InvoiceStatus")
    anulado = estado in ("A", "F")  # A anulado, F faturado (doc. de resumo)
    data = dt(d.get("InvoiceDate"))
    periodo = inteiro(d.get("Period"))
    cid = d.get("CustomerID")
    nif, nome, pais = cli_info(cid)
    sr = child(el, "SpecialRegimes")
    srk = kids(sr) if sr is not None else {}
    sinal = -1.0 if tipo == "NC" else 1.0
    pq = h.get("_pq")

    serie, numero = separar_numero(docno)
    s = por_serie.setdefault(serie, {"tipo": tipo, "nums": [], "n": 0, "anul": 0, "base": 0.0, "iva": 0.0,
                                     "d_ini": None, "d_fim": None})
    if numero is not None:
        s["nums"].append(numero)
    s["n"] += 1
    if anulado:
        s["anul"] += 1
    if data:
        s["d_ini"] = data if not s["d_ini"] or data < s["d_ini"] else s["d_ini"]
        s["d_fim"] = data if not s["d_fim"] or data > s["d_fim"] else s["d_fim"]

    if data and ini_per and fim_per and not (ini_per <= data <= fim_per):
        anomalia("Data fora do período do ficheiro", docno, f"{data:%Y-%m-%d} (ficheiro {h.get('StartDate')} a {h.get('EndDate')})")
    if data and isinstance(periodo, int) and h.get("FiscalYear") == str(data.year) and periodo != data.month:
        anomalia("Período diferente do mês da data", docno, f"Período {periodo}, data {data:%Y-%m-%d}")
    if not d.get("ATCUD") or d.get("ATCUD") == "0":
        anomalia("ATCUD em falta", docno, d.get("ATCUD") or "")

    bases = defaultdict(float)
    ivas = defaultdict(float)
    n_lin = 0
    tem_ref = False
    for L in el:
        if not isinstance(L.tag, str) or ln(L.tag) != "Line":
            continue
        n_lin += 1
        k = kids(L)
        tx = kids(child(L, "Tax")) if child(L, "Tax") is not None else {}
        refs = child(L, "References")
        ref = mot_ref = None
        if refs is not None:
            rk = kids(refs)
            ref = rk.get("Reference")
            mot_ref = rk.get("Reason")
            tem_ref = tem_ref or bool(ref)
        od = child(L, "OrderReferences")
        origem = kids(od).get("OriginatingON") if od is not None else None
        deb, cred = num(k.get("DebitAmount")), num(k.get("CreditAmount"))
        base = cred - deb
        pct = num(tx.get("TaxPercentage"))
        classe = classe_taxa(tx.get("TaxCode"), pct)
        iva = base * pct / 100.0 + (num(tx.get("TaxAmount")) * (1 if base >= 0 else -1))
        mot_cod = k.get("TaxExemptionCode")
        mot = k.get("TaxExemptionReason")

        linhas_out.add([docno, tipo, estado, data, periodo, cid, nif, nome, pais,
                        inteiro(k.get("LineNumber")), k.get("ProductCode"), k.get("ProductDescription"),
                        k.get("Description"), num(k.get("Quantity")), k.get("UnitOfMeasure"),
                        num(k.get("UnitPrice")), deb, cred, base, tx.get("TaxCode"), pct, iva,
                        tx.get("TaxCountryRegion"), mot_cod, mot, num(k.get("SettlementAmount")),
                        dt(k.get("TaxPointDate")), ref, mot_ref, origem])

        if pct == 0 and not (mot_cod or mot) and not anulado:
            anomalia("Linha isenta sem motivo de isenção", docno, f"linha {k.get('LineNumber')}", base)
        if pct > 0 and (mot_cod or mot):
            anomalia("Linha com IVA e motivo de isenção", docno, f"linha {k.get('LineNumber')} {mot_cod}", base)

        if anulado:
            continue
        if pq:
            pq.linha(periodo, tipo, tx.get("TaxCode"), pct, mot_cod, mot, classe, base, iva, k.get("ProductCode"),
                     k.get("ProductDescription"), num(k.get("Quantity")) * (1 if base >= 0 else -1), cred, deb)
        bases[classe] += base
        ivas[classe] += iva
        t = por_taxa[(tx.get("TaxCountryRegion"), tx.get("TaxCode"), pct)]
        t["base"] += base; t["iva"] += iva; t["n"] += 1
        if pct == 0:
            m = por_motivo[(mot_cod or "", mot or "")]
            m["base"] += base; m["n"] += 1
        p = por_produto[k.get("ProductCode")]
        p["qtd"] += num(k.get("Quantity")) * (1 if base >= 0 else -1)
        p["base"] += base; p["iva"] += iva; p["n"] += 1
        if k.get("ProductCode") not in produtos:
            produtos.setdefault(k.get("ProductCode"), {"ProductCode": k.get("ProductCode"),
                                                       "ProductDescription": k.get("ProductDescription")})

    tot_el = child(el, "DocumentTotals")
    tk = kids(tot_el) if tot_el is not None else {}
    cur = child(tot_el, "Currency") if tot_el is not None else None
    ck = kids(cur) if cur is not None else {}
    net, tax, gross = (num(tk.get("NetTotal")) * sinal, num(tk.get("TaxPayable")) * sinal,
                       num(tk.get("GrossTotal")) * sinal)
    sb = sum(bases.values())
    sv = sum(ivas.values())
    dif_b = round(net - sb, 2) if not anulado else 0.0
    dif_i = round(tax - sv, 2) if not anulado else 0.0

    docs_out.add([docno, serie, numero, tipo, estado, dt(st.get("InvoiceStatusDate")), data, periodo,
                  DIAS[data.weekday()] if data else None, d.get("ATCUD"), cid, nif, nome, pais, n_lin,
                  bases["ISE"], bases["RED"], bases["INT"], bases["NOR"], bases["OUT"],
                  ivas["RED"], ivas["INT"], ivas["NOR"], ivas["OUT"], sb, sv,
                  net, tax, gross, dif_b, dif_i,
                  ck.get("CurrencyCode"), num(ck.get("CurrencyAmount")) if ck else None,
                  st.get("SourceID") or d.get("SourceID"), dt(d.get("SystemEntryDate")), d.get("HashControl"),
                  srk.get("SelfBillingIndicator"), srk.get("CashVATSchemeIndicator"),
                  srk.get("ThirdPartiesBillingIndicator")])
    if pq:
        pq.doc(periodo, docno, tipo, estado, data, cid, nif, nome, pais, anulado, net, tax, gross, bases, ivas,
               dif_b, dif_i)

    if anulado:
        return
    if abs(dif_b) > 0.05:
        anomalia("Diferença base (totais vs linhas)", docno, f"NetTotal {net:,.2f} vs linhas {sb:,.2f}", dif_b)
    if abs(dif_i) > 0.05:
        anomalia("Diferença IVA (totais vs linhas)", docno, f"TaxPayable {tax:,.2f} vs linhas {sv:,.2f}", dif_i)
    if tipo in ("NC", "ND") and not tem_ref:
        anomalia(f"{tipo} sem referência ao documento de origem", docno, "")

    t = por_tipo[tipo]
    t["n"] += 1; t["net"] += net; t["iva"] += tax; t["gross"] += gross
    for c in TAXAS:
        t["b" + c] += bases[c]; t["i" + c] += ivas[c]
    s["base"] += net; s["iva"] += tax
    if data:
        dd = por_dia[data.date()]
        dd["n"] += 1; dd["net"] += net; dd["iva"] += tax; dd["gross"] += gross
    c = por_cliente[cid]
    c["n"] += 1; c["net"] += net; c["iva"] += tax; c["gross"] += gross
    for cl in TAXAS:
        c["b" + cl] += bases[cl]; c["i" + cl] += ivas[cl]


# --------------------------------------------------------------------------- outras secções

def _outro(nome, el, pasta, outros, cli_info, max_linhas, escritor):
    cfg = {
        "WorkDocument": ("06_Conferencia", "DocumentNumber", "WorkType", "WorkStatus", "WorkStatusDate", "WorkDate"),
        "StockMovement": ("07_Movimentos", "DocumentNumber", "MovementType", "MovementStatus",
                          "MovementStatusDate", "MovementDate"),
        "Payment": ("08_Recibos", "PaymentRefNo", "PaymentType", "PaymentStatus", "PaymentStatusDate",
                    "TransactionDate"),
    }[nome]
    prefixo, f_no, f_tipo, f_est, f_estd, f_data = cfg
    if nome not in outros:
        cols_d = ["Documento", "Tipo", "Estado", "Data", "Cliente ID", "NIF Cliente", "Nome Cliente",
                  "Nº Linhas", "NetTotal", "TaxPayable", "GrossTotal", "ATCUD", "Utilizador", "Data Sistema"]
        if nome == "StockMovement":
            cols_d += ["Início Transporte", "Matrícula", "Local Carga", "Local Descarga"]
        if nome == "Payment":
            cols_d += ["Meio Pagamento", "Valor Meio Pagamento"]
        cols_l = ["Documento", "Tipo", "Estado", "Data", "Cliente ID", "Nº Linha", "Código Produto",
                  "Descrição", "Quantidade", "Preço Unitário", "Débito", "Crédito", "Código Taxa", "Taxa %",
                  "Doc. Origem / Fatura liquidada"]
        outros[nome] = (Repartido(pasta, prefixo + "_Documentos", "Documentos", cols_d, max_linhas,
                                  {"Nome Cliente": 30}, escritor),
                        Repartido(pasta, prefixo + "_Linhas", "Linhas", cols_l, max_linhas,
                                  {"Descrição": 35}, escritor))
    d_out, l_out = outros[nome]
    d = kids(el)
    st_el = child(el, "DocumentStatus")
    st = kids(st_el) if st_el is not None else {}
    docno = d.get(f_no)
    tipo = d.get(f_tipo)
    estado = st.get(f_est)
    data = dt(d.get(f_data))
    cid = d.get("CustomerID") or d.get("SupplierID")
    nif, nomec, _ = cli_info(cid)
    n_lin = 0
    for L in el:
        if not isinstance(L.tag, str) or ln(L.tag) != "Line":
            continue
        n_lin += 1
        k = kids(L)
        tx = kids(child(L, "Tax")) if child(L, "Tax") is not None else {}
        orig = None
        for sub in ("OrderReferences", "SourceDocumentID"):
            o = child(L, sub)
            if o is not None:
                ok = kids(o)
                orig = ok.get("OriginatingON") or ok.get("SourceInvoiceNo") or ok.get("SourcePaymentNo")
                break
        l_out.add([docno, tipo, estado, data, cid, inteiro(k.get("LineNumber")), k.get("ProductCode"),
                   k.get("Description") or k.get("ProductDescription"), num(k.get("Quantity")),
                   num(k.get("UnitPrice")), num(k.get("DebitAmount")), num(k.get("CreditAmount")),
                   tx.get("TaxCode"), num(tx.get("TaxPercentage")) if tx else None, orig])
    tk_el = child(el, "DocumentTotals")
    tk = kids(tk_el) if tk_el is not None else {}
    row = [docno, tipo, estado, data, cid, nif, nomec, n_lin, num(tk.get("NetTotal")),
           num(tk.get("TaxPayable")), num(tk.get("GrossTotal")), d.get("ATCUD"),
           st.get("SourceID") or d.get("SourceID"), dt(d.get("SystemEntryDate"))]
    if nome == "StockMovement":
        sf = child(el, "ShipFrom"); stt = child(el, "ShipTo")

        def morada(x):
            if x is None:
                return None
            a = child(x, "Address")
            return ", ".join(v for v in (kids(a).values() if a is not None else []) if v)
        row += [dt(d.get("MovementStartTime")), d.get("ATDocCodeID"), morada(sf), morada(stt)]
    if nome == "Payment":
        pm = child(el, "PaymentMethod")
        pk = kids(pm) if pm is not None else {}
        row += [pk.get("PaymentMechanism"), num(pk.get("PaymentAmount"))]
    d_out.add(row)


# --------------------------------------------------------------------------- relatórios

def _resumo(pasta, h, controlos, por_tipo, por_serie, por_dia, por_taxa, por_motivo, taxas_tabela,
            linhas_out, docs_out, outros, segundos):
    lv = Livro(os.path.join(pasta, "00_Resumo_e_Controlos.xlsx"))

    f = lv.folha("Cabeçalho", ["Campo", "Valor"], {"Campo": 28, "Valor": 60})
    for k in ("CompanyName", "TaxRegistrationNumber", "CompanyID", "_Morada", "FiscalYear", "StartDate",
              "EndDate", "DateCreated", "AuditFileVersion", "TaxAccountingBasis", "TaxEntity",
              "ProductID", "ProductVersion", "SoftwareCertificateNumber", "ProductCompanyTaxID"):
        if h.get(k):
            f.add([k.lstrip("_"), h.get(k)])
    f.add([])
    f.add(["Ficheiros de linhas", ", ".join(os.path.basename(x) for x in linhas_out.ficheiros)])
    f.add(["Ficheiros de documentos", ", ".join(os.path.basename(x) for x in docs_out.ficheiros)])
    f.add(["Tempo de leitura (s)", round(segundos, 1)])
    f.fechar()

    f = lv.folha("Controlos", ["Controlo", "Declarado no SAF-T", "Calculado", "Diferença"], {"Controlo": 55})
    for nome, a, b in controlos:
        f.add([nome, a, b, round(a - b, 2)])
    f.fechar()

    col_t = ["Tipo", "Nº Docs", "Base ISE", "Base RED", "Base INT", "Base NOR", "Base OUT",
             "IVA RED", "IVA INT", "IVA NOR", "IVA OUT", "NetTotal", "TaxPayable", "GrossTotal"]
    f = lv.folha("Por tipo", col_t)
    tot = defaultdict(float)
    for tipo in sorted(por_tipo):
        t = por_tipo[tipo]
        vals = [int(t["n"])] + [t["b" + c] for c in TAXAS] + [t["i" + c] for c in TAXAS[1:]] + \
               [t["net"], t["iva"], t["gross"]]
        for i, v in enumerate(vals):
            tot[i] += v
        f.add([tipo] + vals)
    f.add(["Total"] + [int(tot[0])] + [tot[i] for i in range(1, len(col_t) - 1)])
    f.fechar()

    f = lv.folha("Por série", ["Série", "Tipo", "Nº Docs", "Anulados", "Primeiro nº", "Último nº",
                               "Nºs em falta", "Primeira data", "Última data", "Base (não anulados)",
                               "IVA (não anulados)"], {"Série": 18})
    for serie, s in sorted(por_serie.items()):
        nums = s["nums"]
        f.add([serie, s["tipo"], s["n"], s["anul"], min(nums) if nums else None, max(nums) if nums else None,
               len(s.get("falta", [])), s["d_ini"], s["d_fim"], s["base"], s["iva"]])
    f.fechar()

    f = lv.folha("Por dia", ["Data", "Dia", "Nº Docs", "NetTotal", "TaxPayable", "GrossTotal"])
    for dd in sorted(por_dia):
        x = por_dia[dd]
        f.add([dd, DIAS[dd.weekday()], int(x["n"]), x["net"], x["iva"], x["gross"]])
    f.fechar()

    f = lv.folha("Por taxa IVA", ["Região", "Código", "Taxa %", "Nº Linhas", "Base", "IVA calculado"])
    for k in sorted(por_taxa, key=lambda x: (x[0] or "", x[1] or "", x[2])):
        x = por_taxa[k]
        f.add([k[0], k[1], k[2], int(x["n"]), x["base"], x["iva"]])
    f.fechar()

    f = lv.folha("Motivos isenção", ["Código", "Motivo", "Nº Linhas", "Base"], {"Motivo": 70})
    for k in sorted(por_motivo):
        x = por_motivo[k]
        f.add([k[0], k[1], int(x["n"]), x["base"]])
    f.fechar()

    if taxas_tabela:
        cols = sorted({k for t in taxas_tabela for k in t})
        f = lv.folha("Tabela de taxas", cols)
        for t in taxas_tabela:
            f.add([t.get(c) for c in cols])
        f.fechar()
    lv.fechar()


def _clientes(pasta, clientes, por_cliente):
    lv = Livro(os.path.join(pasta, "02_Clientes.xlsx"))
    f = lv.folha("Totais por cliente",
                 ["Cliente ID", "NIF", "Nome", "País", "NIF válido", "Nº Docs", "Base ISE", "Base RED",
                  "Base INT", "Base NOR", "Base OUT", "IVA RED", "IVA INT", "IVA NOR", "IVA OUT",
                  "NetTotal", "TaxPayable", "GrossTotal"], {"Nome": 40})
    for cid in sorted(por_cliente, key=lambda c: -por_cliente[c]["net"]):
        x = por_cliente[cid]
        c = clientes.get(cid, {})
        v = nif_valido(c.get("CustomerTaxID")) if (c.get("Country") or "PT") == "PT" else None
        f.add([cid, c.get("CustomerTaxID"), c.get("CompanyName"), c.get("Country"),
               "" if v is None else ("Sim" if v else "Não"), int(x["n"])] +
              [x["b" + t] for t in TAXAS] + [x["i" + t] for t in TAXAS[1:]] +
              [x["net"], x["iva"], x["gross"]])
    f.fechar()
    f = lv.folha("Ficha de clientes", ["Cliente ID", "Conta", "NIF", "Nome", "País", "Localidade",
                                       "Código Postal", "Autofaturação"], {"Nome": 40})
    for cid, c in clientes.items():
        f.add([cid, c.get("AccountID"), c.get("CustomerTaxID"), c.get("CompanyName"), c.get("Country"),
               c.get("City"), c.get("PostalCode"), c.get("SelfBillingIndicator")])
    f.fechar()
    lv.fechar()


def _produtos(pasta, produtos, por_produto):
    lv = Livro(os.path.join(pasta, "03_Produtos.xlsx"))
    f = lv.folha("Vendas por produto", ["Código", "Descrição", "Tipo", "Grupo", "Nº Linhas", "Quantidade",
                                        "Base", "IVA calculado"], {"Descrição": 45, "Código": 20})
    for code in sorted(por_produto, key=lambda c: -por_produto[c]["base"]):
        x = por_produto[code]
        p = produtos.get(code, {})
        f.add([code, p.get("ProductDescription"), p.get("ProductType"), p.get("ProductGroup"),
               int(x["n"]), x["qtd"], x["base"], x["iva"]])
    f.fechar()
    lv.fechar()


def _anomalias(pasta, anomalias):
    lv = Livro(os.path.join(pasta, "05_Anomalias.xlsx"))
    cont = defaultdict(int)
    for a in anomalias:
        cont[a[0]] += 1
    f = lv.folha("Resumo", ["Tipo de anomalia", "Ocorrências"], {"Tipo de anomalia": 50})
    for k in sorted(cont, key=lambda x: -cont[x]):
        f.add([k, cont[k]])
    if not cont:
        f.add(["Sem anomalias detetadas", 0])
    f.fechar()
    f = lv.folha("Detalhe", ["Tipo", "Documento / Série / Cliente", "Detalhe", "Valor"],
                 {"Tipo": 40, "Documento / Série / Cliente": 22, "Detalhe": 70})
    for a in anomalias[:1_000_000]:
        f.add(list(a))
    f.fechar()
    lv.fechar()


# --------------------------------------------------------------------------- resumo anual

def resumo_anual(resultados, caminho):
    """Junta os resumos de vários meses da mesma empresa num único Excel."""
    res = sorted(resultados, key=lambda r: (r["header"].get("StartDate") or ""))
    lv = Livro(caminho)

    col = ["Período", "Início", "Fim", "Nº Docs", "Nº Linhas", "Base ISE", "Base RED", "Base INT", "Base NOR",
           "Base OUT", "IVA RED", "IVA INT", "IVA NOR", "IVA OUT", "NetTotal", "TaxPayable", "GrossTotal",
           "Anomalias", "Pasta"]
    f = lv.folha("Por mês", col, {"Pasta": 50})
    tot = defaultdict(float)
    for r in res:
        h = r["header"]
        t = defaultdict(float)
        for x in r["por_tipo"].values():
            for k, v in x.items():
                t[k] += v
        vals = [t["b" + c] for c in TAXAS] + [t["i" + c] for c in TAXAS[1:]] + [t["net"], t["iva"], t["gross"]]
        for i, v in enumerate(vals):
            tot[i] += v
        tot["docs"] += r["n_docs"]
        tot["lin"] += r["n_linhas"]
        tot["anom"] += sum(r["anomalias"].values())
        f.add([(h.get("StartDate") or "")[:7], dt(h.get("StartDate")), dt(h.get("EndDate")), r["n_docs"],
               r["n_linhas"]] + vals + [sum(r["anomalias"].values()), r["pasta"]])
    f.add(["Total", None, None, int(tot["docs"]), int(tot["lin"])] + [tot[i] for i in range(12)] +
          [int(tot["anom"])])
    f.fechar()

    # meses em falta
    meses = sorted({(h["header"].get("StartDate") or "")[:7] for h in res if h["header"].get("StartDate")})
    if meses:
        ano = meses[0][:4]
        falta = [f"{ano}-{m:02d}" for m in range(1, 13) if f"{ano}-{m:02d}" not in meses]
        f = lv.folha("Meses em falta", ["Ano", "Meses sem SAF-T"])
        f.add([ano, ", ".join(falta) if falta else "Nenhum"])
        f.fechar()

    f = lv.folha("Por mês e tipo", ["Período", "Tipo", "Nº Docs", "NetTotal", "TaxPayable", "GrossTotal"])
    for r in res:
        per = (r["header"].get("StartDate") or "")[:7]
        for tipo, x in sorted(r["por_tipo"].items()):
            f.add([per, tipo, int(x.get("n", 0)), x.get("net", 0.0), x.get("iva", 0.0), x.get("gross", 0.0)])
    f.fechar()

    f = lv.folha("Por mês e taxa", ["Período", "Região", "Código", "Taxa %", "Base", "IVA calculado"])
    for r in res:
        per = (r["header"].get("StartDate") or "")[:7]
        for k, x in sorted(r["por_taxa"].items(), key=lambda i: (i[0][0] or "", i[0][1] or "", i[0][2])):
            f.add([per, k[0], k[1], k[2], x.get("base", 0.0), x.get("iva", 0.0)])
    f.fechar()

    f = lv.folha("Motivos isenção", ["Período", "Código", "Motivo", "Base"], {"Motivo": 60})
    for r in res:
        per = (r["header"].get("StartDate") or "")[:7]
        for k, x in sorted(r["por_motivo"].items()):
            f.add([per, k[0], k[1], x.get("base", 0.0)])
    f.fechar()

    f = lv.folha("Anomalias por mês", ["Período", "Tipo de anomalia", "Ocorrências"], {"Tipo de anomalia": 50})
    for r in res:
        per = (r["header"].get("StartDate") or "")[:7]
        for k, v in sorted(r["anomalias"].items()):
            f.add([per, k, v])
    f.fechar()
    lv.fechar()
    return caminho


# --------------------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Converte SAF-T PT de faturação numa pasta de ficheiros Excel.")
    ap.add_argument("ficheiros", nargs="+", help="ficheiros .xml ou .zip")
    ap.add_argument("--linhas", type=int, default=LINHAS_POR_FICHEIRO,
                    help=f"máximo de linhas por ficheiro Excel (por defeito {LINHAS_POR_FICHEIRO})")
    ap.add_argument("--processos", type=int, default=None,
                    help="processos para escrever os Excel em paralelo (por defeito, nº de núcleos - 1, máx. 4)")
    ap.add_argument("--dados", help="pasta onde gravar os CSV para Power Query (ex.: <pasta da empresa>\\_dados)")
    ap.add_argument("--destino", help="pasta onde criar as pastas de saída (por defeito, a do ficheiro)")
    a = ap.parse_args()
    for fx in a.ficheiros:
        if os.path.isdir(fx):
            lista = [os.path.join(fx, n) for n in sorted(os.listdir(fx)) if n.lower().endswith((".xml", ".zip"))]
        else:
            lista = [fx]
        for x in lista:
            try:
                processar(x, a.destino, a.linhas, a.processos, pasta_dados=a.dados)
            except Exception as e:  # um ficheiro mau não pára os restantes
                print(f"   ERRO em {x}: {e}")


if __name__ == "__main__":
    main()
