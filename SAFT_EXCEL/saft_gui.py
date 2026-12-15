# -*- coding: utf-8 -*-
"""Janela para converter SAF-T de faturação em pastas de ficheiros Excel."""
import json
import multiprocessing
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from collections import defaultdict
from datetime import datetime
from tkinter import ttk, filedialog, messagebox, simpledialog

import saft_para_excel as core
import analise_pq
import atualizacao

if getattr(sys, "frozen", False):
    PASTA_APP = os.path.dirname(sys.executable)
else:
    PASTA_APP = os.path.dirname(os.path.abspath(__file__))
# Os dados (entidades, histórico, opções) ficam fora da pasta do programa,
# para não se perderem quando o programa é reinstalado ou atualizado.
if os.environ.get("LOCALAPPDATA"):
    PASTA_DADOS = os.path.join(os.environ["LOCALAPPDATA"], "SAFT_EXCEL", "Dados")
else:
    PASTA_DADOS = PASTA_APP
try:
    os.makedirs(PASTA_DADOS, exist_ok=True)
except OSError:
    PASTA_DADOS = PASTA_APP
try:
    from versao import VERSAO, ETIQUETA
except ImportError:
    VERSAO, ETIQUETA = 1, ""
F_ENTIDADES = os.path.join(PASTA_DADOS, "entidades.json")
F_HISTORICO = os.path.join(PASTA_DADOS, "historico.json")
F_CONFIG = os.path.join(PASTA_DADOS, "config.json")


def ler_json(caminho, defeito):
    try:
        with open(caminho, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return defeito


def gravar_json(caminho, dados):
    try:
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=1)
    except OSError:
        pass


def abrir_pasta(p):
    if not p or not os.path.exists(p):
        return
    if sys.platform.startswith("win"):
        os.startfile(p)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", p])
    else:
        subprocess.Popen(["xdg-open", p])


def correr_vbs(vbs, espera=False):
    if not sys.platform.startswith("win"):
        return
    p = subprocess.Popen(["wscript.exe", vbs])
    if espera:
        p.wait()


def mb(n):
    return f"{n / 1024 / 1024:,.0f} MB".replace(",", ".")


class Dialogo(tk.Toplevel):
    """Janela simples para criar ou editar uma entidade."""

    def __init__(self, pai, titulo, nif="", nome="", pasta=""):
        super().__init__(pai)
        self.title(titulo)
        self.resizable(False, False)
        self.resultado = None
        self.v_nif, self.v_nome, self.v_pasta = tk.StringVar(value=nif), tk.StringVar(value=nome), \
            tk.StringVar(value=pasta)
        for i, (rot, var, larg) in enumerate((("NIF", self.v_nif, 15), ("Empresa", self.v_nome, 45),
                                              ("Pasta", self.v_pasta, 60))):
            ttk.Label(self, text=rot).grid(row=i, column=0, sticky="w", padx=8, pady=4)
            ttk.Entry(self, textvariable=var, width=larg).grid(row=i, column=1, sticky="w", padx=8, pady=4)
        ttk.Button(self, text="Procurar", command=self._procurar).grid(row=2, column=2, padx=8)
        b = ttk.Frame(self)
        b.grid(row=3, column=0, columnspan=3, pady=8)
        ttk.Button(b, text="Gravar", command=self._ok).pack(side="left", padx=4)
        ttk.Button(b, text="Cancelar", command=self.destroy).pack(side="left", padx=4)
        self.transient(pai)
        self.grab_set()
        self.wait_window()

    def _procurar(self):
        p = filedialog.askdirectory(parent=self, title="Pasta da entidade")
        if p:
            self.v_pasta.set(os.path.normpath(p))

    def _ok(self):
        nif = self.v_nif.get().strip()
        if not nif:
            messagebox.showwarning("Entidade", "Indique o NIF.", parent=self)
            return
        self.resultado = (nif, self.v_nome.get().strip(), self.v_pasta.get().strip())
        self.destroy()


class App(tk.Tk):
    COLS = ("Ficheiro", "NIF", "Empresa", "Período", "Tamanho", "Estado")

    def __init__(self):
        super().__init__()
        self.title(f"SAF-T Faturação para Excel (versão {VERSAO})")
        self.geometry("1150x760")
        self.minsize(900, 600)
        try:
            ttk.Style(self).theme_use("vista" if sys.platform.startswith("win") else "clam")
        except tk.TclError:
            pass

        self.entidades = ler_json(F_ENTIDADES, {})      # nif -> {"nome":..., "pasta":...}
        self.historico = ler_json(F_HISTORICO, [])
        cfg = ler_json(F_CONFIG, {})
        self.ficheiros = {}                               # iid -> info
        self.fila = queue.Queue()
        self.cancelar = threading.Event()
        self.trabalho = None

        self.v_alt = tk.StringVar(value=cfg.get("pasta_alternativa", ""))
        self.v_linhas = tk.IntVar(value=cfg.get("linhas", core.LINHAS_POR_FICHEIRO))
        self.v_gerar_linhas = tk.BooleanVar(value=cfg.get("gerar_linhas", True))
        self.v_anual = tk.BooleanVar(value=cfg.get("anual", True))
        self.v_abrir = tk.BooleanVar(value=cfg.get("abrir", False))
        self.v_subpasta = tk.BooleanVar(value=cfg.get("subpasta_empresa", True))
        self.v_pq = tk.BooleanVar(value=cfg.get("power_query", True))
        self.v_pq_abrir = tk.BooleanVar(value=cfg.get("power_query_no_fim", True))
        self.v_estado = tk.StringVar(value="Pronto.")
        self.v_origem = tk.StringVar(value=cfg.get("origem_atualizacao") or
                                     atualizacao.origem_do_ficheiro(PASTA_APP))
        self.v_upd = tk.StringVar(value="")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=6, pady=6)
        self.t_conv = ttk.Frame(nb)
        self.t_ent = ttk.Frame(nb)
        self.t_hist = ttk.Frame(nb)
        self.t_upd = ttk.Frame(nb)
        nb.add(self.t_conv, text="Converter SAF-T")
        nb.add(self.t_ent, text="Gestor de entidades")
        nb.add(self.t_hist, text="Histórico")
        nb.add(self.t_upd, text="Atualizações")
        self._aba_converter()
        self._aba_entidades()
        self._aba_historico()
        self._aba_atualizacoes()
        self.after(1200, lambda: self._verificar_upd(silencioso=True))
        self.protocol("WM_DELETE_WINDOW", self._fechar)
        self.after(150, self._ler_fila)

    # ------------------------------------------------------------------ aba converter
    def _aba_converter(self):
        f = self.t_conv
        topo = ttk.Frame(f)
        topo.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree = ttk.Treeview(topo, columns=self.COLS, show="headings", selectmode="extended", height=12)
        larg = {"Ficheiro": 290, "NIF": 90, "Empresa": 240, "Período": 180, "Tamanho": 80, "Estado": 200}
        for c in self.COLS:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=larg[c], anchor="w" if c not in ("Tamanho",) else "e")
        sb = ttk.Scrollbar(topo, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree.bind("<Double-1>", lambda e: self._abrir_sel())

        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=2)
        for txt, cmd in (("Adicionar ficheiros", self._add_ficheiros), ("Adicionar pasta", self._add_pasta),
                         ("Selecionar todos", lambda: self.tree.selection_set(self.tree.get_children())),
                         ("Remover selecionados", self._remover), ("Limpar lista", self._limpar)):
            ttk.Button(b, text=txt, command=cmd).pack(side="left", padx=2)

        o = ttk.Frame(f)
        o.pack(fill="x", padx=4, pady=6)
        ttk.Label(o, text="Pasta alternativa").grid(row=0, column=0, sticky="w")
        ttk.Entry(o, textvariable=self.v_alt, width=70).grid(row=0, column=1, sticky="w", padx=4)
        ttk.Button(o, text="Procurar", command=self._procurar_alt).grid(row=0, column=2, padx=2)
        ttk.Label(o, text="(usada para NIF sem pasta no gestor de entidades; vazio = pasta do SAF-T)",
                  foreground="#666").grid(row=0, column=3, sticky="w", padx=4)

        o2 = ttk.Frame(f)
        o2.pack(fill="x", padx=4, pady=2)
        ttk.Label(o2, text="Linhas por ficheiro").pack(side="left")
        ttk.Spinbox(o2, from_=10000, to=1000000, increment=10000, textvariable=self.v_linhas,
                    width=9).pack(side="left", padx=4)
        ttk.Checkbutton(o2, text="Gerar ficheiros de linhas", variable=self.v_gerar_linhas).pack(side="left", padx=8)
        ttk.Checkbutton(o2, text="Subpasta por empresa", variable=self.v_subpasta).pack(side="left", padx=8)
        ttk.Checkbutton(o2, text="Resumo anual por empresa", variable=self.v_anual).pack(side="left", padx=8)
        ttk.Checkbutton(o2, text="Abrir pasta no fim", variable=self.v_abrir).pack(side="left", padx=8)

        o2b = ttk.Frame(f)
        o2b.pack(fill="x", padx=4, pady=2)
        ttk.Checkbutton(o2b, text="Gerar dados para Power Query (análise anual)",
                        variable=self.v_pq).pack(side="left")
        ttk.Checkbutton(o2b, text="Criar/atualizar o Excel de análise no fim",
                        variable=self.v_pq_abrir).pack(side="left", padx=8)
        ttk.Button(o2b, text="Criar análise Excel agora", command=self._analise_sel).pack(side="left", padx=8)

        o3 = ttk.Frame(f)
        o3.pack(fill="x", padx=4, pady=6)
        self.b_conv = ttk.Button(o3, text="Converter", command=self._converter)
        self.b_conv.pack(side="left", padx=2)
        self.b_canc = ttk.Button(o3, text="Cancelar execução", command=self._cancelar, state="disabled")
        self.b_canc.pack(side="left", padx=2)
        ttk.Label(o3, textvariable=self.v_estado).pack(side="left", padx=12)

        self.pb = ttk.Progressbar(f, mode="determinate", maximum=1000)
        self.pb.pack(fill="x", padx=4, pady=2)
        lf = ttk.Frame(f)
        lf.pack(fill="both", expand=True, padx=4, pady=4)
        self.log = tk.Text(lf, height=12, wrap="none", font=("Consolas", 9))
        sl = ttk.Scrollbar(lf, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=sl.set, state="disabled")
        self.log.pack(side="left", fill="both", expand=True)
        sl.pack(side="left", fill="y")

    def _escrever_log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg.rstrip("\n") + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _add(self, caminhos):
        existentes = {i["caminho"] for i in self.ficheiros.values()}
        for c in caminhos:
            c = os.path.normpath(c)
            if c in existentes or not c.lower().endswith((".xml", ".zip")):
                continue
            try:
                h = core.ler_cabecalho(c)
                tam = core.tamanho_fonte(c)
            except Exception as e:  # ficheiro ilegível
                self._escrever_log(f"Não foi possível ler {c}: {e}")
                continue
            if not h.get("TaxRegistrationNumber"):
                self._escrever_log(f"{c}: não parece um SAF-T (sem cabeçalho).")
                continue
            nif = h.get("TaxRegistrationNumber")
            nome = h.get("CompanyName") or ""
            per = f"{h.get('StartDate', '')} a {h.get('EndDate', '')}"
            iid = self.tree.insert("", "end", values=(os.path.basename(c), nif, nome, per, mb(tam), "Por converter"))
            self.ficheiros[iid] = {"caminho": c, "header": h, "tamanho": tam}
            existentes.add(c)
            if nif not in self.entidades:
                self.entidades[nif] = {"nome": nome, "pasta": ""}
                gravar_json(F_ENTIDADES, self.entidades)
                self._encher_entidades()
        # ordenar por NIF e período
        itens = sorted(self.tree.get_children(), key=lambda i: (self.tree.set(i, "NIF"), self.tree.set(i, "Período")))
        for n, i in enumerate(itens):
            self.tree.move(i, "", n)

    def _add_ficheiros(self):
        fs = filedialog.askopenfilenames(title="Escolher SAF-T", filetypes=[("SAF-T", "*.xml *.zip"),
                                                                             ("Todos", "*.*")])
        if fs:
            self._add(fs)

    def _add_pasta(self):
        p = filedialog.askdirectory(title="Pasta com SAF-T")
        if p:
            lista = []
            for raiz, _, nomes in os.walk(p):
                lista += [os.path.join(raiz, n) for n in nomes if n.lower().endswith((".xml", ".zip"))]
            self._add(sorted(lista))

    def _remover(self):
        if self.trabalho:
            return
        for i in self.tree.selection():
            self.tree.delete(i)
            self.ficheiros.pop(i, None)

    def _limpar(self):
        if self.trabalho:
            return
        self.tree.delete(*self.tree.get_children())
        self.ficheiros.clear()

    def _abrir_sel(self):
        for i in self.tree.selection():
            info = self.ficheiros.get(i, {})
            abrir_pasta(info.get("pasta_saida") or os.path.dirname(info.get("caminho", "")))

    def _procurar_alt(self):
        p = filedialog.askdirectory(title="Pasta alternativa")
        if p:
            self.v_alt.set(os.path.normpath(p))

    def _destino(self, h, caminho):
        """Pasta base da empresa e pasta do mês."""
        nif = h.get("TaxRegistrationNumber")
        ent = self.entidades.get(nif, {})
        if ent.get("pasta"):
            base = ent["pasta"]
        else:
            base = self.v_alt.get().strip() or os.path.dirname(caminho)
            if self.v_subpasta.get():
                base = os.path.join(base, core.limpar_nome(h.get("CompanyName") or nif))
        return base, os.path.join(base, core.nome_pasta(h, caminho))

    # ------------------------------------------------------------------ execução
    def _converter(self):
        if self.trabalho:
            return
        itens = list(self.tree.selection()) or list(self.tree.get_children())
        if not itens:
            messagebox.showinfo("Converter", "Adicione primeiro os ficheiros SAF-T.")
            return
        try:
            n_linhas = max(1000, int(self.v_linhas.get()))
        except (tk.TclError, ValueError):
            n_linhas = core.LINHAS_POR_FICHEIRO
        self._gravar_config()
        tarefas = []
        for i in itens:
            info = self.ficheiros[i]
            base, pasta = self._destino(info["header"], info["caminho"])
            tarefas.append((i, info, base, pasta))
            self.tree.set(i, "Estado", "Em espera")
        self.cancelar.clear()
        self.b_conv.configure(state="disabled")
        self.b_canc.configure(state="normal")
        opts = dict(linhas=n_linhas, gerar_linhas=self.v_gerar_linhas.get(), anual=self.v_anual.get(),
                    pq=self.v_pq.get(), pq_fim=self.v_pq.get() and self.v_pq_abrir.get())
        self.trabalho = threading.Thread(target=self._trabalhar, args=(tarefas, opts), daemon=True)
        self.trabalho.start()

    def _trabalhar(self, tarefas, opts):
        q = self.fila
        total_bytes = sum(t[1]["tamanho"] for t in tarefas) or 1
        feitos = 0
        resultados = defaultdict(list)   # (nif, ano, base) -> [resultado]
        t0 = time.time()
        for n, (iid, info, base, pasta) in enumerate(tarefas, 1):
            if self.cancelar.is_set():
                q.put(("estado_item", iid, "Cancelado"))
                continue
            q.put(("estado_item", iid, "A converter..."))
            q.put(("estado", f"Ficheiro {n} de {len(tarefas)}: {os.path.basename(info['caminho'])}"))
            tam = info["tamanho"]

            def prog(fr, feitos=feitos, tam=tam):
                q.put(("progresso", (feitos + fr * tam) / total_bytes))

            try:
                r = core.processar(info["caminho"], linhas_por_ficheiro=opts["linhas"], pasta_saida=pasta,
                                   gerar_linhas=opts["gerar_linhas"], log=lambda m: q.put(("log", m)),
                                   progresso=prog, cancelar=self.cancelar.is_set,
                                   pasta_dados=os.path.join(base, "_dados") if opts["pq"] else None)
            except core.Cancelado:
                q.put(("estado_item", iid, "Cancelado"))
                q.put(("log", "   Cancelado pelo utilizador."))
                continue
            except Exception as e:
                q.put(("estado_item", iid, f"Erro: {e}"))
                q.put(("log", f"   ERRO: {e}"))
                feitos += tam
                continue
            feitos += tam
            h = r["header"]
            n_anom = sum(r["anomalias"].values())
            q.put(("estado_item", iid, f"Concluído ({r['segundos']:.0f}s, {n_anom} anomalias)"))
            q.put(("feito", iid, r["pasta"]))
            q.put(("historico", {
                "data": datetime.now().strftime("%Y-%m-%d %H:%M"), "ficheiro": info["caminho"],
                "nif": h.get("TaxRegistrationNumber"), "empresa": h.get("CompanyName"),
                "periodo": f"{h.get('StartDate')} a {h.get('EndDate')}", "docs": r["n_docs"],
                "linhas": r["n_linhas"], "anomalias": n_anom, "segundos": round(r["segundos"]),
                "pasta": r["pasta"]}))
            resultados[(h.get("TaxRegistrationNumber"), (h.get("StartDate") or "")[:4], base, h.get("CompanyName"))] \
                .append(r)

        if opts["anual"] and not self.cancelar.is_set():
            for (nif, ano, base, nome), lst in resultados.items():
                # junta meses já convertidos antes (pastas existentes não entram: só os desta execução)
                nome_f = f"{core.limpar_nome(nome or nif)} - {ano} - Resumo anual.xlsx"
                caminho = os.path.join(base, nome_f)
                try:
                    anteriores = ler_json(os.path.join(base, f".resumos_{ano}.json"), {})
                    for r in lst:
                        anteriores[(r["header"].get("StartDate") or "")] = _serial(r)
                    gravar_json(os.path.join(base, f".resumos_{ano}.json"), anteriores)
                    core.resumo_anual([_desserial(x) for x in anteriores.values()], caminho)
                    q.put(("log", f"\nResumo anual: {caminho} (meses incluídos: {len(anteriores)})"))
                except Exception as e:
                    q.put(("log", f"Erro no resumo anual de {nome}: {e}"))
        if opts["pq"] and not self.cancelar.is_set():
            for (nif, ano, base, nome) in resultados:
                try:
                    vbs, xlsx = analise_pq.gerar_vbs(base, ano, nome or nif)
                    q.put(("log", f"Script da análise: {vbs}"))
                    if opts["pq_fim"]:
                        q.put(("log", f"A criar/atualizar no Excel: {xlsx} (o Excel abre sozinho)"))
                        correr_vbs(vbs, espera=True)
                except Exception as e:
                    q.put(("log", f"Erro ao preparar a análise de {nome}: {e}"))
        q.put(("progresso", 1.0))
        q.put(("fim", time.time() - t0))

    def _ler_fila(self):
        try:
            while True:
                msg = self.fila.get_nowait()
                tipo = msg[0]
                if tipo == "log":
                    self._escrever_log(msg[1])
                elif tipo == "estado":
                    self.v_estado.set(msg[1])
                elif tipo == "estado_item":
                    if self.tree.exists(msg[1]):
                        self.tree.set(msg[1], "Estado", msg[2])
                elif tipo == "progresso":
                    self.pb["value"] = min(999.0, 1000 * msg[1])
                elif tipo == "feito":
                    if msg[1] in self.ficheiros:
                        self.ficheiros[msg[1]]["pasta_saida"] = msg[2]
                elif tipo == "historico":
                    self.historico.append(msg[1])
                    gravar_json(F_HISTORICO, self.historico)
                    self._encher_historico()
                elif tipo == "upd":
                    self._resultado_upd(msg[1], msg[2], msg[3])
                elif tipo == "upd_msg":
                    self.v_upd.set(msg[1])
                elif tipo == "fim":
                    self.trabalho = None
                    self.b_conv.configure(state="normal")
                    self.b_canc.configure(state="disabled")
                    m, s = divmod(int(msg[1]), 60)
                    txt = "Cancelado." if self.cancelar.is_set() else f"Terminado em {m} min {s} s."
                    self.v_estado.set(txt)
                    self._escrever_log(txt)
                    if self.v_abrir.get() and not self.cancelar.is_set():
                        sel = [self.ficheiros[i].get("pasta_saida") for i in self.ficheiros
                               if self.ficheiros[i].get("pasta_saida")]
                        if sel:
                            abrir_pasta(os.path.dirname(sel[-1]))
        except queue.Empty:
            pass
        self.after(150, self._ler_fila)

    def _analise_sel(self):
        """Cria/atualiza a análise Excel das empresas/anos dos ficheiros selecionados."""
        itens = list(self.tree.selection()) or list(self.tree.get_children())
        feitos = set()
        for i in itens:
            info = self.ficheiros[i]
            h = info["header"]
            base, _ = self._destino(h, info["caminho"])
            ano = (h.get("StartDate") or "")[:4]
            chave = (base, ano)
            if chave in feitos:
                continue
            feitos.add(chave)
            if not os.path.isdir(os.path.join(base, "_dados")):
                self._escrever_log(f"Sem dados para Power Query em {base}. Converta primeiro com a opção ligada.")
                continue
            vbs, xlsx = analise_pq.gerar_vbs(base, ano, h.get("CompanyName") or h.get("TaxRegistrationNumber"))
            self._escrever_log(f"A criar/atualizar no Excel: {xlsx}")
            correr_vbs(vbs, espera=False)

    def _cancelar(self):
        if self.trabalho:
            self.cancelar.set()
            self.v_estado.set("A cancelar...")

    # ------------------------------------------------------------------ aba entidades
    def _aba_entidades(self):
        f = self.t_ent
        ttk.Label(f, text="Pasta de destino por NIF. Os SAF-T destes NIF são guardados nesta pasta "
                         "(uma subpasta por mês). As entidades novas são acrescentadas automaticamente.",
                  foreground="#444").pack(anchor="w", padx=6, pady=6)
        fr = ttk.Frame(f)
        fr.pack(fill="both", expand=True, padx=4)
        self.tree_e = ttk.Treeview(fr, columns=("NIF", "Empresa", "Pasta"), show="headings")
        for c, w in (("NIF", 100), ("Empresa", 300), ("Pasta", 600)):
            self.tree_e.heading(c, text=c)
            self.tree_e.column(c, width=w)
        sb = ttk.Scrollbar(fr, orient="vertical", command=self.tree_e.yview)
        self.tree_e.configure(yscrollcommand=sb.set)
        self.tree_e.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree_e.bind("<Double-1>", lambda e: self._editar_ent())
        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=6)
        for txt, cmd in (("Adicionar", self._nova_ent), ("Editar", self._editar_ent),
                         ("Remover", self._remover_ent), ("Abrir pasta", self._abrir_ent)):
            ttk.Button(b, text=txt, command=cmd).pack(side="left", padx=2)
        self._encher_entidades()

    def _encher_entidades(self):
        self.tree_e.delete(*self.tree_e.get_children())
        for nif, e in sorted(self.entidades.items(), key=lambda x: (x[1].get("nome") or "").lower()):
            self.tree_e.insert("", "end", iid=nif, values=(nif, e.get("nome", ""), e.get("pasta", "")))

    def _nova_ent(self):
        d = Dialogo(self, "Nova entidade")
        if d.resultado:
            nif, nome, pasta = d.resultado
            self.entidades[nif] = {"nome": nome, "pasta": pasta}
            gravar_json(F_ENTIDADES, self.entidades)
            self._encher_entidades()

    def _editar_ent(self):
        sel = self.tree_e.selection()
        if not sel:
            return
        nif = sel[0]
        e = self.entidades.get(nif, {})
        d = Dialogo(self, "Editar entidade", nif, e.get("nome", ""), e.get("pasta", ""))
        if d.resultado:
            n2, nome, pasta = d.resultado
            if n2 != nif:
                self.entidades.pop(nif, None)
            self.entidades[n2] = {"nome": nome, "pasta": pasta}
            gravar_json(F_ENTIDADES, self.entidades)
            self._encher_entidades()

    def _remover_ent(self):
        for nif in self.tree_e.selection():
            self.entidades.pop(nif, None)
        gravar_json(F_ENTIDADES, self.entidades)
        self._encher_entidades()

    def _abrir_ent(self):
        for nif in self.tree_e.selection():
            abrir_pasta(self.entidades.get(nif, {}).get("pasta"))

    # ------------------------------------------------------------------ aba histórico
    def _aba_historico(self):
        f = self.t_hist
        cols = ("Data", "NIF", "Empresa", "Período", "Docs", "Linhas", "Anomalias", "Tempo", "Pasta")
        fr = ttk.Frame(f)
        fr.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree_h = ttk.Treeview(fr, columns=cols, show="headings")
        larg = {"Data": 120, "NIF": 90, "Empresa": 220, "Período": 150, "Docs": 70, "Linhas": 80,
                "Anomalias": 80, "Tempo": 60, "Pasta": 400}
        for c in cols:
            self.tree_h.heading(c, text=c)
            self.tree_h.column(c, width=larg[c], anchor="e" if c in ("Docs", "Linhas", "Anomalias", "Tempo")
                               else "w")
        sb = ttk.Scrollbar(fr, orient="vertical", command=self.tree_h.yview)
        self.tree_h.configure(yscrollcommand=sb.set)
        self.tree_h.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree_h.bind("<Double-1>", lambda e: self._abrir_hist())
        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=6)
        ttk.Button(b, text="Abrir pasta", command=self._abrir_hist).pack(side="left", padx=2)
        ttk.Button(b, text="Limpar histórico", command=self._limpar_hist).pack(side="left", padx=2)
        self._encher_historico()

    def _encher_historico(self):
        self.tree_h.delete(*self.tree_h.get_children())
        for n, h in enumerate(reversed(self.historico)):
            self.tree_h.insert("", "end", iid=str(n), values=(
                h.get("data"), h.get("nif"), h.get("empresa"), h.get("periodo"),
                f"{h.get('docs', 0):,}".replace(",", "."), f"{h.get('linhas', 0):,}".replace(",", "."),
                h.get("anomalias"), f"{h.get('segundos', 0)}s", h.get("pasta")))

    def _abrir_hist(self):
        for i in self.tree_h.selection():
            abrir_pasta(self.tree_h.set(i, "Pasta"))

    def _limpar_hist(self):
        if messagebox.askyesno("Histórico", "Apagar todo o histórico?"):
            self.historico = []
            gravar_json(F_HISTORICO, self.historico)
            self._encher_historico()

    # ------------------------------------------------------------------ aba atualizações
    def _aba_atualizacoes(self):
        f = self.t_upd
        ttk.Label(f, text=f"Versão instalada: {VERSAO}" + (f" ({ETIQUETA})" if ETIQUETA else ""),
                  font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=10, pady=(12, 4))
        if atualizacao.github_ligado():
            txt = (f"As atualizações vêm do GitHub ({atualizacao.github_nome()}). Ao abrir, o programa verifica se "
                   "há versão nova e só instala versões assinadas por quem publica.")
            if atualizacao.repo_privado():
                txt += " Repositório privado: na primeira vez é pedida a password geral de ativação."
        else:
            txt = "A atualização pelo GitHub não está configurada nesta instalação."
        ttk.Label(f, text=txt, foreground="#444", justify="left", wraplength=1000).pack(anchor="w", padx=10, pady=4)
        b = ttk.Frame(f)
        b.pack(fill="x", padx=10, pady=6)
        ttk.Button(b, text="Verificar agora", command=lambda: self._verificar_upd(False)).pack(side="left", padx=2)
        if atualizacao.repo_privado():
            ttk.Button(b, text="Introduzir password de ativação",
                       command=lambda: self._ativar(True)).pack(side="left", padx=8)
        ttk.Label(f, textvariable=self.v_upd, foreground="#225").pack(anchor="w", padx=10, pady=8)

        lf = ttk.LabelFrame(f, text="Alternativa sem internet: pasta partilhada (opcional)")
        lf.pack(fill="x", padx=10, pady=12)
        fr = ttk.Frame(lf)
        fr.pack(fill="x", padx=6, pady=6)
        ttk.Entry(fr, textvariable=self.v_origem, width=70).pack(side="left")
        ttk.Button(fr, text="Procurar", command=self._procurar_origem).pack(side="left", padx=4)
        ttk.Button(fr, text="Gravar", command=self._gravar_config).pack(side="left", padx=2)
        ttk.Button(fr, text="Publicar esta versão na pasta", command=self._publicar).pack(side="left", padx=8)

    def _procurar_origem(self):
        p = filedialog.askdirectory(title="Pasta de atualizações")
        if p:
            self.v_origem.set(os.path.normpath(p))
            self._gravar_config()

    def _ativar(self, forcar=False):
        """Pede a password geral (uma vez por computador). Devolve True se as atualizações ficam ativas."""
        if not atualizacao.repo_privado():
            return True
        if not forcar and atualizacao.token_disponivel():
            return True
        while True:
            pw = simpledialog.askstring(
                "Ativar atualizações",
                "Password de ativação das atualizações\n(é a mesma para todos; peça-a ao responsável):",
                show="*", parent=self)
            if not pw:
                self.v_upd.set("Atualizações por ativar: falta a password de ativação.")
                return False
            if atualizacao.ativar(pw):
                self.v_upd.set("Atualizações ativadas neste computador.")
                return True
            messagebox.showerror("Ativar atualizações", "Password errada.", parent=self)

    def _verificar_upd(self, silencioso=True):
        origem = self.v_origem.get().strip()
        if not atualizacao.github_ligado() and not origem:
            if not silencioso:
                self.v_upd.set("Atualizações não configuradas.")
            return
        if atualizacao.github_ligado() and not self._ativar():
            return

        def tarefa():
            try:
                if atualizacao.github_ligado():
                    m = atualizacao.verificar_github(VERSAO)
                    r = ("github", m["versao"], m.get("etiqueta", ""), m) if m else None
                else:
                    x = atualizacao.verificar(origem, VERSAO)
                    r = ("pasta", x[0], x[1], x[2]) if x else None
                self.fila.put(("upd", r, None, silencioso))
            except Exception as e:
                self.fila.put(("upd", None, str(e), silencioso))
        threading.Thread(target=tarefa, daemon=True).start()

    def _resultado_upd(self, r, erro, silencioso):
        if erro:
            self.v_upd.set(f"Não foi possível verificar: {erro}")
            if not silencioso:
                messagebox.showwarning("Atualizações", erro)
            return
        if not r:
            self.v_upd.set(f"Versão {VERSAO}: não há versão mais recente (ou sem ligação).")
            if not silencioso:
                messagebox.showinfo("Atualizações", f"Não há versão mais recente do que a {VERSAO}.")
            return
        fonte, v, etq, dados = r
        self.v_upd.set(f"Disponível a versão {v}" + (f" ({etq})" if etq else ""))
        if self.trabalho:
            return
        if not messagebox.askyesno("Atualização disponível",
                                   f"Está disponível a versão {v}" + (f" ({etq})" if etq else "") +
                                   f".\nTem a versão {VERSAO}.\n\nAtualizar agora? O programa reinicia sozinho."):
            return
        try:
            self.config(cursor="watch")
            self.update()
            if fonte == "github":
                atualizacao.instalar_github(dados, PASTA_APP, log=self._escrever_log)
            else:
                atualizacao.aplicar(dados, PASTA_APP, log=self._escrever_log)
        except Exception as e:
            self.config(cursor="")
            messagebox.showerror("Atualização", f"Não foi possível atualizar:\n{e}")
            return
        self._gravar_config()
        atualizacao.reiniciar(PASTA_APP)
        self.destroy()

    def _publicar(self):
        origem = self.v_origem.get().strip()
        if not origem:
            messagebox.showwarning("Publicar", "Indique primeiro a pasta de atualizações.")
            return
        if not messagebox.askyesno("Publicar", f"Copiar a versão {VERSAO} deste computador para a pasta partilhada?"):
            return
        try:
            destino = atualizacao.publicar(PASTA_APP, origem)
        except Exception as e:
            messagebox.showerror("Publicar", str(e))
            return
        self.v_upd.set(f"Versão {VERSAO} publicada em {destino}")
        self._gravar_config()

    # ------------------------------------------------------------------
    def _gravar_config(self):
        try:
            linhas = int(self.v_linhas.get())
        except (tk.TclError, ValueError):
            linhas = core.LINHAS_POR_FICHEIRO
        gravar_json(F_CONFIG, {"pasta_alternativa": self.v_alt.get(), "linhas": linhas,
                               "gerar_linhas": self.v_gerar_linhas.get(), "anual": self.v_anual.get(),
                               "abrir": self.v_abrir.get(), "subpasta_empresa": self.v_subpasta.get(),
                               "power_query": self.v_pq.get(), "power_query_no_fim": self.v_pq_abrir.get(),
                               "origem_atualizacao": self.v_origem.get().strip()})

    def _fechar(self):
        if self.trabalho and not messagebox.askyesno("Sair", "Há uma conversão em curso. Sair mesmo assim?"):
            return
        self.cancelar.set()
        self._gravar_config()
        self.destroy()


def _serial(r):
    """Resultado -> JSON (as chaves de tuplo passam a texto)."""
    return {"pasta": r["pasta"], "header": {k: v for k, v in r["header"].items() if isinstance(v, str)},
            "n_docs": r["n_docs"], "n_linhas": r["n_linhas"], "por_tipo": r["por_tipo"],
            "por_taxa": [[list(k), v] for k, v in r["por_taxa"].items()],
            "por_motivo": [[list(k), v] for k, v in r["por_motivo"].items()],
            "anomalias": r["anomalias"], "segundos": r["segundos"]}


def _desserial(x):
    x = dict(x)
    x["por_taxa"] = {tuple(k): v for k, v in x["por_taxa"]}
    x["por_motivo"] = {tuple(k): v for k, v in x["por_motivo"]}
    return x


if __name__ == "__main__":
    multiprocessing.freeze_support()
    App().mainloop()
