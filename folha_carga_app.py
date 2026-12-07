"""
Folha de Carga - janela para gerar a folha (Produto | Quantidade) a partir do
PDF "Relatório de produtos - Pré-Venda" do sistema.

Uso normal: abrir o programa, escolher o PDF do dia e clicar em "Gerar folha".
A aba "Histórico" mostra as folhas já geradas (do "Histórico de cargas.xlsx").
A aba "Vasilhames" mostra e edita a lista do vasilhames.csv.
A aba "Pasta compartilhada" liga o programa a uma pasta da rede/OneDrive, para o
escritório todo usar as mesmas folhas, histórico, vasilhames e produtos.
A aba "Produtos" mostra o cadastro e guarda ajustes (novo, alterado, excluído) no
cadastro_ajustes.csv, que vale por cima da planilha do sistema.
Atalho: arrastar o PDF em cima do ícone do programa (.exe) já abre e gera.

Este arquivo precisa estar na mesma pasta do gerar_folha_carga.py
(o criar_exe.bat junta os dois em um único FolhaDeCarga.exe).
"""

import json
import os
import shutil
import subprocess
import sys
import traceback
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import gerar_folha_carga as core

ORDENS = {
    "Mapa atual (separado por seções)": "mapa",
    "Maior volume primeiro (2L, 1L, 600ML...)": "volume",
    "Ordem do sistema (a do PDF)": "sistema",
    "Alfabética": "alfabetica",
}


# Configuração (último cadastro e ordem escolhida) fica em %APPDATA%\FolhaDeCarga.
def caminho_config():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    pasta = os.path.join(base, "FolhaDeCarga")
    try:
        os.makedirs(pasta, exist_ok=True)
    except OSError:
        pasta = os.path.expanduser("~")
    return os.path.join(pasta, "config.json")


def le_config():
    try:
        with open(caminho_config(), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def salva_config(cfg):
    try:
        with open(caminho_config(), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except OSError:
        pass


def abre_no_sistema(caminho):
    try:
        if sys.platform.startswith("win"):
            os.startfile(caminho)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", caminho])
        else:
            subprocess.Popen(["xdg-open", caminho])
    except Exception as e:
        messagebox.showerror("Não consegui abrir", str(e))


def texto_detalhes(r):
    """Texto de apoio mostrado embaixo do resultado."""
    L = []
    L.append(f"Itens lidos do PDF: {r['n_itens_pdf']}")
    L.append(f"Linhas na folha: {r['n_linhas']}  ({r['por_pagina']} por página, frente e verso)")
    L.append(f"Soma das quantidades: {r['soma']:g}")
    if r["total_pdf"] is not None:
        L.append(f"Total do rodapé do sistema: {r['total_pdf']:g}")
    if r["renomeado"]:
        L.append("")
        L.append("O arquivo do dia estava aberto no Excel, então salvei com outro nome.")
    if r["nao_cadastrados"]:
        L.append("")
        L.append("ATENÇÃO - produtos que NÃO estão no cadastro (troque por um cadastro mais novo")
        L.append("ou adicione na aba Produtos, com a referência abaixo):")
        if r.get("nao_cadastrados_ref"):
            L += [f"  - ref. {ref}: {n}" for ref, n in r["nao_cadastrados_ref"]]
        else:
            L += [f"  - {n}" for n in r["nao_cadastrados"]]
    if r["sem_tipo"]:
        L.append("")
        L.append("ATENÇÃO - embalagem não reconhecida (aparece com '?' na folha):")
        L += [f"  - {n}" for n in r["sem_tipo"]]
    if r.get("sem_mapa"):
        L.append("")
        L.append("ATENÇÃO: não achei o mapa_ordem.csv; separei pelas seções, mas sem a ordem do mapa.")
    if r.get("fora_do_mapa"):
        L.append("")
        L.append("Itens que NÃO estão no mapa atual (ganharam uma linha no fim da seção, em itálico):")
        L += [f"  - {n}" for n in r["fora_do_mapa"]]
    if r["fonte_pequena"]:
        L.append("")
        L.append("ATENÇÃO: muitos itens; com a fonte 10 a folha não cabe em uma folha frente e verso (vai para 3 páginas).")
    if r.get("vasilhames"):
        L.append("")
    for v in r.get("vasilhames") or []:
        produto, qtd = core.texto_vasilhame(v)
        L.append(f"{produto}: {qtd}")
        if v["sem_tamanho"]:
            L.append(f"ATENÇÃO - {v['nome']} sem tamanho de caixa no cadastro (não entrou nas garrafas):")
            L += [f"  - {n}" for n in v["sem_tamanho"]]
    if r.get("sem_vasilhames_csv"):
        L.append("")
        L.append("ATENÇÃO: não achei o vasilhames.csv; a folha saiu sem o bloco de vasilhames.")
    if r.get("ret_sem_vasilhame"):
        L.append("")
        L.append("ATENÇÃO - parecem retornáveis mas NÃO estão no vasilhames.csv (o casco não entrou na conta):")
        L += [f"  - {n}" for n in r["ret_sem_vasilhame"]]
        L.append("  Cadastre na aba Vasilhames (botão Adicionar). Se não voltar casco, deixe o vasilhame vazio.")
    if r.get("aviso_historico"):
        L.append("")
        L.append("ATENÇÃO: " + r["aviso_historico"])
    L.append("")
    L.append(f"Arquivo: {r['saida']}")
    if r.get("ajustes_cadastro"):
        L.append(f"Usando {r['ajustes_cadastro']} mudança(s) do cadastro feitas na aba Produtos.")
    if r.get("historico"):
        L.append(f"Anotado no histórico: {r['historico']}")
    return "\n".join(L)


def imprime_no_windows(caminho):
    """Manda a planilha para a impressora padrão do Windows, do mesmo jeito que o
    'Imprimir' do botão direito do mouse: o Excel abre, imprime e fecha sozinho, usando
    a área de impressão, a quebra de página e o cabeçalho que a folha já tem.
    Devolve None se mandou, ou o texto do erro."""
    if sys.platform != "win32":
        return "A impressão direta só funciona no Windows. Use 'Abrir planilha' e imprima pelo Excel."
    try:
        os.startfile(caminho, "print")
    except OSError as e:
        return f"O Windows não conseguiu imprimir ({e}). Use 'Abrir planilha' e imprima pelo Excel."
    return None


def texto_hist(v):
    """Valor de uma célula do histórico como texto para a tabela da aba Histórico."""
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%d/%m/%Y %H:%M")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


# --------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self, pdf_inicial=None):
        super().__init__()
        self.title("Folha de Carga")
        self.minsize(860, 600)
        self.cfg = le_config()
        self.resultado = None

        self.var_pdf = tk.StringVar(value="")
        self.var_cad = tk.StringVar(value=self.cfg.get("cadastro", ""))
        ordem_salva = self.cfg.get("ordem_v2", "mapa")
        nome_ordem = next((k for k, v in ORDENS.items() if v == ordem_salva), list(ORDENS)[0])
        self.var_ordem = tk.StringVar(value=nome_ordem)
        # Todas as folhas (e o histórico) ficam numa pasta só: Documentos\Folhas de Carga,
        # ou a que for escolhida em "Trocar pasta...".
        self.var_pasta_hist = tk.StringVar(value=self.cfg.get("pasta_folhas") or core.pasta_folhas_padrao())
        self.btns_trocar_pasta = []
        comp = self.cfg.get("pasta_compartilhada")
        if comp:
            core.definir_pasta_dados(comp)
            self.var_pasta_hist.set(os.path.join(comp, core.SUBPASTA_FOLHAS))
            cad_comp = core.acha_cadastro_compartilhado() if os.path.isdir(comp) else None
            if cad_comp:
                self.var_cad.set(cad_comp)

        self._monta()
        self._atualiza_tela_compartilhada()
        if comp and not os.path.isdir(comp):
            self.after(300, self._avisa_compartilhada_fora)
        if pdf_inicial and os.path.exists(pdf_inicial):
            self.var_pdf.set(pdf_inicial)
            self.after(200, self.gerar)

    def _monta(self):
        self.abas = ttk.Notebook(self)
        self.abas.pack(fill="both", expand=True, padx=8, pady=8)
        quadro = ttk.Frame(self.abas)
        self.abas.add(quadro, text="  Gerar folha  ")
        self.aba_hist = ttk.Frame(self.abas)
        self.abas.add(self.aba_hist, text="  Histórico  ")
        self.aba_vas = ttk.Frame(self.abas)
        self.abas.add(self.aba_vas, text="  Vasilhames  ")
        self.aba_prod = ttk.Frame(self.abas)
        self.abas.add(self.aba_prod, text="  Produtos  ")
        self.aba_comp = ttk.Frame(self.abas)
        self.abas.add(self.aba_comp, text="  Pasta compartilhada  ")
        self._monta_gerar(quadro)
        self._monta_historico(self.aba_hist)
        self._monta_vasilhames(self.aba_vas)
        self._monta_produtos(self.aba_prod)
        self._monta_compartilhada(self.aba_comp)
        # Ao abrir a aba Histórico ou Vasilhames, a lista é lida de novo do arquivo.
        self.abas.bind("<<NotebookTabChanged>>", self._mudou_aba)

    def _monta_gerar(self, quadro):
        pad = {"padx": 12, "pady": 4}
        quadro.columnconfigure(1, weight=1)

        ttk.Label(quadro, text="1. PDF do dia (do sistema)", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", **pad
        )
        ttk.Entry(quadro, textvariable=self.var_pdf, state="readonly").grid(
            row=1, column=0, columnspan=2, sticky="ew", **pad
        )
        ttk.Button(quadro, text="Escolher PDF...", command=self.escolhe_pdf).grid(
            row=1, column=2, sticky="e", **pad
        )

        ttk.Label(quadro, text="2. Cadastro de produtos (.xlsx)", font=("Segoe UI", 10, "bold")).grid(
            row=2, column=0, columnspan=3, sticky="w", **pad
        )
        ttk.Entry(quadro, textvariable=self.var_cad, state="readonly").grid(
            row=3, column=0, columnspan=2, sticky="ew", **pad
        )
        ttk.Button(quadro, text="Trocar cadastro...", command=self.escolhe_cadastro).grid(
            row=3, column=2, sticky="e", **pad
        )

        ttk.Label(quadro, text="3. Ordem das linhas", font=("Segoe UI", 10, "bold")).grid(
            row=4, column=0, columnspan=3, sticky="w", **pad
        )
        ttk.Combobox(
            quadro, textvariable=self.var_ordem, values=list(ORDENS), state="readonly"
        ).grid(row=5, column=0, columnspan=3, sticky="ew", **pad)

        ttk.Label(quadro, text="4. Pasta onde as folhas ficam guardadas", font=("Segoe UI", 10, "bold")).grid(
            row=6, column=0, columnspan=3, sticky="w", **pad
        )
        ttk.Entry(quadro, textvariable=self.var_pasta_hist, state="readonly").grid(
            row=7, column=0, columnspan=2, sticky="ew", **pad
        )
        b = ttk.Button(quadro, text="Trocar pasta...", command=self.escolhe_pasta_hist)
        b.grid(row=7, column=2, sticky="e", **pad)
        self.btns_trocar_pasta.append(b)

        self.btn_gerar = ttk.Button(quadro, text="GERAR FOLHA", command=self.gerar)
        self.btn_gerar.grid(row=8, column=0, columnspan=3, sticky="ew", padx=12, pady=(14, 6), ipady=8)

        self.lbl_status = tk.Label(quadro, text="", font=("Segoe UI", 13, "bold"), anchor="w")
        self.lbl_status.grid(row=9, column=0, columnspan=3, sticky="ew", padx=12, pady=(6, 2))

        self.txt = tk.Text(quadro, height=12, wrap="word", font=("Consolas", 9), state="disabled")
        self.txt.grid(row=10, column=0, columnspan=3, sticky="nsew", padx=12, pady=4)
        quadro.rowconfigure(10, weight=1)

        barra = ttk.Frame(quadro)
        barra.grid(row=11, column=0, columnspan=3, sticky="ew", padx=12, pady=(4, 8))
        self.btn_imprimir = ttk.Button(barra, text="Imprimir", command=self.imprimir, state="disabled")
        self.btn_imprimir.pack(side="left")
        self.btn_abrir = ttk.Button(barra, text="Abrir planilha", command=self.abrir_planilha, state="disabled")
        self.btn_abrir.pack(side="left", padx=(8, 0))
        self.btn_pasta = ttk.Button(barra, text="Abrir pasta", command=self.abrir_pasta, state="disabled")
        self.btn_pasta.pack(side="left", padx=8)

    # ----------------------------------------------------------------------
    # Aba Histórico: lista das folhas geradas, lida do "Histórico de cargas.xlsx"
    # da pasta das folhas (a pasta da última folha gerada, ou a escolhida aqui).
    # (coluna do histórico, título na tela, largura, alinhamento)
    COLUNAS_HIST = [
        ("Gerado em", "Gerado em", 140, "center"),
        ("Data do mapa", "Data do mapa", 110, "center"),
        ("Mapa", "Mapa", 180, "w"),
        ("Linhas na folha", "Linhas", 65, "center"),
        ("Volumes", "Volumes", 80, "center"),
        ("Total do sistema", "Sistema", 80, "center"),
        ("Conferência", "Conferência", 110, "center"),
        ("Comentário", "Comentário", 260, "w"),
    ]

    def _monta_historico(self, aba):
        topo = ttk.Frame(aba)
        topo.pack(fill="x", padx=12, pady=(10, 4))
        ttk.Label(topo, text="Pasta das folhas:", font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Entry(topo, textvariable=self.var_pasta_hist, state="readonly").pack(
            side="left", fill="x", expand=True, padx=8
        )
        b = ttk.Button(topo, text="Trocar pasta...", command=self.escolhe_pasta_hist)
        b.pack(side="left")
        self.btns_trocar_pasta.append(b)

        self.lbl_hist = tk.Label(aba, text="", font=("Segoe UI", 10), anchor="w")
        self.lbl_hist.pack(fill="x", padx=12, pady=(4, 2))

        meio = ttk.Frame(aba)
        meio.pack(fill="both", expand=True, padx=12, pady=4)
        nomes = [c[0] for c in self.COLUNAS_HIST]
        self.tabela = ttk.Treeview(meio, columns=nomes, show="headings", selectmode="browse")
        for nome, titulo, largura, alinha in self.COLUNAS_HIST:
            self.tabela.heading(nome, text=titulo)
            self.tabela.column(nome, width=largura, anchor=alinha, stretch=(nome in ("Mapa", "Comentário")))
        self.tabela.tag_configure("nao_bateu", foreground="#b00020")
        self.tabela.tag_configure("sem_arquivo", foreground="#888888")
        rolagem = ttk.Scrollbar(meio, orient="vertical", command=self.tabela.yview)
        self.tabela.configure(yscrollcommand=rolagem.set)
        self.tabela.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")
        self.tabela.bind("<Double-1>", self._duplo_clique_hist)
        self.tabela.bind("<<TreeviewSelect>>", lambda e: self._mostra_comentario())

        # Comentário da folha selecionada (fica salvo no Histórico de cargas.xlsx).
        caixa = ttk.LabelFrame(aba, text=" Comentário da folha selecionada ")
        caixa.pack(fill="x", padx=12, pady=(4, 0))
        self.lbl_com = ttk.Label(caixa, text="Selecione uma folha na lista.", foreground="#666666")
        self.lbl_com.pack(fill="x", padx=8, pady=(4, 0))
        linha_com = ttk.Frame(caixa)
        linha_com.pack(fill="x", padx=8, pady=6)
        self.txt_com = tk.Text(linha_com, height=3, wrap="word", font=("Segoe UI", 10), state="disabled")
        self.txt_com.pack(side="left", fill="x", expand=True)
        self.btn_com = ttk.Button(linha_com, text="Salvar\ncomentário", command=self.salva_comentario, state="disabled")
        self.btn_com.pack(side="left", padx=(8, 0), fill="y")
        self.txt_com.bind("<Control-Return>", lambda e: (self.salva_comentario(), "break")[1])
        self.folha_com = None  # folha cujo comentário está na caixa

        barra = ttk.Frame(aba)
        barra.pack(fill="x", padx=12, pady=(4, 8))
        ttk.Button(barra, text="Abrir folha selecionada", command=self.abrir_folha_hist).pack(side="left")
        ttk.Button(barra, text="Abrir histórico no Excel", command=self.abrir_planilha_hist).pack(
            side="left", padx=8
        )
        ttk.Button(barra, text="Atualizar", command=self.carrega_historico).pack(side="right")
        ttk.Button(barra, text="Abrir pasta das folhas", command=self.abrir_pasta_hist).pack(side="right", padx=8)
        self.folhas_hist = {}

    def _mudou_aba(self, _evento=None):
        if self.abas.select() != str(self.aba_hist):
            self._pergunta_salvar_comentario()
        if self.abas.select() == str(self.aba_hist):
            self.carrega_historico()
        elif self.abas.select() == str(self.aba_vas):
            self.carrega_vasilhames()
        elif self.abas.select() == str(self.aba_prod):
            self.carrega_produtos()

    def escolhe_pasta_hist(self):
        p = filedialog.askdirectory(
            title="Escolha a pasta onde as folhas de carga ficam guardadas",
            initialdir=self.var_pasta_hist.get() if os.path.isdir(self.var_pasta_hist.get()) else None,
        )
        if p:
            self._usa_pasta_hist(p)
            self.carrega_historico()

    def _usa_pasta_hist(self, pasta):
        pasta = os.path.normpath(pasta)
        self.var_pasta_hist.set(pasta)
        if self.cfg.get("pasta_compartilhada"):
            return
        if self.cfg.get("pasta_folhas") != pasta:
            self.cfg["pasta_folhas"] = pasta
            salva_config(self.cfg)

    def carrega_historico(self, linha_selecionar=None):
        self._pergunta_salvar_comentario()
        self.tabela.delete(*self.tabela.get_children())
        self.folhas_hist = {}
        self.folha_com = None
        self._mostra_comentario()
        pasta = self.var_pasta_hist.get()
        if not pasta:
            self.lbl_hist.config(
                text="Gere uma folha ou clique em 'Trocar pasta...' para ver o histórico.", fg="#444444"
            )
            return
        try:
            folhas = core.le_historico(pasta)
        except Exception as e:
            self.lbl_hist.config(text=f"Não consegui ler o histórico: {e}", fg="#b00020")
            return
        if not folhas:
            self.lbl_hist.config(text="Ainda não há folhas no histórico desta pasta.", fg="#444444")
            return
        for f in folhas:
            valores = [" / ".join(texto_hist(f.get(c[0])).split("\n")) for c in self.COLUNAS_HIST]
            tags = []
            if f.get("Conferência") == "NÃO BATEU":
                tags.append("nao_bateu")
            if not (f["caminho"] and os.path.exists(f["caminho"])):
                tags.append("sem_arquivo")
            item = self.tabela.insert("", "end", values=valores, tags=tags)
            self.folhas_hist[item] = f
        # Ordem cronológica: a folha mais nova fica no fim; já deixa ela à vista e selecionada
        # (ou a folha cujo comentário acabou de ser salvo).
        ultimo = self.tabela.get_children()[-1]
        for item, f in self.folhas_hist.items():
            if f.get("linha") == linha_selecionar:
                ultimo = item
        self.tabela.see(ultimo)
        self.tabela.selection_set(ultimo)
        nao_bateu = sum(1 for f in folhas if f.get("Conferência") == "NÃO BATEU")
        texto = (
            f"{len(folhas)} folha(s) no histórico. Dois cliques numa linha abrem a folha "
            "(na coluna Comentário, vão para o comentário)."
        )
        if nao_bateu:
            texto += f"  {nao_bateu} não bateu com o sistema (em vermelho)."
        self.lbl_hist.config(text=texto, fg="#b00020" if nao_bateu else "#1b7a2b")

    def abrir_pasta_hist(self):
        pasta = self.var_pasta_hist.get()
        if pasta:
            os.makedirs(pasta, exist_ok=True)
            abre_no_sistema(pasta)

    def _duplo_clique_hist(self, evento):
        if self.tabela.identify_column(evento.x) == f"#{len(self.COLUNAS_HIST)}":
            self.txt_com.focus_set()
        else:
            self.abrir_folha_hist()

    def _texto_caixa_com(self):
        return self.txt_com.get("1.0", "end").strip()

    def _comentario_mudou(self):
        if not self.folha_com:
            return False
        return self._texto_caixa_com() != texto_hist(self.folha_com.get("Comentário")).strip()

    def _pergunta_salvar_comentario(self):
        if self._comentario_mudou() and messagebox.askyesno(
            "Comentário", f"Salvar o comentário da folha '{self.folha_com.get('Mapa')}'?"
        ):
            self.salva_comentario(recarregar=False)

    def _mostra_comentario(self):
        sel = self.tabela.selection()
        f = self.folhas_hist.get(sel[0]) if sel else None
        if f is self.folha_com and f is not None:
            return
        self._pergunta_salvar_comentario()
        self.folha_com = f
        self.txt_com.config(state="normal")
        self.txt_com.delete("1.0", "end")
        if f:
            self.txt_com.insert("1.0", texto_hist(f.get("Comentário")))
            self.lbl_com.config(
                text=f"{texto_hist(f.get('Mapa'))} - gerada em {texto_hist(f.get('Gerado em'))}. "
                "Escreva e clique em Salvar (ou Ctrl+Enter)."
            )
            self.btn_com.config(state="normal")
        else:
            self.txt_com.config(state="disabled")
            self.lbl_com.config(text="Selecione uma folha na lista.")
            self.btn_com.config(state="disabled")

    def salva_comentario(self, recarregar=True):
        f = self.folha_com
        if not f:
            return
        texto = self._texto_caixa_com()
        try:
            core.salva_comentario(self.var_pasta_hist.get(), f["linha"], texto_hist(f.get("Arquivo")), texto)
        except PermissionError:
            messagebox.showerror(
                "Comentário",
                "Não consegui salvar: o Histórico de cargas.xlsx está aberto no Excel. Feche e tente de novo.",
            )
            return
        except Exception as e:
            messagebox.showerror("Comentário", f"Não consegui salvar o comentário:\n\n{e}")
            return
        f["Comentário"] = texto or None
        if recarregar:
            self.folha_com = None  # já salvou: não perguntar de novo
            self.carrega_historico(linha_selecionar=f["linha"])

    def abrir_folha_hist(self):
        sel = self.tabela.selection()
        if not sel:
            messagebox.showinfo("Histórico", "Selecione uma folha na lista.")
            return
        caminho = self.folhas_hist[sel[0]]["caminho"]
        if not caminho or not os.path.exists(caminho):
            messagebox.showwarning(
                "Histórico", f"Não achei a folha:\n{caminho}\n\nEla pode ter sido apagada ou movida."
            )
            return
        abre_no_sistema(caminho)

    def abrir_planilha_hist(self):
        pasta = self.var_pasta_hist.get()
        caminho = os.path.join(pasta, core.NOME_HISTORICO) if pasta else ""
        if not caminho or not os.path.exists(caminho):
            messagebox.showinfo("Histórico", "Ainda não há histórico nesta pasta.")
            return
        abre_no_sistema(caminho)

    # ----------------------------------------------------------------------
    # Aba Vasilhames: a lista do vasilhames.csv (que produto volta em que vasilhame).
    # Cada mudança é gravada na hora no vasilhames.csv ao lado do programa e já vale
    # para a próxima folha gerada.
    TODOS = "Todos os vasilhames"
    SEM_VAS = "(sem vasilhame)"

    def _monta_vasilhames(self, aba):
        topo = ttk.Frame(aba)
        topo.pack(fill="x", padx=12, pady=(10, 4))
        ttk.Label(topo, text="Procurar:", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.var_busca_vas = tk.StringVar()
        busca = ttk.Entry(topo, textvariable=self.var_busca_vas, width=30)
        busca.pack(side="left", padx=(6, 12))
        self.var_busca_vas.trace_add("write", lambda *_: self.mostra_vasilhames())
        ttk.Label(topo, text="Vasilhame:", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.var_filtro_vas = tk.StringVar(value=self.TODOS)
        self.cmb_filtro_vas = ttk.Combobox(topo, textvariable=self.var_filtro_vas, state="readonly", width=28)
        self.cmb_filtro_vas.pack(side="left", padx=6)
        self.cmb_filtro_vas.bind("<<ComboboxSelected>>", lambda e: self.mostra_vasilhames())
        ttk.Button(topo, text="Limpar filtro", command=self._limpa_filtro_vas).pack(side="left", padx=6)

        self.lbl_vas = tk.Label(aba, text="", font=("Segoe UI", 10), anchor="w", justify="left")
        self.lbl_vas.pack(fill="x", padx=12, pady=(4, 2))
        self.lbl_vas.bind("<Configure>", lambda e: self.lbl_vas.config(wraplength=max(200, e.width - 10)))

        meio = ttk.Frame(aba)
        meio.pack(fill="both", expand=True, padx=12, pady=4)
        self.tabela_vas = ttk.Treeview(
            meio, columns=("produto", "vasilhame", "casco"), show="headings", selectmode="extended"
        )
        for col, titulo, largura, alinha, estica in (
            ("produto", "Produto (nome como no cadastro, sem a embalagem)", 380, "w", True),
            ("vasilhame", "Vasilhame", 200, "w", False),
            ("casco", "Garrafas por casco", 130, "center", False),
        ):
            self.tabela_vas.heading(col, text=titulo)
            self.tabela_vas.column(col, width=largura, anchor=alinha, stretch=estica)
        self.tabela_vas.tag_configure("sem_vas", foreground="#888888")
        rolagem = ttk.Scrollbar(meio, orient="vertical", command=self.tabela_vas.yview)
        self.tabela_vas.configure(yscrollcommand=rolagem.set)
        self.tabela_vas.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")
        self.tabela_vas.bind("<Double-1>", lambda e: self.edita_vasilhame())
        self.tabela_vas.bind("<Delete>", lambda e: self.exclui_vasilhame())

        barra = ttk.Frame(aba)
        barra.pack(fill="x", padx=12, pady=(4, 8))
        ttk.Button(barra, text="Adicionar...", command=self.adiciona_vasilhame).pack(side="left")
        ttk.Button(barra, text="Editar...", command=self.edita_vasilhame).pack(side="left", padx=8)
        ttk.Button(barra, text="Excluir", command=self.exclui_vasilhame).pack(side="left")
        ttk.Button(barra, text="Atualizar", command=self.carrega_vasilhames).pack(side="right")
        ttk.Button(barra, text="Abrir pasta do arquivo", command=self._abre_pasta_vas).pack(
            side="right", padx=8
        )
        self.linhas_vas = []
        self.marca_vas = None
        self.item_vas = {}
        self.produtos_cadastro = None

    def _limpa_filtro_vas(self):
        self.var_busca_vas.set("")
        self.var_filtro_vas.set(self.TODOS)
        self.mostra_vasilhames()

    def _abre_pasta_vas(self):
        abre_no_sistema(os.path.dirname(core.caminho_vasilhames_editavel()))

    def carrega_vasilhames(self):
        caminho = core.acha_vasilhames_csv()
        # Data do arquivo editável quando a lista foi lida: ao gravar, se mudou, outra
        # pessoa (na pasta compartilhada) mexeu nele no meio tempo.
        self.marca_vas = core.marca_arquivo(core.caminho_vasilhames_editavel())
        self.linhas_vas = []
        if caminho:
            try:
                self.linhas_vas = core.le_linhas_vasilhames(caminho)
            except Exception as e:
                self.lbl_vas.config(text=f"Não consegui ler o {caminho}: {e}", fg="#b00020")
                self.tabela_vas.delete(*self.tabela_vas.get_children())
                return
        self.mostra_vasilhames()

    def _nomes_vasilhames(self):
        nomes = []
        for r in self.linhas_vas:
            if r["vasilhame"] and r["vasilhame"] not in nomes:
                nomes.append(r["vasilhame"])
        return nomes

    def _casco_de(self, nome):
        return next((r["garrafas_por_casco"] for r in self.linhas_vas if r["vasilhame"] == nome), "")

    def mostra_vasilhames(self):
        nomes = self._nomes_vasilhames()
        self.cmb_filtro_vas.config(values=[self.TODOS] + nomes + [self.SEM_VAS])
        filtro = self.var_filtro_vas.get()
        if filtro not in (self.TODOS, self.SEM_VAS) and filtro not in nomes:
            filtro = self.TODOS
            self.var_filtro_vas.set(filtro)
        busca = core._sem_acento(self.var_busca_vas.get().upper()).split()
        sel_antes = {id(self.item_vas[i]) for i in self.tabela_vas.selection() if i in self.item_vas}

        self.tabela_vas.delete(*self.tabela_vas.get_children())
        self.item_vas = {}
        mostrados = 0
        for r in self.linhas_vas:
            if filtro == self.SEM_VAS and r["vasilhame"]:
                continue
            if filtro not in (self.TODOS, self.SEM_VAS) and r["vasilhame"] != filtro:
                continue
            texto = core._sem_acento(f"{r['produto']} {r['vasilhame']}".upper())
            if any(p not in texto for p in busca):
                continue
            vas = r["vasilhame"] or self.SEM_VAS
            casco = r["garrafas_por_casco"] if r["vasilhame"] else "-"
            item = self.tabela_vas.insert(
                "", "end", values=(r["produto"], vas, casco), tags=() if r["vasilhame"] else ("sem_vas",)
            )
            self.item_vas[item] = r
            if id(r) in sel_antes:
                self.tabela_vas.selection_add(item)
            mostrados += 1

        resumo = ", ".join(f"{n} ({self._casco_de(n)})" for n in nomes)
        texto = (
            f"{len(self.linhas_vas)} produto(s) em {len(nomes)} vasilhame(s). Mostrando {mostrados}. "
            f"Dois cliques num produto para editar.\nVasilhames (garrafas por casco), na ordem da folha: "
            f"{resumo or 'nenhum'}"
        )
        self.lbl_vas.config(text=texto, fg="#444444")

    def _selecionados_vas(self):
        return [self.item_vas[i] for i in self.tabela_vas.selection() if i in self.item_vas]

    def _grava_vasilhames(self, linhas):
        """Grava e recarrega. Devolve True se gravou."""
        caminho = core.caminho_vasilhames_editavel()
        try:
            core.salva_vasilhames(caminho, linhas, self.marca_vas)
        except core.ArquivoMudou as e:
            messagebox.showwarning("Vasilhames", str(e))
            self.carrega_vasilhames()
            return False
        except PermissionError:
            messagebox.showerror(
                "Vasilhames",
                f"Não consegui gravar:\n{caminho}\n\nSe ele estiver aberto no Excel, feche e tente de "
                "novo. Se o programa estiver numa pasta protegida, copie o FolhaDeCarga.exe para outra "
                "pasta (ex.: Documentos).",
            )
            return False
        except (RuntimeError, OSError) as e:
            messagebox.showerror("Vasilhames", f"Não gravei nada:\n\n{e}")
            return False
        self.marca_vas = core.marca_arquivo(caminho)
        self.linhas_vas = core.le_linhas_vasilhames(caminho)
        self.mostra_vasilhames()
        return True

    def _produtos_do_cadastro(self):
        """Nomes dos produtos do cadastro (sem a embalagem), para sugerir na hora de adicionar."""
        cad = self._cadastro_atual()
        if self.produtos_cadastro is not None and self.produtos_cadastro[0] == cad:
            return self.produtos_cadastro[1]
        nomes = []
        if cad and os.path.exists(cad):
            try:
                por_ref, _ = core.le_cadastro(cad, core.le_ajustes_cadastro())
                vistos = set()
                for base, _tipo, _arr in por_ref.values():
                    k = core._chave_vasilhame(base)
                    if k not in vistos:
                        vistos.add(k)
                        nomes.append(" ".join(base.split()))
                nomes.sort()
            except Exception:
                nomes = []
        self.produtos_cadastro = (cad, nomes)
        return nomes

    def adiciona_vasilhame(self):
        self.carrega_vasilhames()
        filtro = self.var_filtro_vas.get()
        vas = filtro if filtro not in (self.TODOS, self.SEM_VAS) else ""
        nova = self._janela_vasilhame(
            "Adicionar produto", {"produto": "", "vasilhame": vas, "garrafas_por_casco": self._casco_de(vas)}
        )
        if nova:
            linhas = self._aplica_casco(self.linhas_vas, nova)
            if linhas is not None and self._grava_vasilhames(core.insere_linha_vasilhame(linhas, nova)):
                self._seleciona_produto_vas(nova["produto"])

    def edita_vasilhame(self):
        sel = self._selecionados_vas()
        if len(sel) != 1:
            messagebox.showinfo("Vasilhames", "Selecione um produto da lista para editar.")
            return
        antiga = sel[0]
        nova = self._janela_vasilhame("Editar produto", dict(antiga), antiga)
        if not nova:
            return
        linhas = [dict(r) for r in self.linhas_vas]
        i = next(i for i, r in enumerate(self.linhas_vas) if r is antiga)
        if nova["vasilhame"] == antiga["vasilhame"]:
            linhas[i] = nova
        else:
            # Mudou de vasilhame: sai do grupo antigo e entra no fim do grupo novo.
            del linhas[i]
            linhas = core.insere_linha_vasilhame(linhas, nova)
        linhas = self._aplica_casco(linhas, nova)
        if linhas is not None and self._grava_vasilhames(linhas):
            self._seleciona_produto_vas(nova["produto"])

    def _aplica_casco(self, linhas, nova):
        """Se a linha muda as garrafas por casco de um vasilhame que já existe, confirma e
        muda em todas as linhas dele (todas precisam ter o mesmo número)."""
        nome, casco = nova["vasilhame"], nova["garrafas_por_casco"]
        outras = [r for r in linhas if r is not nova and r["vasilhame"] == nome and r["produto"] != nova["produto"]]
        if not nome or not outras or all(r["garrafas_por_casco"] == casco for r in outras):
            return linhas
        atual = outras[0]["garrafas_por_casco"]
        if not messagebox.askyesno(
            "Vasilhames",
            f"O vasilhame '{nome}' hoje é de {atual} garrafas por casco ({len(outras)} outro(s) "
            f"produto(s)).\n\nMudar para {casco} garrafas em todos os produtos dele?",
        ):
            return None
        return [dict(r, garrafas_por_casco=casco) if r["vasilhame"] == nome else r for r in linhas]

    def exclui_vasilhame(self):
        sel = self._selecionados_vas()
        if not sel:
            messagebox.showinfo("Vasilhames", "Selecione o(s) produto(s) que quer excluir.")
            return
        nomes = "\n".join(f"  • {r['produto']} ({r['vasilhame'] or 'sem vasilhame'})" for r in sel[:15])
        if len(sel) > 15:
            nomes += f"\n  ... e mais {len(sel) - 15}"
        if not messagebox.askyesno(
            "Excluir",
            f"Excluir {len(sel)} produto(s) da lista de vasilhames?\n\n{nomes}\n\n"
            "O vasilhame deles deixa de ser contado na folha.",
            icon="warning",
        ):
            return
        ids = {id(r) for r in sel}
        self._grava_vasilhames([r for r in self.linhas_vas if id(r) not in ids])

    def _seleciona_produto_vas(self, produto):
        k = core._chave_vasilhame(produto)
        for item, r in self.item_vas.items():
            if core._chave_vasilhame(r["produto"]) == k:
                self.tabela_vas.selection_set(item)
                self.tabela_vas.see(item)
                return

    def _janela_vasilhame(self, titulo, linha, antiga=None):
        """Janela para adicionar/editar um produto. Devolve a linha nova, ou None se cancelou."""
        jan = tk.Toplevel(self)
        jan.title(titulo)
        jan.transient(self)
        jan.resizable(False, False)
        jan.geometry(f"+{self.winfo_rootx() + 80}+{self.winfo_rooty() + 80}")
        jan.columnconfigure(1, weight=1)
        pad = {"padx": 10, "pady": 5}
        resultado = {}

        produtos = self._produtos_do_cadastro()
        ttk.Label(jan, text="Produto:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", **pad)
        var_prod = tk.StringVar(value=linha["produto"])
        cmb_prod = ttk.Combobox(jan, textvariable=var_prod, values=produtos, width=48)
        cmb_prod.grid(row=0, column=1, sticky="ew", **pad)
        dica = (
            "Escreva parte do nome e abra a lista para escolher do cadastro."
            if produtos
            else "Escreva o nome como no cadastro, sem a embalagem. Ex.: COCA COLA 2L RET"
        )
        ttk.Label(jan, text=dica, foreground="#666666").grid(row=1, column=1, sticky="w", padx=10)

        def filtra_produtos(_e=None):
            partes = core._sem_acento(var_prod.get().upper()).split()
            cmb_prod.config(
                values=[p for p in produtos if all(x in core._sem_acento(p.upper()) for x in partes)]
            )

        cmb_prod.bind("<KeyRelease>", filtra_produtos)

        ttk.Label(jan, text="Vasilhame:", font=("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w", **pad)
        var_vas = tk.StringVar(value=linha["vasilhame"])
        cmb_vas = ttk.Combobox(jan, textvariable=var_vas, values=self._nomes_vasilhames(), width=48)
        cmb_vas.grid(row=2, column=1, sticky="ew", **pad)
        ttk.Label(
            jan,
            text="Escolha um da lista ou escreva um nome novo. Vazio = o produto não tem vasilhame.",
            foreground="#666666",
        ).grid(row=3, column=1, sticky="w", padx=10)

        ttk.Label(jan, text="Garrafas por casco:", font=("Segoe UI", 10, "bold")).grid(
            row=4, column=0, sticky="w", **pad
        )
        var_casco = tk.StringVar(value=linha["garrafas_por_casco"])
        ent_casco = ttk.Entry(jan, textvariable=var_casco, width=8)
        ent_casco.grid(row=4, column=1, sticky="w", **pad)

        def escolheu_vas(_e=None):
            casco = self._casco_de(var_vas.get().strip())
            if casco:
                var_casco.set(casco)

        cmb_vas.bind("<<ComboboxSelected>>", escolheu_vas)

        def ok():
            produto = " ".join(var_prod.get().split()).upper()
            vas = " ".join(var_vas.get().split())
            casco = var_casco.get().strip()
            if not produto:
                messagebox.showwarning(titulo, "Escreva o nome do produto.", parent=jan)
                return
            k = core._chave_vasilhame(produto)
            repetido = next(
                (r for r in self.linhas_vas if r is not antiga and core._chave_vasilhame(r["produto"]) == k), None
            )
            if repetido:
                messagebox.showwarning(
                    titulo,
                    f"O produto '{repetido['produto']}' já está na lista "
                    f"({repetido['vasilhame'] or 'sem vasilhame'}). Edite a linha dele.",
                    parent=jan,
                )
                return
            if vas:
                if not casco.isdigit() or int(casco) <= 0:
                    messagebox.showwarning(
                        titulo, "Garrafas por casco precisa ser um número inteiro maior que zero.", parent=jan
                    )
                    return
                casco = str(int(casco))
            else:
                casco = ""
            if produtos and k not in {core._chave_vasilhame(p) for p in produtos}:
                if not messagebox.askyesno(
                    titulo,
                    f"Não achei '{produto}' no cadastro de produtos. Ele só é contado se o nome "
                    "for igual ao do cadastro (sem a embalagem).\n\nSalvar assim mesmo?",
                    parent=jan,
                ):
                    return
            resultado["linha"] = {"produto": produto, "vasilhame": vas, "garrafas_por_casco": casco}
            jan.destroy()

        botoes = ttk.Frame(jan)
        botoes.grid(row=5, column=0, columnspan=2, sticky="e", padx=10, pady=(10, 10))
        ttk.Button(botoes, text="Salvar", command=ok).pack(side="left")
        ttk.Button(botoes, text="Cancelar", command=jan.destroy).pack(side="left", padx=(8, 0))
        jan.bind("<Return>", lambda e: ok())
        jan.bind("<Escape>", lambda e: jan.destroy())

        cmb_prod.focus_set()
        jan.grab_set()
        self.wait_window(jan)
        return resultado.get("linha")

    # ----------------------------------------------------------------------
    # Aba Produtos: o cadastro do sistema + os ajustes feitos aqui. Os ajustes ficam no
    # cadastro_ajustes.csv ao lado do programa e valem por cima da planilha do sistema
    # (não se perdem quando o cadastro é exportado de novo).
    FILTROS_PROD = [
        "Todos os produtos",
        "Só os que eu mudei",
        "Novos",
        "Alterados",
        "Excluídos",
        "Embalagem não reconhecida",
    ]
    LIMITE_PROD = 1500

    def _monta_produtos(self, aba):
        topo = ttk.Frame(aba)
        topo.pack(fill="x", padx=12, pady=(10, 4))
        ttk.Label(topo, text="Procurar:", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.var_busca_prod = tk.StringVar()
        ttk.Entry(topo, textvariable=self.var_busca_prod, width=30).pack(side="left", padx=(6, 12))
        self.var_busca_prod.trace_add("write", lambda *_: self.mostra_produtos())
        ttk.Label(topo, text="Mostrar:", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.var_filtro_prod = tk.StringVar(value=self.FILTROS_PROD[0])
        cmb = ttk.Combobox(
            topo, textvariable=self.var_filtro_prod, values=self.FILTROS_PROD, state="readonly", width=26
        )
        cmb.pack(side="left", padx=6)
        cmb.bind("<<ComboboxSelected>>", lambda e: self.mostra_produtos())
        ttk.Button(topo, text="Limpar filtro", command=self._limpa_filtro_prod).pack(side="left", padx=6)

        self.lbl_prod = tk.Label(aba, text="", font=("Segoe UI", 10), anchor="w", justify="left")
        self.lbl_prod.pack(fill="x", padx=12, pady=(4, 2))
        self.lbl_prod.bind("<Configure>", lambda e: self.lbl_prod.config(wraplength=max(200, e.width - 10)))

        meio = ttk.Frame(aba)
        meio.pack(fill="both", expand=True, padx=12, pady=4)
        self.tabela_prod = ttk.Treeview(
            meio, columns=("ref", "nome", "emb", "sit"), show="headings", selectmode="extended"
        )
        for col, titulo, largura, alinha, estica in (
            ("ref", "Referência", 100, "center", False),
            ("nome", "Nome (como no sistema, com a embalagem)", 420, "w", True),
            ("emb", "Embalagem lida", 110, "center", False),
            ("sit", "Situação", 100, "center", False),
        ):
            self.tabela_prod.heading(col, text=titulo)
            self.tabela_prod.column(col, width=largura, anchor=alinha, stretch=estica)
        self.tabela_prod.tag_configure("Novo", foreground="#1b5e20")
        self.tabela_prod.tag_configure("Alterado", foreground="#0d47a1")
        self.tabela_prod.tag_configure("Excluído", foreground="#999999")
        self.tabela_prod.tag_configure("sem_emb", background="#fff2cc")
        rolagem = ttk.Scrollbar(meio, orient="vertical", command=self.tabela_prod.yview)
        self.tabela_prod.configure(yscrollcommand=rolagem.set)
        self.tabela_prod.pack(side="left", fill="both", expand=True)
        rolagem.pack(side="right", fill="y")
        self.tabela_prod.bind("<Double-1>", lambda e: self.edita_produto())
        self.tabela_prod.bind("<Delete>", lambda e: self.exclui_produto())

        barra = ttk.Frame(aba)
        barra.pack(fill="x", padx=12, pady=(4, 8))
        ttk.Button(barra, text="Adicionar...", command=self.adiciona_produto).pack(side="left")
        ttk.Button(barra, text="Editar...", command=self.edita_produto).pack(side="left", padx=8)
        ttk.Button(barra, text="Excluir", command=self.exclui_produto).pack(side="left")
        ttk.Button(barra, text="Desfazer minha mudança", command=self.desfaz_produto).pack(side="left", padx=8)
        ttk.Button(barra, text="Atualizar", command=lambda: self.carrega_produtos(forcar=True)).pack(side="right")
        self.nomes_sistema = {}
        self.cad_lido = None
        self.ajustes = {}
        self.item_prod = {}

    def _limpa_filtro_prod(self):
        self.var_busca_prod.set("")
        self.var_filtro_prod.set(self.FILTROS_PROD[0])
        self.mostra_produtos()

    def carrega_produtos(self, forcar=False):
        """Lê o cadastro do sistema (só quando mudou) e os ajustes."""
        cad = self._cadastro_atual()
        self.erro_prod = ""
        if cad and os.path.exists(cad):
            marca = (cad, os.path.getmtime(cad))
            if forcar or self.cad_lido != marca:
                self.config(cursor="watch")
                self.update_idletasks()
                try:
                    self.nomes_sistema = core.le_nomes_cadastro(cad)
                    self.cad_lido = marca
                except Exception as e:
                    self.nomes_sistema, self.cad_lido = {}, None
                    self.erro_prod = f"Não consegui ler o cadastro: {e}"
                finally:
                    self.config(cursor="")
        else:
            self.nomes_sistema, self.cad_lido = {}, None
            self.erro_prod = "Escolha o cadastro de produtos na aba 'Gerar folha' para ver a lista completa."
        try:
            self.ajustes = core.le_ajustes_cadastro()
        except Exception as e:
            self.ajustes = {}
            self.erro_prod = f"Não consegui ler o {core.NOME_AJUSTES}: {e}"
        self.mostra_produtos()

    def _todos_produtos(self):
        """[(ref, nome mostrado, situação)] do sistema + ajustes; os novos vão no fim."""
        lista = []
        for ref, nome in self.nomes_sistema.items():
            sit = core.situacao_produto(ref, self.nomes_sistema, self.ajustes)
            lista.append((ref, self.ajustes[ref] if sit == "Alterado" else nome, sit))
        for ref, nome in self.ajustes.items():
            if ref not in self.nomes_sistema:
                lista.append((ref, nome or "(excluído)", core.situacao_produto(ref, self.nomes_sistema, self.ajustes)))
        return lista

    def mostra_produtos(self):
        filtro = self.var_filtro_prod.get()
        busca = core._sem_acento(self.var_busca_prod.get().upper()).split()
        sel_antes = {self.item_prod.get(i) for i in self.tabela_prod.selection()}
        self.tabela_prod.delete(*self.tabela_prod.get_children())
        self.item_prod = {}
        todos = self._todos_produtos()
        achados = 0
        for ref, nome, sit in todos:
            emb = core.texto_embalagem(nome) if sit != "Excluído" else ""
            if filtro == "Só os que eu mudei" and sit == "Sistema":
                continue
            if filtro in ("Novos", "Alterados", "Excluídos") and sit != filtro.rstrip("s"):
                continue
            if filtro == "Embalagem não reconhecida" and (emb or sit == "Excluído"):
                continue
            if busca:
                texto = core._sem_acento(f"{ref} {nome}".upper())
                if any(p not in texto for p in busca):
                    continue
            achados += 1
            if achados > self.LIMITE_PROD:
                continue
            tags = [sit] + (["sem_emb"] if not emb and sit != "Excluído" else [])
            item = self.tabela_prod.insert("", "end", values=(ref, nome, emb or ("" if sit == "Excluído" else "?"), sit), tags=tags)
            self.item_prod[item] = ref
            if ref in sel_antes:
                self.tabela_prod.selection_add(item)
                self.tabela_prod.see(item)

        n_mud = sum(1 for _r, _n, sit in todos if sit != "Sistema")
        texto = (
            f"{len(self.nomes_sistema)} produto(s) no cadastro do sistema; {n_mud} mudança(s) feita(s) aqui "
            f"(verde = novo, azul = alterado, cinza = excluído). Mostrando {min(achados, self.LIMITE_PROD)}"
        )
        if achados > self.LIMITE_PROD:
            texto += f" de {achados} (use o Procurar para achar o produto)"
        texto += ". Fundo amarelo = o programa não reconheceu a embalagem no nome."
        if self.erro_prod:
            texto = self.erro_prod + "\n" + texto
        self.lbl_prod.config(text=texto, fg="#b00020" if self.erro_prod else "#444444")

    def _selecionados_prod(self):
        return [self.item_prod[i] for i in self.tabela_prod.selection() if i in self.item_prod]

    def _grava_ajustes(self, mudancas, ref_mostrar=None):
        """mudancas = {referência: nome, '' = excluído, None = volta ao sistema}. Grava só
        isso em cima do arquivo atual (não apaga o que outra pessoa mudou)."""
        try:
            ajustes = core.altera_ajustes_cadastro(mudancas)
        except PermissionError:
            messagebox.showerror(
                "Produtos",
                f"Não consegui gravar:\n{core.caminho_ajustes_cadastro()}\n\nSe ele estiver aberto no "
                "Excel, feche e tente de novo. Se o programa estiver numa pasta protegida, copie o "
                "FolhaDeCarga.exe para outra pasta (ex.: Documentos).",
            )
            return False
        except (OSError, RuntimeError) as e:
            messagebox.showerror("Produtos", f"Não gravei nada:\n\n{e}")
            return False
        self.ajustes = ajustes
        self.produtos_cadastro = None  # as sugestões da aba Vasilhames passam a ver a mudança
        if ref_mostrar:
            # Garante que o produto mexido apareça na lista, mesmo com filtro.
            self.var_busca_prod.set(ref_mostrar)
            self.var_filtro_prod.set(self.FILTROS_PROD[0])
        self.mostra_produtos()
        for item, ref in self.item_prod.items():
            if ref == ref_mostrar:
                self.tabela_prod.selection_set(item)
                self.tabela_prod.see(item)
        return True

    def _nome_atual(self, ref):
        if ref in self.ajustes:
            return self.ajustes[ref]
        return self.nomes_sistema.get(ref, "")

    def adiciona_produto(self):
        self.carrega_produtos()
        r = self._janela_produto("Adicionar produto", "", "")
        if not r:
            return
        ref, nome = r
        self._grava_ajustes({ref: None if self.nomes_sistema.get(ref) == nome else nome}, ref)

    def edita_produto(self):
        sel = self._selecionados_prod()
        if len(sel) != 1:
            messagebox.showinfo("Produtos", "Selecione um produto da lista para editar.")
            return
        ref = sel[0]
        r = self._janela_produto("Editar produto", ref, self._nome_atual(ref) or self.nomes_sistema.get(ref, ""), editando=True)
        if not r:
            return
        _ref, nome = r
        # Igual ao sistema = não precisa de ajuste.
        self._grava_ajustes({ref: None if self.nomes_sistema.get(ref) == nome else nome}, ref)

    def exclui_produto(self):
        sel = [r for r in self._selecionados_prod() if core.situacao_produto(r, self.nomes_sistema, self.ajustes) != "Excluído"]
        if not sel:
            messagebox.showinfo("Produtos", "Selecione o(s) produto(s) que quer excluir.")
            return
        linhas = "\n".join(f"  • {r} - {self._nome_atual(r)}" for r in sel[:15])
        if len(sel) > 15:
            linhas += f"\n  ... e mais {len(sel) - 15}"
        if not messagebox.askyesno(
            "Excluir",
            f"Excluir {len(sel)} produto(s) do cadastro?\n\n{linhas}\n\n"
            "Se um deles vier no PDF, ele sai na folha com o nome do PDF e com o aviso de "
            "'fora do cadastro'. Dá para desfazer depois.",
            icon="warning",
        ):
            return
        # Do sistema: marca como excluído (a planilha não é mexida). Só existia aqui: some de vez.
        self._grava_ajustes({ref: "" if ref in self.nomes_sistema else None for ref in sel})

    def desfaz_produto(self):
        sel = [r for r in self._selecionados_prod() if r in self.ajustes]
        if not sel:
            messagebox.showinfo(
                "Produtos", "Selecione produto(s) que você mudou aqui (novo, alterado ou excluído)."
            )
            return
        linhas = "\n".join(
            f"  • {r} ({core.situacao_produto(r, self.nomes_sistema, self.ajustes)})" for r in sel[:15]
        )
        if not messagebox.askyesno(
            "Desfazer",
            f"Voltar {len(sel)} produto(s) para como está no cadastro do sistema?\n\n{linhas}\n\n"
            "Produto novo (que não existe no sistema) é apagado.",
        ):
            return
        self._grava_ajustes({r: None for r in sel})

    def _janela_produto(self, titulo, ref, nome, editando=False):
        """Janela de adicionar/editar. Devolve (referência, nome) ou None se cancelou."""
        jan = tk.Toplevel(self)
        jan.title(titulo)
        jan.transient(self)
        jan.resizable(False, False)
        jan.geometry(f"+{self.winfo_rootx() + 80}+{self.winfo_rooty() + 80}")
        pad = {"padx": 10, "pady": 5}
        resultado = {}

        ttk.Label(jan, text="Referência:", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", **pad)
        var_ref = tk.StringVar(value=ref)
        ent_ref = ttk.Entry(jan, textvariable=var_ref, width=16, state="readonly" if editando else "normal")
        ent_ref.grid(row=0, column=1, sticky="w", **pad)
        ttk.Label(jan, text="Nome:", font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", **pad)
        var_nome = tk.StringVar(value=nome)
        ent_nome = ttk.Entry(jan, textvariable=var_nome, width=60)
        ent_nome.grid(row=1, column=1, sticky="ew", **pad)
        ttk.Label(
            jan,
            text="Escreva como o sistema escreve, com a embalagem no fim. Ex.: SPRITE 350ML FD 12X1",
            foreground="#666666",
        ).grid(row=2, column=1, sticky="w", padx=10)
        lbl_prev = tk.Label(jan, text="", anchor="w", justify="left", font=("Segoe UI", 10))
        lbl_prev.grid(row=3, column=0, columnspan=2, sticky="w", padx=10, pady=(8, 0))
        if editando and ref in self.nomes_sistema:
            ttk.Label(
                jan, text=f"No sistema: {self.nomes_sistema[ref]}", foreground="#666666"
            ).grid(row=4, column=0, columnspan=2, sticky="w", padx=10, pady=(4, 0))

        def previa(*_):
            n = " ".join(var_nome.get().split())
            if not n:
                lbl_prev.config(text="", fg="#444444")
                return
            base, tipo, arr = core.separa_nome(n)
            if tipo:
                emb = f"{tipo} {arr}" if arr else tipo
                lbl_prev.config(text=f"Na folha: {core.nome_bonito(base)}    |    Embalagem: {emb}", fg="#1b7a2b")
            else:
                lbl_prev.config(
                    text="Não reconheci a embalagem (FD 12X1, CX 24X1, UN...). A quantidade pode sair sem o tipo.",
                    fg="#b36b00",
                )

        var_nome.trace_add("write", previa)
        previa()

        def ok():
            r = var_ref.get().strip()
            n = " ".join(var_nome.get().split()).upper()
            if not r or not n:
                messagebox.showwarning(titulo, "Preencha a referência e o nome.", parent=jan)
                return
            if not editando:
                sit = core.situacao_produto(r, self.nomes_sistema, self.ajustes)
                if (r in self.nomes_sistema or r in self.ajustes) and sit != "Excluído":
                    messagebox.showwarning(
                        titulo,
                        f"A referência {r} já existe ({self._nome_atual(r)}). Use o Procurar e edite ela.",
                        parent=jan,
                    )
                    return
            if not core.separa_nome(n)[1] and not messagebox.askyesno(
                titulo, "Não reconheci a embalagem no nome. Salvar assim mesmo?", parent=jan
            ):
                return
            resultado["r"] = (r, n)
            jan.destroy()

        botoes = ttk.Frame(jan)
        botoes.grid(row=5, column=0, columnspan=2, sticky="e", padx=10, pady=(10, 10))
        ttk.Button(botoes, text="Salvar", command=ok).pack(side="left")
        ttk.Button(botoes, text="Cancelar", command=jan.destroy).pack(side="left", padx=(8, 0))
        jan.bind("<Return>", lambda e: ok())
        jan.bind("<Escape>", lambda e: jan.destroy())
        (ent_nome if editando else ent_ref).focus_set()
        jan.grab_set()
        self.wait_window(jan)
        return resultado.get("r")

    # ----------------------------------------------------------------------
    # Aba Pasta compartilhada: o escritório todo usa a mesma pasta (rede ou OneDrive)
    # para folhas, histórico, vasilhames, ajustes de produtos e cadastro.
    ARQS_COMPARTILHADOS = ["vasilhames.csv", core.NOME_AJUSTES, "mapa_ordem.csv", "apelidos.csv"]

    def _monta_compartilhada(self, aba):
        ttk.Label(aba, text="Pasta compartilhada do escritório", font=("Segoe UI", 12, "bold")).pack(
            anchor="w", padx=12, pady=(12, 4)
        )
        ttk.Label(
            aba,
            justify="left",
            wraplength=760,
            text=(
                "Escolha uma pasta que todo mundo do escritório acessa (pasta da rede da empresa, "
                "OneDrive ou Google Drive para computador). Cada pessoa escolhe a MESMA pasta no "
                "seu computador, uma vez só. A partir daí ficam nela, para todos:\n\n"
                "  • as folhas geradas e o Histórico de cargas (subpasta \"Folhas de Carga\");\n"
                "  • a lista de vasilhames e as mudanças feitas na aba Produtos;\n"
                "  • o cadastro de produtos (o programa usa sempre o mais novo que estiver lá).\n\n"
                "Se duas pessoas salvarem ao mesmo tempo, o programa espera uma terminar para a outra "
                "gravar. Numa pasta da rede isso funciona na hora; no OneDrive/Google Drive a outra "
                "pessoa só vê a mudança depois que o arquivo sincroniza."
            ),
        ).pack(anchor="w", padx=12)
        self.lbl_comp = tk.Label(aba, text="", font=("Segoe UI", 10, "bold"), anchor="w", justify="left")
        self.lbl_comp.pack(fill="x", padx=12, pady=(14, 4))
        self.lbl_comp.bind("<Configure>", lambda e: self.lbl_comp.config(wraplength=max(200, e.width - 10)))
        barra = ttk.Frame(aba)
        barra.pack(fill="x", padx=12, pady=8)
        ttk.Button(barra, text="Escolher pasta compartilhada...", command=self.escolhe_compartilhada).pack(side="left")
        self.btn_comp_abrir = ttk.Button(barra, text="Abrir pasta", command=self._abre_compartilhada)
        self.btn_comp_abrir.pack(side="left", padx=8)
        self.btn_comp_parar = ttk.Button(
            barra, text="Parar de usar (só este computador)", command=self.para_compartilhada
        )
        self.btn_comp_parar.pack(side="left")

    def _atualiza_tela_compartilhada(self):
        comp = self.cfg.get("pasta_compartilhada")
        estado = "disabled" if comp else "normal"
        for b in self.btns_trocar_pasta:
            b.config(state=estado)
        self.btn_comp_abrir.config(state="normal" if comp else "disabled")
        self.btn_comp_parar.config(state="normal" if comp else "disabled")
        if not comp:
            self.lbl_comp.config(
                text="Agora: usando só este computador (folhas em Documentos\\Folhas de Carga).", fg="#444444"
            )
        elif os.path.isdir(comp):
            self.lbl_comp.config(text=f"Agora: usando a pasta compartilhada\n{comp}", fg="#1b7a2b")
        else:
            self.lbl_comp.config(
                text=f"Agora: pasta compartilhada FORA DO AR (rede desconectada?)\n{comp}", fg="#b00020"
            )

    def _avisa_compartilhada_fora(self):
        self._atualiza_tela_compartilhada()
        messagebox.showwarning(
            "Pasta compartilhada",
            f"Não consegui acessar a pasta compartilhada:\n{self.cfg.get('pasta_compartilhada')}\n\n"
            "Confira se o computador está na rede (ou se o OneDrive está ligado) e tente de novo. "
            "Para não misturar as folhas, o programa não gera a folha enquanto a pasta estiver fora do ar.",
        )

    def _abre_compartilhada(self):
        comp = self.cfg.get("pasta_compartilhada")
        if comp and os.path.isdir(comp):
            abre_no_sistema(comp)
        else:
            self._avisa_compartilhada_fora()

    def _cadastro_atual(self):
        """Na pasta compartilhada: o cadastro mais novo de lá; senão, o escolhido aqui."""
        comp = self.cfg.get("pasta_compartilhada")
        if comp and os.path.isdir(comp):
            cad = core.acha_cadastro_compartilhado()
            if cad:
                if cad != self.var_cad.get():
                    self.var_cad.set(cad)
                return cad
        return self.var_cad.get().strip()

    def escolhe_compartilhada(self):
        self._pergunta_salvar_comentario()
        p = filedialog.askdirectory(title="Escolha a pasta compartilhada do escritório")
        if not p:
            return
        p = os.path.normpath(p)
        if not messagebox.askyesno(
            "Pasta compartilhada",
            f"Usar esta pasta para o escritório todo?\n\n{p}\n\nAs folhas novas, o histórico, os "
            "vasilhames e os produtos passam a ficar nela.",
        ):
            return
        feitos, avisos = [], []
        # Leva para lá o que foi mudado neste computador, se lá ainda não tiver.
        local = core.pasta_do_app()
        for nome in self.ARQS_COMPARTILHADOS:
            origem, destino = os.path.join(local, nome), os.path.join(p, nome)
            if os.path.normcase(origem) == os.path.normcase(destino) or not os.path.exists(origem):
                continue
            if os.path.exists(destino):
                avisos.append(f"{nome}: a pasta já tinha um; vale o de lá (o deste computador não foi usado).")
                continue
            try:
                shutil.copy2(origem, destino)
                feitos.append(f"{nome} copiado deste computador.")
            except OSError as e:
                avisos.append(f"{nome}: não consegui copiar ({e}).")
        core.definir_pasta_dados(p)
        cad = self.var_cad.get().strip()
        if not core.acha_cadastro_compartilhado() and cad and os.path.exists(cad):
            if messagebox.askyesno(
                "Cadastro", "A pasta ainda não tem o cadastro de produtos. Copiar o cadastro deste computador para lá?"
            ):
                try:
                    shutil.copy(cad, os.path.join(p, os.path.basename(cad)))
                    feitos.append("Cadastro de produtos copiado.")
                except OSError as e:
                    avisos.append(f"Cadastro: não consegui copiar ({e}).")
        try:
            os.makedirs(os.path.join(p, core.SUBPASTA_FOLHAS), exist_ok=True)
        except OSError as e:
            avisos.append(f"Não consegui criar a pasta '{core.SUBPASTA_FOLHAS}' ({e}).")
        self.cfg["pasta_compartilhada"] = p
        salva_config(self.cfg)
        self.var_pasta_hist.set(os.path.join(p, core.SUBPASTA_FOLHAS))
        self._cadastro_atual()
        self.cad_lido = None
        self.produtos_cadastro = None
        self._atualiza_tela_compartilhada()
        texto = "Pronto! Este computador agora usa a pasta compartilhada."
        if feitos:
            texto += "\n\n" + "\n".join(feitos)
        if avisos:
            texto += "\n\nAtenção:\n" + "\n".join(avisos)
        texto += (
            "\n\nAs folhas antigas deste computador continuam onde estavam. Nos outros computadores, "
            "abra esta aba e escolha a mesma pasta."
        )
        messagebox.showinfo("Pasta compartilhada", texto)

    def para_compartilhada(self):
        if not messagebox.askyesno(
            "Pasta compartilhada",
            "Parar de usar a pasta compartilhada neste computador?\n\nAs folhas novas voltam para "
            "Documentos\\Folhas de Carga e as listas voltam a ser as deste computador. Nada é apagado.",
        ):
            return
        self._pergunta_salvar_comentario()
        self.cfg.pop("pasta_compartilhada", None)
        salva_config(self.cfg)
        core.definir_pasta_dados(None)
        self.var_pasta_hist.set(self.cfg.get("pasta_folhas") or core.pasta_folhas_padrao())
        self.var_cad.set(self.cfg.get("cadastro", ""))
        self.cad_lido = None
        self.produtos_cadastro = None
        self._atualiza_tela_compartilhada()

    # ----------------------------------------------------------------------
    def escolhe_pdf(self):
        p = filedialog.askopenfilename(
            title="Escolha o PDF do sistema", filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")]
        )
        if p:
            self.var_pdf.set(p)

    def escolhe_cadastro(self):
        p = filedialog.askopenfilename(
            title="Escolha o cadastro de produtos (.xlsx)",
            filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")],
        )
        if not p:
            return
        comp = self.cfg.get("pasta_compartilhada")
        if comp and os.path.isdir(comp) and os.path.normcase(os.path.dirname(os.path.abspath(p))) != os.path.normcase(comp):
            if messagebox.askyesno(
                "Cadastro",
                "Copiar este cadastro para a pasta compartilhada?\n\nAssim todo o escritório passa a "
                "usar este cadastro (o programa sempre usa o mais novo de lá).",
            ):
                try:
                    destino = os.path.join(comp, os.path.basename(p))
                    shutil.copy(p, destino)  # copy (e não copy2): a cópia fica sendo a mais nova
                    p = destino
                except OSError as e:
                    messagebox.showerror("Cadastro", f"Não consegui copiar:\n{e}")
        self.var_cad.set(p)
        self.cfg["cadastro"] = p
        salva_config(self.cfg)

    def mostra(self, texto, cor, detalhes=""):
        self.lbl_status.config(text=texto, fg=cor)
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", detalhes)
        self.txt.config(state="disabled")

    def gerar(self):
        pdf = self.var_pdf.get().strip()
        if not pdf:
            messagebox.showinfo("Falta o PDF", "Clique em 'Escolher PDF...' e selecione o PDF do dia.")
            return
        comp = self.cfg.get("pasta_compartilhada")
        if comp and not os.path.isdir(comp):
            self._avisa_compartilhada_fora()
            return
        cad = self._cadastro_atual() or None
        ordem = ORDENS[self.var_ordem.get()]
        self.cfg["ordem_v2"] = ordem
        salva_config(self.cfg)

        self.config(cursor="watch")
        self.btn_gerar.config(state="disabled")
        self.mostra("Gerando...", "#444444")
        self.update_idletasks()
        try:
            pasta = self.var_pasta_hist.get().strip() or core.pasta_folhas_padrao()
            try:
                os.makedirs(pasta, exist_ok=True)
            except OSError as e:
                raise RuntimeError(
                    f"Não consegui criar a pasta das folhas:\n{pasta}\n({e})\n\nClique em 'Trocar pasta...'."
                )
            self._usa_pasta_hist(pasta)
            r = core.processar(pdf, cadastro=cad, ordem=ordem, saida_dir=pasta)
        except RuntimeError as e:
            self.resultado = None
            self.mostra("Não foi possível gerar", "#b00020", str(e))
            self.btn_abrir.config(state="disabled")
            self.btn_imprimir.config(state="disabled")
            self.btn_pasta.config(state="disabled")
            if "cadastro" in str(e).lower():
                messagebox.showwarning("Cadastro", str(e))
        except Exception:
            self.resultado = None
            self.mostra(
                "Erro inesperado",
                "#b00020",
                "Copie este texto e envie para quem faz manutenção:\n\n" + traceback.format_exc(),
            )
            self.btn_abrir.config(state="disabled")
            self.btn_imprimir.config(state="disabled")
            self.btn_pasta.config(state="disabled")
        else:
            self.resultado = r
            if r["cadastro"] and r["cadastro"] != self.var_cad.get():
                self.var_cad.set(r["cadastro"])
                if not self.cfg.get("pasta_compartilhada"):
                    self.cfg["cadastro"] = r["cadastro"]
                    salva_config(self.cfg)
            if r["ok"]:
                cor = "#1b7a2b"
                msg = f"CONFERÊNCIA OK  -  total {r['soma']:g}"
            else:
                cor = "#b00020"
                msg = f"NÃO BATEU: folha {r['soma']:g} x sistema {r['total_pdf']}  -  não imprima, confira"
            if r["nao_cadastrados"] or r["sem_tipo"] or r.get("ret_sem_vasilhame"):
                cor = "#b00020" if not r["ok"] else "#b36b00"
                msg += "  (veja os avisos)"
            self.mostra(msg, cor, texto_detalhes(r))
            if r.get("historico"):
                self._usa_pasta_hist(os.path.dirname(r["historico"]))
            self.btn_abrir.config(state="normal")
            self.btn_imprimir.config(state="normal")
            self.btn_pasta.config(state="normal")
        finally:
            self.btn_gerar.config(state="normal")
            self.config(cursor="")

    def imprimir(self):
        if not self.resultado:
            return
        r = self.resultado
        pergunta = f"Imprimir a folha na impressora padrão?\n\n{os.path.basename(r['saida'])}"
        if not r["ok"]:
            pergunta = "ATENÇÃO: a conferência NÃO BATEU com o sistema.\n\n" + pergunta
        if not messagebox.askyesno("Imprimir", pergunta, icon="warning" if not r["ok"] else "question"):
            return
        erro = imprime_no_windows(r["saida"])
        if erro:
            messagebox.showwarning("Imprimir", erro)
        else:
            messagebox.showinfo(
                "Imprimir",
                "Folha enviada para a impressora.\n\nPara sair frente e verso, a impressora padrão "
                "precisa estar configurada para imprimir nos dois lados.",
            )

    def abrir_planilha(self):
        if self.resultado:
            abre_no_sistema(self.resultado["saida"])

    def abrir_pasta(self):
        if self.resultado:
            abre_no_sistema(os.path.dirname(self.resultado["saida"]))


# --------------------------------------------------------------------------
def main():
    pdf = None
    if len(sys.argv) > 1 and sys.argv[1].lower().endswith(".pdf"):
        pdf = sys.argv[1]
    App(pdf).mainloop()


if __name__ == "__main__":
    main()
