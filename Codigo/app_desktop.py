# -----------------------------------------------------------------------------
# Validação de Organograma - versão DESKTOP (sem servidor web)
# -----------------------------------------------------------------------------
# Mesma lógica e mesmas abas do app.py (Streamlit), mas numa janela comum do
# Windows feita em Tkinter, que já vem junto com o Python: não abre servidor,
# não usa navegador, não faz upload de arquivo - só lê os arquivos direto do
# disco, pelo caminho que você escolher.
#
# Como rodar:   python app_desktop.py
# Requisitos:   os mesmos do validador (python-pptx, pandas, openpyxl, xlrd).
#               matplotlib e pillow são opcionais: sem matplotlib a aba
#               "Contador por Área" mostra só a tabela (sem gráfico); sem
#               pillow a janela abre sem o logo.
# -----------------------------------------------------------------------------

import os
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd

from validador_contador import (
    executar_validacao,
    encontrar_pptx_sem_fenix,
    gerar_metricas,
    gerar_blocos,
    gerar_contador_area,
    encontrar_gerentes_sem_caixa,
    NIVEIS_AREA,
)

# === CONFIGURAÇÃO ===========================================================
# Caminho do logo (opcional). Se não existir, a janela abre sem logo.
CAMINHO_LOGO = r"C:\testes_python\Teste - 03.08.26\_TelaContador\logo.png"
# =============================================================================

try:
    from PIL import Image, ImageTk
    TEM_PIL = True
except ImportError:
    TEM_PIL = False

try:
    import matplotlib
    matplotlib.use("TkAgg")
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    TEM_MATPLOTLIB = True
except ImportError:
    TEM_MATPLOTLIB = False

COLUNAS_VINCULO = [
    "Funcionário",
    "Estagiário",
    "Prestador de Serviço",
    "Funcionário de Outro Departamento",
    "Func. Empresa Estrangeira",
    "Estatutário",
]

COR_PRIMARIA = "#CC092F"


# -----------------------------------------------------------------------------
# Tabela reutilizável: Treeview com barras de rolagem e ordenação por coluna
# -----------------------------------------------------------------------------

class TabelaDF(ttk.Frame):
    """Mostra um DataFrame numa tabela com rolagem vertical/horizontal.
    Clicar no cabeçalho de uma coluna ordena por ela (clicar de novo inverte)."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self.tree = ttk.Treeview(self, show="headings")
        vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.lbl_total = ttk.Label(self, text="", foreground="#666")
        self.lbl_total.grid(row=2, column=0, sticky="w", pady=(4, 0))
        self._df = pd.DataFrame()
        self._ordem = {}

    def mostrar(self, df):
        self._df = df.reset_index(drop=True) if df is not None else pd.DataFrame()
        self._ordem = {}
        self._preencher(self._df)

    def _preencher(self, df):
        self.tree.delete(*self.tree.get_children())
        colunas = [str(c) for c in df.columns]
        self.tree["columns"] = colunas
        for c_original, c in zip(df.columns, colunas):
            titulo = c.replace("\n", " ")
            self.tree.heading(c, text=titulo, command=lambda col=c_original: self._ordenar(col))
            amostra = df[c_original].head(200).map(self._fmt)
            maior = max([len(titulo)] + [len(v) for v in amostra]) if len(amostra) else len(titulo)
            self.tree.column(c, width=min(max(maior * 8 + 20, 70), 460), stretch=False, anchor="w")
        for _, linha in df.iterrows():
            self.tree.insert("", "end", values=[self._fmt(v) for v in linha.tolist()])
        n = len(df)
        self.lbl_total.config(text=f"{n} linha" + ("" if n == 1 else "s"))

    @staticmethod
    def _fmt(v):
        if v is None:
            return ""
        if isinstance(v, float):
            if pd.isna(v):
                return ""
            if v.is_integer():
                return str(int(v))
        return str(v)

    def _ordenar(self, coluna):
        crescente = not self._ordem.get(coluna, False)
        self._ordem = {coluna: crescente}
        try:
            df = self._df.sort_values(by=coluna, ascending=crescente, na_position="last", kind="stable")
        except TypeError:
            df = self._df.assign(_k=self._df[coluna].astype(str)).sort_values(
                by="_k", ascending=crescente, kind="stable").drop(columns="_k")
        self._preencher(df)


# -----------------------------------------------------------------------------
# Janela principal
# -----------------------------------------------------------------------------

class App(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Validação de Organograma")
        self.geometry("1280x800")
        self.minsize(900, 600)

        self.caminho_ppt = tk.StringVar()
        self.caminho_fenix = tk.StringVar()
        self.status = tk.StringVar(value="Selecione o organograma e a base Fênix.")

        self.resultado = None
        self.pptx_sem_fenix = None
        self.gerentes_sem_caixa = None
        self._logo_img = None
        self._canvas_grafico = None

        self._estilo()
        self._montar_cabecalho()
        self._montar_selecao_arquivos()
        self._montar_metricas()
        self._montar_rodape()   # antes das abas, pra nunca ser espremido pra fora da janela
        self._montar_abas()

    # --- aparência ----------------------------------------------------------

    def _estilo(self):
        st = ttk.Style(self)
        if "vista" in st.theme_names():
            st.theme_use("vista")
        elif "clam" in st.theme_names():
            st.theme_use("clam")
        st.configure("Titulo.TLabel", font=("Segoe UI", 18, "bold"))
        st.configure("Sub.TLabel", font=("Segoe UI", 10), foreground="#666")
        st.configure("Secao.TLabel", font=("Segoe UI", 12, "bold"))
        st.configure("MetricaValor.TLabel", font=("Segoe UI", 20, "bold"))
        st.configure("MetricaNome.TLabel", font=("Segoe UI", 9), foreground="#555")
        st.configure("Treeview", rowheight=22)

    def _montar_cabecalho(self):
        topo = ttk.Frame(self, padding=(16, 12, 16, 4))
        topo.pack(fill="x")
        if TEM_PIL and os.path.exists(CAMINHO_LOGO):
            try:
                img = Image.open(CAMINHO_LOGO)
                img.thumbnail((64, 64))
                self._logo_img = ImageTk.PhotoImage(img)
                ttk.Label(topo, image=self._logo_img).pack(side="left", padx=(0, 12))
                self.iconphoto(True, self._logo_img)
            except Exception:
                pass
        textos = ttk.Frame(topo)
        textos.pack(side="left")
        ttk.Label(textos, text="Validação de Organograma", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(textos, text="Comparação entre Organograma PPTX e Base Fênix",
                  style="Sub.TLabel").pack(anchor="w")
        ttk.Separator(self).pack(fill="x", padx=16, pady=(8, 0))

    def _montar_selecao_arquivos(self):
        caixa = ttk.Frame(self, padding=(16, 10))
        caixa.pack(fill="x")
        caixa.columnconfigure(1, weight=1)

        ttk.Label(caixa, text="Organograma (PPTX):").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(caixa, textvariable=self.caminho_ppt).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(caixa, text="Procurar...", command=self._escolher_ppt).grid(row=0, column=2)

        ttk.Label(caixa, text="Base Fênix (Excel):").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(caixa, textvariable=self.caminho_fenix).grid(row=1, column=1, sticky="ew", padx=8)
        ttk.Button(caixa, text="Procurar...", command=self._escolher_fenix).grid(row=1, column=2)

        linha_botao = ttk.Frame(caixa)
        linha_botao.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        self.btn_executar = ttk.Button(linha_botao, text="Executar Validação", command=self._executar)
        self.btn_executar.pack(side="left")
        self.progresso = ttk.Progressbar(linha_botao, mode="indeterminate", length=180)
        self.progresso.pack(side="left", padx=12)
        ttk.Label(linha_botao, textvariable=self.status).pack(side="left")

    def _montar_metricas(self):
        self.frame_metricas = ttk.Frame(self, padding=(16, 6))
        self.frame_metricas.pack(fill="x")
        nomes = [
            ("vinculo_divergente", "Vínculo Divergente"),
            ("nao_encontrado", "Não Encontrado no PPT"),
            ("gestor_divergente", "Gestor Divergente"),
            ("sem_gestor", "Sem Gestor"),
            ("area_divergente", "Área Divergente"),
            ("apenas_ppt", "Nomes apenas no PPT"),
            ("gp_sem_caixa", "GP sem caixa própria"),
        ]
        self.lbl_metricas = {}
        for i, (chave, nome) in enumerate(nomes):
            card = ttk.Frame(self.frame_metricas, padding=(8, 4))
            card.grid(row=0, column=i, sticky="nsew", padx=4)
            self.frame_metricas.columnconfigure(i, weight=1)
            ttk.Label(card, text=nome, style="MetricaNome.TLabel").pack(anchor="w")
            lbl = ttk.Label(card, text="–", style="MetricaValor.TLabel")
            lbl.pack(anchor="w")
            self.lbl_metricas[chave] = lbl
        ttk.Separator(self).pack(fill="x", padx=16, pady=(6, 0))

    def _montar_abas(self):
        self.abas = ttk.Notebook(self)
        self.abas.pack(fill="both", expand=True, padx=16, pady=8)

        def aba_tabela(titulo_aba, subtitulo, legenda=None):
            frame = ttk.Frame(self.abas, padding=10)
            self.abas.add(frame, text=titulo_aba)
            ttk.Label(frame, text=subtitulo, style="Secao.TLabel").pack(anchor="w")
            if legenda:
                ttk.Label(frame, text=legenda, style="Sub.TLabel", wraplength=1100,
                          justify="left").pack(anchor="w", pady=(2, 0))
            aviso = ttk.Label(frame, text="", foreground="#1f5fa8")
            aviso.pack(anchor="w", pady=(4, 0))
            tabela = TabelaDF(frame)
            tabela.pack(fill="both", expand=True, pady=(6, 0))
            return tabela, aviso

        self.tab_vinculo, _ = aba_tabela("Vínculo Divergente", "Vínculo Divergente")
        self.tab_nao_encontrado, _ = aba_tabela("Não Encontrado", "Não Encontrado no PPT")
        self.tab_gestor, _ = aba_tabela("Gestor Divergente", "Gestor Divergente")
        self.tab_sem_gestor, _ = aba_tabela("Sem Gestor", "Sem Gestor")
        self.tab_area, _ = aba_tabela("Área Divergente", "Área Divergente")
        self.tab_sem_fenix, _ = aba_tabela(
            "Nomes não encontrados no Fênix",
            "Nomes encontrados no PPT e não encontrados no Fênix")
        self._montar_aba_contador()
        self.tab_gerentes, self.aviso_gerentes = aba_tabela(
            "Gerentes sem Caixa",
            "Gerentes de Plataforma sem caixa própria no organograma",
            "Verifica se todo mundo com esse cargo no Fênix aparece como dono de uma "
            "caixa própria (cabeçalho com nome e área), e não só como um nome dentro "
            "da lista de funcionários de outra pessoa.")

    def _montar_aba_contador(self):
        frame = ttk.Frame(self.abas, padding=10)
        self.abas.insert(6, frame, text="Contador por Área")
        ttk.Label(frame, text="Contador de pessoas por área", style="Secao.TLabel").pack(anchor="w")

        linha = ttk.Frame(frame)
        linha.pack(anchor="w", pady=(6, 6))
        ttk.Label(linha, text="Nível de área:").pack(side="left")
        self.nivel_area = tk.StringVar(value=list(NIVEIS_AREA.keys())[0])
        combo = ttk.Combobox(linha, textvariable=self.nivel_area, values=list(NIVEIS_AREA.keys()),
                             state="readonly", width=24)
        combo.pack(side="left", padx=8)
        combo.bind("<<ComboboxSelected>>", lambda e: self._atualizar_contador())

        divisor = ttk.PanedWindow(frame, orient="vertical")
        divisor.pack(fill="both", expand=True)
        self.frame_grafico = ttk.Frame(divisor)
        self.tab_contador = TabelaDF(divisor)
        divisor.add(self.frame_grafico, weight=3)
        divisor.add(self.tab_contador, weight=2)
        if not TEM_MATPLOTLIB:
            ttk.Label(self.frame_grafico,
                      text="Gráfico indisponível: instale o matplotlib (pip install matplotlib) "
                           "para ver o gráfico. A tabela abaixo funciona normalmente.",
                      foreground="#666").pack(anchor="w", pady=8)

    def _montar_rodape(self):
        rodape = ttk.Frame(self, padding=(16, 0, 16, 12))
        rodape.pack(side="bottom", fill="x")
        self.btn_salvar = ttk.Button(rodape, text="Salvar Relatório Excel...",
                                     command=self._salvar_excel, state="disabled")
        self.btn_salvar.pack(side="right")

    # --- ações --------------------------------------------------------------

    def _escolher_ppt(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o Organograma (PPTX)",
            filetypes=[("PowerPoint", "*.pptx")])
        if caminho:
            self.caminho_ppt.set(caminho)

    def _escolher_fenix(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a Base Fênix (Excel)",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.caminho_fenix.set(caminho)

    def _executar(self):
        ppt = self.caminho_ppt.get().strip().strip('"')
        fenix = self.caminho_fenix.get().strip().strip('"')
        if not ppt or not os.path.isfile(ppt):
            messagebox.showwarning("Arquivo não encontrado", "Selecione um organograma (.pptx) válido.")
            return
        if not fenix or not os.path.isfile(fenix):
            messagebox.showwarning("Arquivo não encontrado", "Selecione uma base Fênix (Excel) válida.")
            return

        self.btn_executar.config(state="disabled")
        self.btn_salvar.config(state="disabled")
        self.progresso.start(12)
        self.status.set("Processando...")

        # Roda numa thread separada pra janela não "congelar" enquanto processa.
        self._retorno = None

        def trabalho():
            try:
                resultado = executar_validacao(caminho_pptx=ppt, caminho_fenix=fenix)
                sem_fenix = encontrar_pptx_sem_fenix(ppt, fenix)
                gerentes = encontrar_gerentes_sem_caixa(ppt, fenix)
                self._retorno = ("ok", (resultado, sem_fenix, gerentes))
            except Exception as e:
                self._retorno = ("erro", (e, traceback.format_exc()))

        threading.Thread(target=trabalho, daemon=True).start()
        self.after(150, self._checar_termino)

    def _checar_termino(self):
        if self._retorno is None:
            self.after(150, self._checar_termino)
            return
        self.progresso.stop()
        self.btn_executar.config(state="normal")
        tipo, dados = self._retorno
        if tipo == "erro":
            erro, detalhe = dados
            self.status.set("Erro na validação.")
            messagebox.showerror("Erro na validação", f"{type(erro).__name__}: {erro}\n\n{detalhe[-1500:]}")
            return
        self.resultado, self.pptx_sem_fenix, self.gerentes_sem_caixa = dados
        self._mostrar_resultados()
        self.status.set("Validação concluída.")
        self.btn_salvar.config(state="normal")

    def _mostrar_resultados(self):
        metricas = gerar_metricas(self.resultado)
        blocos = gerar_blocos(self.resultado)

        gp = 0
        if self.gerentes_sem_caixa is not None and len(self.gerentes_sem_caixa):
            gp = int((self.gerentes_sem_caixa["status"] == "SEM CAIXA PRÓPRIA NO PPTX").sum())
        valores = dict(metricas)
        valores["apenas_ppt"] = len(self.pptx_sem_fenix)
        valores["gp_sem_caixa"] = gp
        for chave, lbl in self.lbl_metricas.items():
            lbl.config(text=str(valores.get(chave, "–")))

        self.tab_vinculo.mostrar(blocos["vinculo_divergente"])
        self.tab_nao_encontrado.mostrar(blocos["nao_encontrado"])
        self.tab_gestor.mostrar(blocos["gestor_divergente"])
        self.tab_sem_gestor.mostrar(blocos["sem_gestor"])
        self.tab_area.mostrar(blocos["area_divergente"])
        self.tab_sem_fenix.mostrar(self.pptx_sem_fenix)

        if self.gerentes_sem_caixa is not None and len(self.gerentes_sem_caixa):
            self.aviso_gerentes.config(text="")
            self.tab_gerentes.mostrar(self.gerentes_sem_caixa)
        else:
            self.aviso_gerentes.config(text="Não encontrei ninguém com esse cargo na base Fênix.")
            self.tab_gerentes.mostrar(pd.DataFrame())

        self._atualizar_contador()

    def _atualizar_contador(self):
        fenix = self.caminho_fenix.get().strip().strip('"')
        if self.resultado is None or not os.path.isfile(fenix):
            return
        nivel = self.nivel_area.get()
        try:
            contador = gerar_contador_area(fenix, nivel)
        except Exception as e:
            messagebox.showerror("Erro no contador", f"{type(e).__name__}: {e}")
            return
        self.tab_contador.mostrar(contador)
        if TEM_MATPLOTLIB:
            self._desenhar_grafico(contador, nivel)

    def _desenhar_grafico(self, contador, nivel):
        if self._canvas_grafico is not None:
            self._canvas_grafico.get_tk_widget().destroy()
            self._canvas_grafico = None
        if contador is None or contador.empty:
            return

        cols = [c for c in COLUNAS_VINCULO if c in contador.columns and contador[c].sum() > 0]
        dados = contador.sort_values("Total", ascending=True)

        fig = Figure(figsize=(10, 4), dpi=100)
        ax = fig.add_subplot(111)
        esquerda = [0] * len(dados)
        paleta = ["#CC092F", "#F28C28", "#3A7BD5", "#7A7A7A", "#2E9E6A", "#8E44AD"]
        for i, c in enumerate(cols):
            valores = dados[c].tolist()
            ax.barh(dados["Área"].astype(str), valores, left=esquerda, label=c,
                    color=paleta[i % len(paleta)])
            esquerda = [a + b for a, b in zip(esquerda, valores)]
        ax.set_title(f"Composição por vínculo - {nivel}", fontsize=11)
        ax.tick_params(axis="y", labelsize=8)
        ax.tick_params(axis="x", labelsize=8)
        ax.spines[["top", "right"]].set_visible(False)
        if cols:
            ax.legend(fontsize=8, loc="lower right")
        fig.tight_layout()

        self._canvas_grafico = FigureCanvasTkAgg(fig, master=self.frame_grafico)
        self._canvas_grafico.draw()
        self._canvas_grafico.get_tk_widget().pack(fill="both", expand=True)

    def _salvar_excel(self):
        if self.resultado is None:
            return
        nome_ppt = os.path.basename(self.caminho_ppt.get())
        nome_area = nome_ppt.replace("Organograma_", "").replace(".pptx", "")
        caminho = filedialog.asksaveasfilename(
            title="Salvar relatório",
            defaultextension=".xlsx",
            initialfile=f"resultado_validacao_{nome_area}.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not caminho:
            return
        try:
            self.resultado.to_excel(caminho, index=False)
        except PermissionError:
            messagebox.showerror("Não foi possível salvar",
                                 "O arquivo está aberto em outro programa (provavelmente o Excel). "
                                 "Feche-o e tente de novo.")
            return
        messagebox.showinfo("Relatório salvo", f"Relatório salvo em:\n{caminho}")


if __name__ == "__main__":
    App().mainloop()
