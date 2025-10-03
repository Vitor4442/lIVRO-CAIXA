from __future__ import annotations

import glob
import os
import sys
import threading
from datetime import datetime
from pathlib import Path
import logging
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd

from livro_caixa2.config import CONFIG
from livro_caixa2.xml_reader import parse_xml_files
from livro_caixa2.summarizer import gerar_resumo_por_nf
from livro_caixa2.excel_writer import salvar_excel_resumo


log = logging.getLogger(__name__)

class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(CONFIG.app_title)
        self.geometry(CONFIG.window_size)
        self.minsize(*CONFIG.min_size)

        # Estado
        self.arquivos_xml: list[str] = []
        self.pasta_xml: str = ""
        self.caminho_excel: str = ""
        self.abrir_ao_concluir = tk.BooleanVar(value=True)

        self._setup_theme()
        self._build_ui()

    # ----------------- UI -----------------
    def _setup_theme(self) -> None:
        style = ttk.Style(self)
        theme = "vista" if "vista" in style.theme_names() else "clam"
        style.theme_use(theme)
        style.configure("Card.TLabelframe", padding=12)
        style.configure("Card.TLabelframe.Label", font=("Segoe UI", 11, "bold"))
        style.configure("TButton", font=("Segoe UI", 10))
        style.configure("TLabel", font=("Segoe UI", 10))
        style.configure("TCheckbutton", font=("Segoe UI", 10))

    def _build_ui(self) -> None:
        pad = {'padx': 12, 'pady': 10}

        wrap = ttk.Frame(self); wrap.pack(fill="both", expand=True)
        ttk.Label(wrap, text="Conversor NF XML → Excel (Resumo por NF)", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=12, pady=(14, 8))

        # Seleção
        frm_sel = ttk.Labelframe(wrap, text="Seleção de arquivos", style="Card.TLabelframe"); frm_sel.pack(fill="x", padx=12, pady=6)
        row1 = ttk.Frame(frm_sel); row1.pack(fill="x", **pad)
        ttk.Button(row1, text="Selecionar PASTA de XMLs", command=self._escolher_pasta_xml).pack(side="left")
        self.lbl_pasta = ttk.Label(row1, text="Nenhuma pasta selecionada"); self.lbl_pasta.pack(side="left", padx=10)

        row2 = ttk.Frame(frm_sel); row2.pack(fill="x", **pad)
        ttk.Button(row2, text="Selecionar ARQUIVOS .xml", command=self._escolher_arquivos_xml).pack(side="left")
        self.lbl_arquivos = ttk.Label(row2, text="Nenhum arquivo selecionado"); self.lbl_arquivos.pack(side="left", padx=10)

        # Saída
        frm_out = ttk.Labelframe(wrap, text="Saída", style="Card.TLabelframe"); frm_out.pack(fill="x", padx=12, pady=6)
        row3 = ttk.Frame(frm_out); row3.pack(fill="x", **pad)
        ttk.Button(row3, text="Escolher 'Salvar como…'", command=self._escolher_excel_saida).pack(side="left")
        self.lbl_excel = ttk.Label(row3, text="(opcional) Se não escolher, salva na pasta dos XMLs"); self.lbl_excel.pack(side="left", padx=10)

        row4 = ttk.Frame(frm_out); row4.pack(fill="x", **pad)
        ttk.Checkbutton(row4, text="Abrir arquivo ao concluir", variable=self.abrir_ao_concluir).pack(side="left")

        # Progresso
        frm_prog = ttk.Labelframe(wrap, text="Progresso", style="Card.TLabelframe"); frm_prog.pack(fill="x", padx=12, pady=6)
        row5 = ttk.Frame(frm_prog); row5.pack(fill="x", **pad)
        self.progress = ttk.Progressbar(row5, mode="determinate"); self.progress.pack(fill="x", expand=True, side="left")
        self.lbl_prog = ttk.Label(row5, text="0%"); self.lbl_prog.pack(side="left", padx=8)

        # Log
        frm_log = ttk.Labelframe(wrap, text="Status", style="Card.TLabelframe"); frm_log.pack(fill="both", expand=True, padx=12, pady=6)
        self.txt_log = tk.Text(frm_log, height=10, wrap="word"); self.txt_log.pack(fill="both", expand=True, padx=10, pady=8)

        # Buttons
        frm_btns = ttk.Frame(wrap); frm_btns.pack(fill="x", padx=12, pady=(6, 14))
        self.btn_gerar = ttk.Button(frm_btns, text="Gerar Excel", command=self._on_gerar); self.btn_gerar.pack(side="right", padx=6)
        self.btn_limpar = ttk.Button(frm_btns, text="Limpar seleções", command=self._on_limpar); self.btn_limpar.pack(side="right", padx=6)

    # ----------------- Seletores -----------------
    def _escolher_pasta_xml(self) -> None:
        pasta = filedialog.askdirectory(title="Selecione a pasta com os XMLs")
        if pasta:
            self.pasta_xml = pasta
            self.arquivos_xml = []
            self.lbl_pasta.config(text=pasta)
            self.lbl_arquivos.config(text="(usando pasta, ignore ‘arquivos’)")
            self._log(f"Pasta selecionada: {pasta}")

    def _escolher_arquivos_xml(self) -> None:
        arquivos = filedialog.askopenfilenames(
            title="Selecione arquivos .xml",
            filetypes=[("Arquivos XML", "*.xml *.XML")]
        )
        if arquivos:
            self.arquivos_xml = list(arquivos)
            self.pasta_xml = ""
            self.lbl_arquivos.config(text=f"{len(self.arquivos_xml)} arquivo(s) selecionado(s)")
            self.lbl_pasta.config(text="(usando arquivos, ignore ‘pasta’)")
            self._log(f"{len(self.arquivos_xml)} arquivo(s) selecionado(s).")

    def _escolher_excel_saida(self) -> None:
        caminho = filedialog.asksaveasfilename(
            title="Salvar Excel como...",
            defaultextension=".xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")],
            initialfile=f"NF_Resumo_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if caminho:
            self.caminho_excel = caminho
            self.lbl_excel.config(text=caminho)
            self._log(f"Excel de saída: {caminho}")

    # ----------------- Ações -----------------
    def _on_limpar(self) -> None:
        self.arquivos_xml = []
        self.pasta_xml = ""
        self.caminho_excel = ""
        self.lbl_pasta.config(text="Nenhuma pasta selecionada")
        self.lbl_arquivos.config(text="Nenhum arquivo selecionado")
        self.lbl_excel.config(text="(opcional) Se não escolher, salva na pasta dos XMLs")
        self.progress["value"] = 0
        self.lbl_prog.config(text="0%")
        self.txt_log.delete("1.0", tk.END)
        self._log("Seleções limpas.")

    def _on_gerar(self) -> None:
        lista_arquivos: list[str] = []
        if self.pasta_xml:
            lista_arquivos = glob.glob(os.path.join(self.pasta_xml, "*.xml")) +                              glob.glob(os.path.join(self.pasta_xml, "*.XML"))
        elif self.arquivos_xml:
            lista_arquivos = self.arquivos_xml
        else:
            messagebox.showwarning("Atenção", "Escolha uma pasta de XMLs ou selecione arquivos .xml.")
            return

        if not lista_arquivos:
            messagebox.showwarning("Atenção", "Nenhum .xml encontrado/selecionado.")
            return

        if not self.caminho_excel:
            base_dir = self.pasta_xml if self.pasta_xml else os.path.dirname(lista_arquivos[0])
            nome = f"NF_Resumo_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            self.caminho_excel = os.path.join(base_dir, nome)
            self.lbl_excel.config(text=self.caminho_excel)
            self._log(f"Saída não informada. Usando: {self.caminho_excel}")

        self.btn_gerar.config(state="disabled")
        self.progress["value"] = 0
        self.lbl_prog.config(text="0%")
        self._log("Iniciando processamento...")

        t = threading.Thread(target=self._processar_thread, args=(lista_arquivos,))
        t.daemon = True
        t.start()

    def _processar_thread(self, lista_arquivos: list[str]) -> None:
        try:
            self._set_progress(5)
            self._log(f"Lendo {len(lista_arquivos)} XML(s)...")

            registros = parse_xml_files(lista_arquivos)

            self._set_progress(45)
            self._log("Gerando Resumo por NF...")
            visao = gerar_resumo_por_nf(registros)
            if visao is None or visao.empty:
                self._log("Nenhum registro válido encontrado.", erro=True)
                messagebox.showerror("Erro", "Nenhum registro válido encontrado.")
                return

            self._set_progress(70)
            self._log("Salvando Excel (Resumo por NF) com estilos...")
            save_path = salvar_excel_resumo(visao, self.caminho_excel)

            self.caminho_excel = save_path
            self._set_progress(100)
            self._log(f"Planilha gerada com sucesso:\n{self.caminho_excel}")
            messagebox.showinfo("Sucesso", f"Planilha gerada em:\n{self.caminho_excel}")

            if self.abrir_ao_concluir.get():
                self._abrir_arquivo(self.caminho_excel)

        except PermissionError as e:
            self._log(f"Permissão negada (arquivo aberto?): {e}", erro=True)
            messagebox.showerror("Permissão negada", "Feche o arquivo no Excel e tente novamente.")
        except Exception as e:
            log.exception("Erro no processamento: %s", e)
            self._log(f"Erro: {e}", erro=True)
            messagebox.showerror("Erro", str(e))
        finally:
            self.btn_gerar.config(state="normal")

    # ----------------- Utilidades UI -----------------
    def _log(self, msg: str, erro: bool=False) -> None:
        prefix = "[ERRO] " if erro else "[INFO] "
        self.txt_log.insert(tk.END, prefix + str(msg) + "\n")
        self.txt_log.see(tk.END)
        self.update_idletasks()

    def _set_progress(self, val: int) -> None:
        self.progress["value"] = val
        self.lbl_prog.config(text=f"{int(val)}%")
        self.update_idletasks()

    def _abrir_arquivo(self, caminho: str) -> None:
        try:
            if sys.platform.startswith("win"):
                os.startfile(caminho)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                import subprocess
                subprocess.call(["open", caminho])
            else:
                import subprocess
                subprocess.call(["xdg-open", caminho])
        except Exception as e:
            self._log(f"Não foi possível abrir o arquivo: {e}", erro=True)
