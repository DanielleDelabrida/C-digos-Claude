"""Janela simples: selecionar o PDF, gerar a matriz e abrir o Excel."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .extrator import TITULO, PdfSemTexto, extrair_paragrafos
from .matriz import caminho_saida_padrao, gerar_matriz


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Spec2Excel - Matriz de Responsabilidade")
        self.geometry("680x260")
        self.minsize(560, 240)
        self.pdf: Path | None = None
        self.xlsx: Path | None = None

        quadro = ttk.Frame(self, padding=16)
        quadro.pack(fill="both", expand=True)

        ttk.Label(quadro, text="Especificação técnica (PDF):", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        linha = ttk.Frame(quadro)
        linha.pack(fill="x", pady=(4, 12))
        self.var_pdf = tk.StringVar(value="Nenhum arquivo selecionado")
        ttk.Entry(linha, textvariable=self.var_pdf, state="readonly").pack(side="left", fill="x", expand=True)
        ttk.Button(linha, text="Selecionar PDF...", command=self.selecionar).pack(side="left", padx=(8, 0))

        botoes = ttk.Frame(quadro)
        botoes.pack(fill="x")
        self.bt_gerar = ttk.Button(botoes, text="Gerar Matriz", command=self.gerar, state="disabled")
        self.bt_gerar.pack(side="left")
        self.bt_abrir = ttk.Button(botoes, text="Abrir Excel", command=self.abrir, state="disabled")
        self.bt_abrir.pack(side="left", padx=8)
        self.bt_pasta = ttk.Button(botoes, text="Abrir pasta", command=self.abrir_pasta, state="disabled")
        self.bt_pasta.pack(side="left")

        self.progresso = ttk.Progressbar(quadro, mode="indeterminate")
        self.progresso.pack(fill="x", pady=(16, 6))
        self.var_status = tk.StringVar(value="Selecione o PDF da especificação.")
        ttk.Label(quadro, textvariable=self.var_status, wraplength=640).pack(anchor="w")

    # ----------------------------------------------------------------- ações
    def selecionar(self) -> None:
        caminho = filedialog.askopenfilename(
            title="Selecione a especificação técnica", filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")]
        )
        if caminho:
            self.pdf = Path(caminho)
            self.var_pdf.set(str(self.pdf))
            self.bt_gerar.config(state="normal")
            self.bt_abrir.config(state="disabled")
            self.bt_pasta.config(state="disabled")
            self.var_status.set("Pronto para gerar a matriz.")

    def gerar(self) -> None:
        if not self.pdf:
            return
        destino = filedialog.asksaveasfilename(
            title="Salvar matriz como",
            initialdir=str(self.pdf.parent),
            initialfile=caminho_saida_padrao(self.pdf).name,
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not destino:
            return
        self.bt_gerar.config(state="disabled")
        self.progresso.start(12)
        self.var_status.set("Lendo o PDF e montando a matriz...")
        threading.Thread(target=self._processar, args=(self.pdf, Path(destino)), daemon=True).start()

    def _processar(self, pdf: Path, destino: Path) -> None:
        try:
            paragrafos, paginas = extrair_paragrafos(pdf)
            gerar_matriz(paragrafos, destino, nome_pdf=pdf.name, total_paginas=paginas)
            n_tit = sum(1 for p in paragrafos if p.tipo == TITULO)
            msg = (
                f"Concluído: {len(paragrafos) - n_tit} requisitos e {n_tit} títulos de seção "
                f"extraídos de {paginas} páginas.\nSalvo em: {destino}"
            )
            self.after(0, self._concluir, destino, msg, None)
        except PdfSemTexto as e:
            self.after(0, self._concluir, None, "Não foi possível ler o PDF.", str(e))
        except PermissionError:
            self.after(0, self._concluir, None, "Erro ao salvar.",
                       f"Não foi possível salvar '{destino.name}'. Se ele estiver aberto no Excel, feche-o e tente de novo.")
        except Exception as e:  # noqa: BLE001 - qualquer erro vai para a tela
            self.after(0, self._concluir, None, "Erro ao processar o PDF.", f"{type(e).__name__}: {e}")

    def _concluir(self, destino: Path | None, status: str, erro: str | None) -> None:
        self.progresso.stop()
        self.bt_gerar.config(state="normal")
        self.var_status.set(status)
        if erro:
            messagebox.showerror("Spec2Excel", erro)
            return
        self.xlsx = destino
        self.bt_abrir.config(state="normal")
        self.bt_pasta.config(state="normal")

    def abrir(self) -> None:
        if self.xlsx and self.xlsx.exists():
            os.startfile(self.xlsx)  # type: ignore[attr-defined]  (Windows)

    def abrir_pasta(self) -> None:
        if self.xlsx:
            os.startfile(self.xlsx.parent)  # type: ignore[attr-defined]


def main() -> None:
    App().mainloop()


if __name__ == "__main__":
    main()
