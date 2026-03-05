import os
import glob
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import pandas as pd
import xmltodict

BG         = "#1e1e2e"
BG_CARD    = "#2a2a3e"
BG_ENTRY   = "#313145"
ACCENT     = "#7c6af7"
ACCENT_HOV = "#6a59e0"
TEXT       = "#cdd6f4"
TEXT_DIM   = "#6c7086"
SUCCESS    = "#a6e3a1"
ERROR      = "#f38ba8"
WARN       = "#fab387"
FONT_UI    = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_TITLE = ("Segoe UI", 14, "bold")
FONT_LOG   = ("Consolas", 9)


def flatten(d: dict, parent: str = '', sep: str = '_') -> dict:
    items = {}
    for k, v in d.items():
        key = f"{parent}{sep}{k}" if parent else k
        if isinstance(v, dict):
            items.update(flatten(v, key, sep=sep))
        elif isinstance(v, list):
            if all(not isinstance(i, dict) for i in v):
                items[key] = "|".join(map(str, v))
            else:
                for idx, elt in enumerate(v, 1):
                    if isinstance(elt, dict):
                        items.update(flatten(elt, f"{key}{sep}{idx}", sep=sep))
                    else:
                        items[f"{key}{sep}{idx}"] = elt
        else:
            items[key] = v
    return items


def processar(folder, output_file, log, on_progress):
    xml_files = glob.glob(os.path.join(folder, "*.xml"))
    total = len(xml_files)
    log(f"info|Encontrados {total} arquivos XML em:  {folder}\n")

    records = []
    for i, path in enumerate(xml_files, 1):
        nome = os.path.basename(path)
        log(f"dim|Processando ({i}/{total}): {nome}")
        on_progress(i / total * 100)
        try:
            with open(path, "r", encoding="utf-8") as f:
                doc = xmltodict.parse(f.read())
        except Exception as e:
            log(f"error|Ignorando '{nome}': {e}")
            continue

        if "nfeProc" in doc:
            proc = doc["nfeProc"]
            infNFe = proc["NFe"]["infNFe"]
            header = flatten(infNFe)
            if "protNFe" in proc:
                header.update(flatten(proc["protNFe"]["infProt"]))
            dets = infNFe.get("det", [])
            if isinstance(dets, dict):
                dets = [dets]
            for det in dets:
                rec = header.copy()
                rec.update(flatten(det))
                rec["__arquivo__"] = nome
                records.append(rec)
        elif "procEventoNFe" in doc:
            proc = doc["procEventoNFe"]
            evt = proc["envEvento"]["evento"]["infEvento"]
            ret = proc["retEnvEvento"]["retEvento"]["infEvento"]
            rec = flatten(evt)
            rec.update(flatten(ret))
            rec["__arquivo__"] = nome
            records.append(rec)
        else:
            rec = flatten(doc)
            rec["__arquivo__"] = nome
            records.append(rec)

    df = pd.DataFrame(records)
    df.to_excel(output_file, index=False)
    log(f"success|Concluído!  {df.shape[0]} linhas × {df.shape[1]} colunas\n  {output_file}")
    return output_file


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Processador de XMLs NF-e")
        self.configure(bg=BG)
        self.resizable(False, False)
        self._style()
        self._build()
        self._center()

    def _center(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    def _style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("TProgressbar",
                     troughcolor=BG_CARD,
                     background=ACCENT,
                     bordercolor=BG_CARD,
                     lightcolor=ACCENT,
                     darkcolor=ACCENT,
                     thickness=6)

    def _build(self):
        header = tk.Frame(self, bg=BG_CARD, pady=18)
        header.pack(fill="x")
        tk.Label(header, text="Processador de XMLs NF-e",
                 bg=BG_CARD, fg=TEXT, font=FONT_TITLE).pack()
        tk.Label(header, text="Converte arquivos XML fiscais para Excel",
                 bg=BG_CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(pady=(2, 0))

        tk.Frame(self, bg=ACCENT, height=2).pack(fill="x")

        card = tk.Frame(self, bg=BG, padx=24, pady=20)
        card.pack(fill="x")

        tk.Label(card, text="Pasta de XMLs", bg=BG, fg=TEXT_DIM,
                 font=("Segoe UI", 8)).pack(anchor="w")

        row = tk.Frame(card, bg=BG)
        row.pack(fill="x", pady=(4, 0))

        self.entry_folder = tk.Entry(row, bg=BG_ENTRY, fg=TEXT, insertbackground=TEXT,
                                     relief="flat", font=FONT_UI, bd=0)
        self.entry_folder.pack(side="left", fill="x", expand=True, ipady=8, ipadx=6)

        self._btn_browse = self._flat_btn(row, "  Procurar  ", self._escolher_pasta,
                                           bg=BG_CARD, fg=TEXT)
        self._btn_browse.pack(side="left", padx=(8, 0))

        tk.Label(card, text="Salvar Excel em", bg=BG, fg=TEXT_DIM,
                 font=("Segoe UI", 8)).pack(anchor="w", pady=(14, 0))

        row2 = tk.Frame(card, bg=BG)
        row2.pack(fill="x", pady=(4, 0))

        self.entry_output = tk.Entry(row2, bg=BG_ENTRY, fg=TEXT, insertbackground=TEXT,
                                     relief="flat", font=FONT_UI, bd=0)
        self.entry_output.pack(side="left", fill="x", expand=True, ipady=8, ipadx=6)

        self._btn_output = self._flat_btn(row2, "  Procurar  ", self._escolher_saida,
                                           bg=BG_CARD, fg=TEXT)
        self._btn_output.pack(side="left", padx=(8, 0))

        btn_frame = tk.Frame(self, bg=BG, pady=16)
        btn_frame.pack()

        self.btn_processar = self._flat_btn(btn_frame, "  Processar  ", self._iniciar,
                                             bg=ACCENT, fg="white", font=FONT_BOLD,
                                             padx=24, pady=10)
        self.btn_processar.pack()

        prog_frame = tk.Frame(self, bg=BG, padx=24)
        prog_frame.pack(fill="x")
        self.progress = ttk.Progressbar(prog_frame, mode="determinate", style="TProgressbar")
        self.progress.pack(fill="x", pady=(0, 12))

        log_frame = tk.Frame(self, bg=BG_CARD, padx=2, pady=2)
        log_frame.pack(fill="both", expand=True, padx=24, pady=(0, 20))

        self.log_box = scrolledtext.ScrolledText(
            log_frame, bg=BG_CARD, fg=TEXT, insertbackground=TEXT,
            font=FONT_LOG, relief="flat", state="disabled",
            width=82, height=18, bd=0,
            selectbackground=ACCENT, selectforeground="white"
        )
        self.log_box.pack(fill="both", expand=True)

        self.log_box.tag_configure("info",    foreground=TEXT)
        self.log_box.tag_configure("dim",     foreground=TEXT_DIM)
        self.log_box.tag_configure("success", foreground=SUCCESS)
        self.log_box.tag_configure("error",   foreground=ERROR)
        self.log_box.tag_configure("warn",    foreground=WARN)

    def _flat_btn(self, parent, text, cmd, bg=BG_CARD, fg=TEXT,
                   font=FONT_UI, padx=12, pady=6):
        btn = tk.Label(parent, text=text, bg=bg, fg=fg, font=font,
                        cursor="hand2", padx=padx, pady=pady)
        btn.bind("<Button-1>", lambda e: cmd())
        btn.bind("<Enter>",    lambda e: btn.configure(bg=ACCENT_HOV if bg == ACCENT else BG_ENTRY))
        btn.bind("<Leave>",    lambda e: btn.configure(bg=bg))
        return btn

    def _escolher_pasta(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta com os XMLs")
        if pasta:
            self.entry_folder.delete(0, tk.END)
            self.entry_folder.insert(0, pasta)
            if not self.entry_output.get().strip():
                self.entry_output.delete(0, tk.END)
                self.entry_output.insert(0, pasta)

    def _escolher_saida(self):
        arquivo = filedialog.asksaveasfilename(
            title="Salvar Excel como",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="nfe_data_por_item.xlsx",
        )
        if arquivo:
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, arquivo)

    def _log(self, texto):
        tag, _, msg = texto.partition("|")
        self.log_box.configure(state="normal")
        self.log_box.insert(tk.END, msg + "\n", tag)
        self.log_box.see(tk.END)
        self.log_box.configure(state="disabled")

    def _set_progress(self, val):
        self.progress["value"] = val

    def _iniciar(self):
        folder = self.entry_folder.get().strip()
        output = self.entry_output.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showerror("Erro", "Selecione uma pasta de XMLs válida.")
            return
        if not output:
            messagebox.showerror("Erro", "Informe onde salvar o arquivo Excel.")
            return

        self.btn_processar.configure(text="  Processando...  ", fg=TEXT_DIM)
        self.btn_processar.unbind("<Button-1>")
        self.progress["value"] = 0
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", tk.END)
        self.log_box.configure(state="disabled")

        def tarefa():
            try:
                processar(
                    folder,
                    output,
                    lambda t: self.after(0, self._log, t),
                    lambda v: self.after(0, self._set_progress, v),
                )
            except Exception as e:
                self.after(0, messagebox.showerror, "Erro", str(e))
            finally:
                def restaurar():
                    self.btn_processar.configure(text="  Processar  ", fg="white")
                    self.btn_processar.bind("<Button-1>", lambda e: self._iniciar())
                self.after(0, restaurar)

        threading.Thread(target=tarefa, daemon=True).start()


if __name__ == "__main__":
    App().mainloop()
