"""Interfaccia per convertire un allegato Allmakes alla volta."""

import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from converter import ConversionError, read_allmakes, write_atomic


TITLE = "Convertitore Allmakes"
APP_DATA = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "Library" / "Application Support")
SETTINGS = APP_DATA / "Landyparts" / "percorso-cube.txt"


class App:
    def __init__(self, root):
        self.root = root
        self.conversion = None
        self.destination = None
        try:
            saved_path = Path(SETTINGS.read_text(encoding="utf-8").strip())
            if saved_path.is_absolute() and saved_path.suffix.lower() == ".txt":
                self.destination = saved_path
        except (OSError, UnicodeError):
            pass

        root.title(TITLE)
        root.minsize(510, 290)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)

        panel = ttk.Frame(root, padding=22)
        panel.grid(sticky="nsew")
        panel.columnconfigure(0, weight=1)
        ttk.Button(panel, text="Scegli Excel Allmakes…", command=self.select_source).grid(sticky="w")

        self.summary = tk.StringVar(value="Seleziona il riepilogo .xlsx ricevuto da Allmakes.")
        ttk.Label(panel, textvariable=self.summary, wraplength=460).grid(
            row=1, columnspan=2, sticky="w", pady=(12, 14)
        )

        ttk.Separator(panel).grid(row=2, columnspan=2, sticky="ew", pady=(0, 12))
        self.path_text = tk.StringVar()
        ttk.Label(panel, textvariable=self.path_text, wraplength=385).grid(row=3, sticky="w")
        ttk.Button(panel, text="Cambia…", command=self.choose_destination).grid(
            row=3, column=1, sticky="e", padx=(12, 0)
        )
        self.show_destination()

        self.prepare_button = ttk.Button(panel, text="Prepara file per Cube", command=self.prepare)
        self.prepare_button.grid(row=4, columnspan=2, sticky="w", pady=(14, 8))
        self.prepare_button.state(["disabled"])

        self.status = tk.StringVar()
        ttk.Label(panel, textvariable=self.status, wraplength=460).grid(
            row=5, columnspan=2, sticky="w"
        )

    def show_destination(self):
        self.path_text.set(str(self.destination) if self.destination else "File TXT per Cube da scegliere")

    def select_source(self):
        path = filedialog.askopenfilename(
            parent=self.root, title="Scegli il riepilogo Allmakes",
            filetypes=[("Riepiloghi Excel", "*.xlsx")],
        )
        if not path:
            return

        self.conversion = None
        self.prepare_button.state(["disabled"])
        self.status.set("")
        self.summary.set(Path(path).name)
        try:
            self.conversion = read_allmakes(Path(path))
        except (ConversionError, OSError) as error:
            self.status.set(f"Conversione interrotta. Il TXT di Cube conserva il contenuto precedente.\n{error}")
            return

        number = self.conversion.reference or "—"
        total = f"{self.conversion.goods_total:,.2f}".translate(str.maketrans(",.", ".,"))
        self.summary.set(
            f"{Path(path).name}\n"
            f"Spedizione {number} · {len(self.conversion.lines)} righe · {self.conversion.quantity} pezzi\n"
            f"Totale merce  {total} €"
        )
        self.prepare_button.state(["!disabled"])

    def choose_destination(self):
        current = self.destination
        chosen = filedialog.asksaveasfilename(
            parent=self.root, title="Imposta il percorso del TXT in Business Cube",
            initialdir=str(current.parent if current else Path.home()),
            initialfile=current.name if current else "allmakes-cube.txt",
            defaultextension=".txt", filetypes=[("Testo per Business Cube", "*.txt")],
            confirmoverwrite=False,
        )
        if not chosen:
            return False
        path = Path(chosen)
        if path.suffix.lower() != ".txt" or not path.is_absolute():
            messagebox.showerror(TITLE, "Scegli un percorso completo per un file .txt.", parent=self.root)
            return False
        self.destination = path
        self.show_destination()
        self.status.set("")
        try:
            SETTINGS.parent.mkdir(parents=True, exist_ok=True)
            write_atomic(SETTINGS, str(path).encode("utf-8"))
        except OSError:
            self.status.set("Il percorso è attivo per questa sessione. Impossibile salvare la preferenza.")
        return True

    def prepare(self):
        if self.conversion is None:
            return
        if self.destination is None and not self.choose_destination():
            return
        try:
            write_atomic(self.destination, self.conversion.cube_bytes())
        except OSError as error:
            self.status.set(
                "Scrittura interrotta. Un eventuale TXT precedente è ancora presente. "
                f"Controlla il percorso e chiudi il file se è aperto.\n{error}"
            )
            return
        self.status.set("TXT pronto. Importalo nel corpo del documento in Business Cube.")


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
