# -*- coding: utf-8 -*-
r"""
State Log Viewer — lecture TSV + tableau avec filtres par colonne
- Lit S:\23-PYT_CHECK\TRACABILITY\state_log.txt (TSV, append-only)
- Affiche un instantané (pas d'auto refresh)
- Clic en-tête => filtre valeurs uniques
- Bouton "MàJ" => défiltre + recharge (nouvelle photo du TXT)
- Auto-ajustement colonnes + fenêtre
- En-têtes jaunes + 15 couleurs pastels, 1 couleur fixe par PROJECT
- Colonnes centrées : PROJECT, DRAWING, REV, DATE, ISSUE, STATE, USER, DATETIME, OLD_STATE, NEW_STATE
- Bordures verticales plus visibles (gris clair). Note : les pointillés ne sont pas supportés nativement par ttk.Treeview.
"""

import csv
import os
import re
import sys
import zlib
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import tkinter.font as tkfont

# --- CONFIG -------------------------------------------------------------------
LOG_PATH_DEFAULT = r"S:\09-EXCHG_BE\02-ENG-CLIENTS\11-BE\1-Projets\TRACABILITY\state_log.txt"

HEADERS_ALL = [
    "PROJECT", "DRAWING", "SKID", "DISCIPLINE", "TYPE", "NUMBER", "CUSTNUMBER",
    "DESIGNATION", "REV", "DATE", "ISSUE", "STATE", "FOLDER", "DESCRIPTION",
    "USER", "DATETIME", "OLD_STATE", "NEW_STATE"
]
N_COLS = len(HEADERS_ALL)

HEADERS_SHOW = [
    "PROJECT", "DRAWING", "DESIGNATION", "REV", "DATE", "ISSUE", "STATE",
    "USER", "DATETIME", "OLD_STATE", "NEW_STATE"
]
SHOW_TO_ALL_IDX = [HEADERS_ALL.index(h) for h in HEADERS_SHOW]
PROJECT_ALL_IDX = HEADERS_ALL.index("PROJECT")

# colonnes à centrer
CENTER_COLS = {
    "PROJECT", "DRAWING", "REV", "DATE", "ISSUE", "STATE",
    "USER", "DATETIME", "OLD_STATE", "NEW_STATE"
}

MEASURE_SAMPLE = 800


# --- UTILS --------------------------------------------------------------------
def read_tsv(path):
    if not os.path.exists(path):
        raise FileNotFoundError(path)

    def _read(encoding):
        rows = []
        with open(path, "r", encoding=encoding, newline="") as f:
            rdr = csv.reader(f, delimiter="\t")
            for row in rdr:
                if not row:
                    continue
                if len(row) < N_COLS:
                    row = row + [""] * (N_COLS - len(row))
                elif len(row) > N_COLS:
                    row = row[:N_COLS]
                rows.append(row)
        return rows

    try:
        return _read("utf-8")
    except UnicodeDecodeError:
        return _read("cp1252")


def unique_values(rows, col_index_all):
    vals = {r[col_index_all] for r in rows}
    return sorted(vals, key=lambda x: (x == "", str(x).lower()))


# --- DIALOGUE DE FILTRE --------------------------------------------------------
class FilterDialog(tk.Toplevel):
    def __init__(self, master, column_name, values, preselected=None):
        super().__init__(master)
        self.title(f"Filtrer: {column_name}")
        self.resizable(True, True)
        self.grab_set()
        self.selected = set(preselected or set(values))
        self.values = values

        frm_top = ttk.Frame(self); frm_top.pack(fill="x", padx=10, pady=(10, 5))
        ttk.Label(frm_top, text=f"Colonne : {column_name}").pack(side="left")
        ttk.Button(frm_top, text="Tout cocher", command=self.check_all).pack(side="right", padx=(5, 0))
        ttk.Button(frm_top, text="Tout décocher", command=self.uncheck_all).pack(side="right")

        frm_mid = ttk.Frame(self); frm_mid.pack(fill="both", expand=True, padx=10, pady=5)
        canvas = tk.Canvas(frm_mid, borderwidth=0, highlightthickness=0)
        vsb = ttk.Scrollbar(frm_mid, orient="vertical", command=canvas.yview)
        self.inner = ttk.Frame(canvas)
        self.inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.inner, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.var_by_value = {}
        for v in values:
            var = tk.BooleanVar(value=(v in self.selected))
            self.var_by_value[v] = var
            txt = v if v != "" else "⟂ (vide)"
            ttk.Checkbutton(self.inner, text=txt, variable=var).pack(anchor="w", padx=2, pady=1)

        frm_bot = ttk.Frame(self); frm_bot.pack(fill="x", padx=10, pady=(5, 10))
        ttk.Button(frm_bot, text="Annuler", command=self.on_cancel).pack(side="right")
        ttk.Button(frm_bot, text="OK", command=self.on_ok).pack(side="right", padx=5)

        self.minsize(360, 300)
        self.geometry("420x420+200+120")

    def check_all(self):
        for var in self.var_by_value.values():
            var.set(True)

    def uncheck_all(self):
        for var in self.var_by_value.values():
            var.set(False)

    def on_ok(self):
        self.selected = {v for v, var in self.var_by_value.items() if var.get()}
        self.destroy()

    def on_cancel(self):
        self.selected = None
        self.destroy()


# --- APPLICATION ---------------------------------------------------------------
class StateLogViewer(tk.Tk):
    def __init__(self, path=LOG_PATH_DEFAULT):
        super().__init__()
        self.title("State Log Viewer")

        self.geometry("1060x620+80+60")
        self.minsize(860, 500)

        # Styles (clam = personnalisable)
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        # En-têtes jaunes
        self.style.configure("Treeview.Heading", background="#FFF4A3", foreground="black")
        self.style.map("Treeview.Heading", background=[("active", "#FFE97A")])

        # Renforcer les séparateurs verticaux (solides gris clair)
        self.style.configure("Treeview",
                             bordercolor="#D3D3D3",
                             lightcolor="#D3D3D3",
                             darkcolor="#D3D3D3",
                             fieldbackground="SystemWindow")

        # 15 couleurs pastels
        self.palette = [
            "#E8F6E8", "#E8F1FF", "#E8FFF8", "#FFF0E6", "#F2ECFF",
            "#F0F8E8", "#E8F8FF", "#FFF7E6", "#FDE8F2", "#EAF0FF",
            "#E8FFE0", "#E9F7F6", "#F5F0FF", "#FFEFE8", "#E8EEF8",
        ]

        self.path = path
        self.all_rows = []
        self.view_rows = []
        self.filters = {}

        # Barre haut
        top = ttk.Frame(self); top.pack(fill="x", padx=10, pady=8)
        self.path_var = tk.StringVar(value=self.path)
        ttk.Entry(top, textvariable=self.path_var).pack(side="left", fill="x", expand=True)
        ttk.Button(top, text="Parcourir…", command=self.browse).pack(side="left", padx=5)

        # Info filtres
        self.filters_var = tk.StringVar(value="Filtres : Aucun")
        ttk.Label(self, textvariable=self.filters_var, foreground="#444").pack(anchor="w", padx=12, pady=(0, 6))

        # Table
        center = ttk.Frame(self); center.pack(fill="both", expand=True, padx=10)
        self.tree = ttk.Treeview(center, columns=HEADERS_SHOW, show="headings")
        self.tree.pack(fill="both", expand=True)

        # Scrollbars
        self.vsb = ttk.Scrollbar(self.tree, orient="vertical", command=self.tree.yview)
        self.hsb = ttk.Scrollbar(self.tree, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=self.vsb.set, xscrollcommand=self.hsb.set)
        self.vsb.pack(side="right", fill="y")
        self.hsb.pack(side="bottom", fill="x")

        # Police pour mesures
        self.font = tkfont.nametofont("TkDefaultFont")

        # Entêtes + largeur + ancrage des colonnes
        for col in HEADERS_SHOW:
            self.tree.heading(col, text=col, anchor="center" if col in CENTER_COLS else "w")
            self.tree.column(
                col,
                anchor=("center" if col in CENTER_COLS else "w"),
                width=120
            )
        self.tree.bind("<Button-1>", self.on_tree_click_header)

        # Tags couleur (c0..c14)
        for i, col in enumerate(self.palette):
            self.tree.tag_configure(f"c{i}", background=col)

        # Bas : bouton MàJ centré
        bottom = ttk.Frame(self); bottom.pack(fill="x", padx=10, pady=10)
        ttk.Button(bottom, text="MàJ (défiltrer + recharger)", command=self.reload_and_reset).pack()

        # Chargement initial
        try:
            self.load_file(self.path)
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible de lire le fichier :\n{e}")
        self.apply_filters_and_refresh()

    # --- Helpers UI ------------------------------------------------------------
    def char_px(self, s: str) -> int:
        return self.font.measure(s)

    def autosize_columns(self):
        MIN_W = {
            "PROJECT": 120, "DRAWING": 260, "DESIGNATION": 300, "REV": 70,
            "DATE": 110, "ISSUE": 90, "STATE": 90, "USER": 140,
            "DATETIME": 160, "OLD_STATE": 90, "NEW_STATE": 90
        }
        MAX_W = {
            "PROJECT": 260, "DRAWING": 540, "DESIGNATION": 780, "REV": 120,
            "DATE": 160, "ISSUE": 160, "STATE": 160, "USER": 260,
            "DATETIME": 240, "OLD_STATE": 130, "NEW_STATE": 130
        }
        PAD = 18

        widths = {}
        sample = self.view_rows[:MEASURE_SAMPLE]
        for vis_idx, col in enumerate(HEADERS_SHOW):
            idx_all = SHOW_TO_ALL_IDX[vis_idx]
            header_px = self.char_px(col) + PAD
            cell_px = header_px
            for r in sample:
                cell_px = max(cell_px, self.char_px(str(r[idx_all])) + PAD)
            w = max(MIN_W.get(col, 100), min(cell_px, MAX_W.get(col, 300)))
            widths[col] = w
            self.tree.column(col, width=w)

        total_cols = sum(widths.values())
        chrome = 40
        desired = total_cols + chrome

        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        max_w = max(900, int(screen_w * 0.95))

        if desired < max_w:
            grow = max_w - desired
            last_col = HEADERS_SHOW[-1]
            self.tree.column(last_col, width=widths[last_col] + grow)
            desired = max_w

        cur_h = max(520, self.winfo_height())
        geo = self.winfo_geometry()
        m = re.match(r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", geo)
        x, y = (int(m.group(3)), int(m.group(4))) if m else (80, 60)
        self.geometry(f"{min(desired, max_w)}x{cur_h}+{x}+{y}")
        self.update_idletasks()

    # --- Data I/O --------------------------------------------------------------
    def browse(self):
        p = filedialog.askopenfilename(
            title="Choisir state_log.txt",
            initialdir=os.path.dirname(self.path_var.get() or LOG_PATH_DEFAULT),
            filetypes=[("TSV", "*.txt"), ("TSV", "*.tsv"), ("Tous", "*.*")],
        )
        if p:
            self.path_var.set(p)
            self.path = p
            self.reload_and_reset()

    def load_file(self, path):
        self.all_rows = read_tsv(path)

    def reload_and_reset(self):
        try:
            self.filters.clear()
            self.load_file(self.path_var.get())
            self.apply_filters_and_refresh()
        except Exception as e:
            messagebox.showerror("Erreur", f"Recharge impossible :\n{e}")

    # --- Filtres ---------------------------------------------------------------
    def on_tree_click_header(self, event):
        if self.tree.identify("region", event.x, event.y) != "heading":
            return
        col_id = self.tree.identify_column(event.x)
        try:
            visible_idx = int(col_id.replace("#", "")) - 1
        except Exception:
            return
        if not (0 <= visible_idx < len(HEADERS_SHOW)):
            return
        self.open_filter_dialog(SHOW_TO_ALL_IDX[visible_idx])

    def open_filter_dialog(self, col_index_all):
        col_name = HEADERS_ALL[col_index_all]
        vals = unique_values(self.all_rows, col_index_all)
        pre = self.filters.get(col_index_all, set(vals))
        dlg = FilterDialog(self, col_name, vals, preselected=pre)
        self.wait_window(dlg)
        if dlg.selected is None:
            return
        self.filters[col_index_all] = set(dlg.selected)
        if len(self.filters[col_index_all]) == len(vals):
            self.filters.pop(col_index_all, None)
        self.apply_filters_and_refresh()

    # --- Rendu -----------------------------------------------------------------
    def _project_to_tag(self, project: str) -> str:
        try:
            key = project.encode("utf-8")
        except Exception:
            key = str(project).encode("utf-8", errors="ignore")
        idx = zlib.crc32(key) % len(self.palette)
        return f"c{idx}"

    def apply_filters_and_refresh(self):
        rows = self.all_rows
        for col_idx_all, allowed in self.filters.items():
            rows = [r for r in rows if r[col_idx_all] in allowed]
        self.view_rows = rows
        self.refresh_tree()

        if not self.filters:
            self.filters_var.set("Filtres : Aucun")
        else:
            parts = [f"{HEADERS_ALL[idx]} ({len(v)} sel.)" for idx, v in sorted(self.filters.items())]
            self.filters_var.set("Filtres : " + " | ".join(parts))

        self.autosize_columns()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for r in self.view_rows:
            project = r[PROJECT_ALL_IDX]
            tag = self._project_to_tag(project)
            row_visible = [r[i] for i in SHOW_TO_ALL_IDX]
            self.tree.insert("", "end", values=row_visible, tags=(tag,))


def main():
    path = LOG_PATH_DEFAULT
    if len(sys.argv) > 1:
        path = sys.argv[1]
    app = StateLogViewer(path=path)
    app.mainloop()


if __name__ == "__main__":
    main()
