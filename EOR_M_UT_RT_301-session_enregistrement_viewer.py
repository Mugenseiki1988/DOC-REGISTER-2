# -*- coding: utf-8 -*-
r"""
Session Log Viewer — lecture TSV + tableau avec filtres/tri
+ Correction d’affichage : "sauvegarde" -> "sauvegarde sans modif ligne" (règle héritée)
+ Onglet "Paramètres" (choix du chemin + "Filtres maîtres" persistants pour la session)
+ Filtres maîtres = d’apparat (masquage de colonnes + valeurs exclues par colonne via sélecteur)
+ Menu clic-droit: Copier cellule / Copier ligne / Copier sélection / Copier colonne visible
+ Indicateur d’actualité (point vert/rouge/gris) avec sondage disque toutes les 30 s (mtime + taille)

- Lit S:\23-PYT_CHECK\0_TRACABILITY\session_enregistrement.txt (TSV, append-only)
- Construit PROJECT = préfixe de DRAWING avant le premier '-'
- En-têtes cliquables => dialogue de filtre (Tout cocher / Tout décocher / Filtrer sur mots-clés)
- Barre d’outils haut "Win95": tri (colonne + asc/desc), MàJ
- Colonne No Ligne
- Auto-ajustement colonnes + fenêtre (sans forcer la hauteur)

Notes spécifiques à cette version :
- La colonne "TRACE" et toute la logique de retraçage ont été retirées.
- Les lignes dont PROJECT == "EOR" sont définitivement exclues à la lecture.
- Les colonnes "CODE UNIQUE VIE LIGNE" et "INHERITED CODE UNIQUE VIE LIGNE" ne sont plus affichées dans l’UI.
"""

import csv
import os
import re
import sys
import zlib
from collections import defaultdict
from datetime import datetime

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import tkinter.font as tkfont

# --- CONFIG -------------------------------------------------------------------
LOG_PATH_DEFAULT = r"S:\23-PYT_CHECK\0_TRACABILITY\session_enregistrement.txt"
POLL_INTERVAL_MS = 30_000  # Sondage fichier toutes les 30 secondes

# Colonnes natives du fichier (ordre réel du TXT)
HEADERS_RAW = [
    "DRAWING","SKID","DISCIPLINE","TYPE","NUMBER","CUSTNUMBER","DESIGNATION",
    "REV","DATE","ISSUE","STATE","FOLDER","DESCRIPTION",
    "UTILISATEUR_LIGNE","CODE UNIQUE VIE LIGNE","SESSION",
    "UTILISATEUR_SESSION","INHERITED CODE UNIQUE VIE LIGNE",
    "INHERITED_UTILISATEUR_SESSION","HORODATAGE_SESSION",
    "STATUT_NATURE_VARIATION","CONCATENE"
]
N_COLS_RAW = len(HEADERS_RAW)

# Lignes à exclure du viewer (pré-squeeze)
EXCLUDED_STATUSES = set()
STATUS_RAW_IDX = HEADERS_RAW.index("STATUT_NATURE_VARIATION")

# Colonnes exposées par le viewer (avec PROJECT calculé)
NO_LIGNE_COL = "No Ligne"
HEADERS_ALL = ["PROJECT"] + HEADERS_RAW

# --- Colonnes par défaut à afficher (sans TRACE, sans CODE.../INHERITED CODE...) ---
DEFAULT_HEADERS_SHOW = [
    NO_LIGNE_COL,
    "PROJECT", "DRAWING", "DESIGNATION", "REV", "DATE", "ISSUE", "STATE",
    "UTILISATEUR_SESSION", "HORODATAGE_SESSION",
    "STATUT_NATURE_VARIATION"
]

# colonnes à centrer
CENTER_COLS = {
    NO_LIGNE_COL, "PROJECT", "DRAWING", "REV", "DATE", "ISSUE", "STATE",
    "UTILISATEUR_SESSION", "HORODATAGE_SESSION", "STATUT_NATURE_VARIATION"
}

# Index utilitaires dans HEADERS_ALL
PROJECT_ALL_IDX        = HEADERS_ALL.index("PROJECT")
DRAWING_ALL_IDX        = HEADERS_ALL.index("DRAWING")
CODE_ALL_IDX           = HEADERS_ALL.index("CODE UNIQUE VIE LIGNE")
INH_CODE_ALL_IDX       = HEADERS_ALL.index("INHERITED CODE UNIQUE VIE LIGNE")
USER_SESSION_ALL_IDX   = HEADERS_ALL.index("UTILISATEUR_SESSION")
CONCATENE_ALL_IDX      = HEADERS_ALL.index("CONCATENE")
HORO_ALL_IDX           = HEADERS_ALL.index("HORODATAGE_SESSION")
STATUS_ALL_IDX         = HEADERS_ALL.index("STATUT_NATURE_VARIATION")

MEASURE_SAMPLE = 800

# --- UTILS --------------------------------------------------------------------
def _norm(s: str) -> str:
    return (s or "").strip()

def _parse_ts(s: str):
    s = _norm(s)
    try:
        return datetime.strptime(s, "%Y-%m-%d %H:%M:%S")
    except Exception:
        return s

def read_tsv_with_project(path):
    """Lit le TSV, construit PROJECT, applique pré-squeeze sur STATUT_NATURE_VARIATION
       et exclut définitivement les projets 'EOR'."""
    if not os.path.exists(path):
        raise FileNotFoundError(path)

    def _read(encoding):
        rows = []
        with open(path, "r", encoding=encoding, newline="") as f:
            rdr = csv.reader(f, delimiter="\t")
            for row in rdr:
                if not row:
                    continue
                if len(row) < N_COLS_RAW:
                    row = row + [""] * (N_COLS_RAW - len(row))
                elif len(row) > N_COLS_RAW:
                    row = row[:N_COLS_RAW]
                row = [(c or "").strip() for c in row]

                status = row[STATUS_RAW_IDX]
                if status.casefold() in EXCLUDED_STATUSES:
                    continue

                drawing = row[HEADERS_RAW.index("DRAWING")]
                project = drawing.split("-")[0] if drawing else ""

                # Exclusion permanente des projets EOR
                if project == "EOR":
                    continue

                rows.append([project] + row)  # PROJECT + colonnes natives
        return rows

    try:
        return _read("utf-8")
    except UnicodeDecodeError:
        return _read("cp1252")

def unique_values(rows, col_index_all):
    vals = {r[col_index_all] for r in rows}
    return sorted(vals, key=lambda x: (x == "", str(x).lower()))

# --- DIALOGUE DE FILTRE PAR ENTÊTE --------------------------------------------
class FilterDialog(tk.Toplevel):
    def __init__(self, master, column_name, values, preselected=None):
        super().__init__(master)
        self.title(f"Filtrer: {column_name}")
        self.resizable(True, True)
        self.grab_set()
        self.values_all = list(values)
        self.selected = set(preselected or set(values))
        self.var_by_value = {}

        frm_top = ttk.Frame(self); frm_top.pack(fill="x", padx=10, pady=(10, 5))
        ttk.Label(frm_top, text=f"Colonne : {column_name}").pack(side="left")
        ttk.Button(frm_top, text="Tout cocher", command=self.check_all).pack(side="right", padx=(5, 0))
        ttk.Button(frm_top, text="Tout décocher", command=self.uncheck_all).pack(side="right")

        frm_filter = ttk.Frame(self); frm_filter.pack(fill="x", padx=10, pady=(4, 4))
        ttk.Label(frm_filter, text="Filtrer sur (mots-clés) :").pack(side="left")
        self.entry_filter = ttk.Entry(frm_filter, width=30)
        self.entry_filter.pack(side="left", padx=6, fill="x", expand=True)
        ttk.Button(frm_filter, text="Appliquer", command=self.apply_text_filter).pack(side="left")
        self.entry_filter.bind("<Return>", lambda e: self.apply_text_filter())

        frm_mid = ttk.Frame(self); frm_mid.pack(fill="both", expand=True, padx=10, pady=5)
        self.canvas = tk.Canvas(frm_mid, borderwidth=0, highlightthickness=0)
        vsb = ttk.Scrollbar(frm_mid, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        frm_bot = ttk.Frame(self); frm_bot.pack(fill="x", padx=10, pady=(5, 10))
        ttk.Button(frm_bot, text="Annuler", command=self.on_cancel).pack(side="right")
        ttk.Button(frm_bot, text="OK", command=self.on_ok).pack(side="right", padx=5)

        self.minsize(380, 360)
        self.geometry("460x460+200+120")

        self.populate_checks(self.values_all)

    def populate_checks(self, values):
        for w in list(self.inner.children.values()):
            w.destroy()
        self.var_by_value.clear()
        for v in values:
            var = tk.BooleanVar(value=(v in self.selected))
            self.var_by_value[v] = var
            txt = v if v != "" else "⟂ (vide)"
            ttk.Checkbutton(self.inner, text=txt, variable=var).pack(anchor="w", padx=2, pady=1)

    def apply_text_filter(self):
        text = self.entry_filter.get().strip().lower()
        if not text:
            vals = self.values_all
        else:
            keys = [k for k in re.split(r"[ ,;]+", text) if k]
            def match(v):
                s = (v or "").lower()
                return all(k in s for k in keys)
            vals = [v for v in self.values_all if match(v)]
        self.populate_checks(vals)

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

# --- DIALOGUE "CHOISIR VALEURS À EXCLURE" (multi-sélection) -------------------
class ValuePicker(tk.Toplevel):
    def __init__(self, master, column_name, values_all, pre_excluded):
        super().__init__(master)
        self.title(f"Exclure des valeurs — {column_name}")
        self.resizable(True, True)
        self.grab_set()

        self.values_all = list(values_all)
        self.excluded = set(pre_excluded or [])
        self.filtered = self.values_all[:]

        top = ttk.Frame(self); top.pack(fill="x", padx=10, pady=(10,4))
        ttk.Label(top, text="Filtrer :").pack(side="left")
        self.ent = ttk.Entry(top, width=30); self.ent.pack(side="left", padx=6, fill="x", expand=True)
        ttk.Button(top, text="Appliquer", command=self.apply_filter).pack(side="left")
        self.ent.bind("<Return>", lambda e: self.apply_filter())

        mid = ttk.Frame(self); mid.pack(fill="both", expand=True, padx=10, pady=6)
        self.lb = tk.Listbox(mid, selectmode="extended")
        self.lb.pack(side="left", fill="both", expand=True)
        vsb = ttk.Scrollbar(mid, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=vsb.set); vsb.pack(side="right", fill="y")

        bot = ttk.Frame(self); bot.pack(fill="x", padx=10, pady=(0,10))
        ttk.Button(bot, text="Tout cocher", command=self.select_all).pack(side="left")
        ttk.Button(bot, text="Tout décocher", command=self.deselect_all).pack(side="left", padx=6)
        ttk.Button(bot, text="Annuler", command=self._cancel).pack(side="right")
        ttk.Button(bot, text="OK", command=self._ok).pack(side="right", padx=6)

        self._fill()

    def _fill(self):
        self.lb.delete(0, tk.END)
        for v in self.filtered:
            mark = "✖ " if v in self.excluded else "   "
            self.lb.insert(tk.END, f"{mark}{v}")
        for i, v in enumerate(self.filtered):
            if v in self.excluded:
                self.lb.selection_set(i)

    def apply_filter(self):
        txt = self.ent.get().strip().lower()
        if not txt:
            self.filtered = self.values_all[:]
        else:
            keys = [k for k in re.split(r"[ ,;]+", txt) if k]
            def ok(v):
                s = (v or "").lower()
                return all(k in s for k in keys)
            self.filtered = [v for v in self.values_all if ok(v)]
        self._fill()

    def select_all(self):
        self.excluded = set(self.filtered)
        self._fill()

    def deselect_all(self):
        self.excluded -= set(self.filtered)
        self._fill()

    def _ok(self):
        sel_vals = [self.filtered[i] for i in self.lb.curselection()]
        self.excluded.update(sel_vals)
        self.destroy()

    def _cancel(self):
        self.excluded = None
        self.destroy()

# --- DIALOGUE "FILTRES MAÎTRES" -----------------------------------------------
class MasterFiltersDialog(tk.Toplevel):
    """
    - Col. A: Afficher ? (✔/✖)
    - Col. B: Nom colonne
    - Col. C: Valeurs exclues (résumé) | double-clic => ouvre un sélecteur multi-valeurs
    """
    def __init__(self, master, columns_all, visible_set, keywords_map, all_rows):
        super().__init__(master)
        self.title("Filtres maîtres (affichage)")
        self.resizable(True, True)
        self.grab_set()

        # Retirer No Ligne de la matrice éditable
        self.columns_all = [c for c in columns_all if c not in (NO_LIGNE_COL,)]
        self.visible = set(visible_set)
        self.excluded_values = {k:set(v) for k,v in keywords_map.items()}  # col -> set(valeurs à exclure)
        self.all_rows = all_rows

        info = ("Masquage de colonnes et exclusion visuelle par colonne.\n"
                "Double-cliquez dans la 3e colonne pour choisir les valeurs à exclure.")
        ttk.Label(self, text=info, foreground="#444").pack(anchor="w", padx=10, pady=(10,6))

        frm = ttk.Frame(self); frm.pack(fill="both", expand=True, padx=10, pady=(0,10))

        self.tree = ttk.Treeview(frm, columns=("vis","col","kw"), show="headings", height=16, selectmode="browse")
        self.tree.heading("vis", text="Afficher ?")
        self.tree.heading("col", text="Colonne")
        self.tree.heading("kw",  text="Valeurs exclues (aperçu)")
        self.tree.column("vis", width=90, anchor="center")
        self.tree.column("col", width=220)
        self.tree.column("kw",  width=460)
        self.tree.pack(side="left", fill="both", expand=True)

        vsb = ttk.Scrollbar(frm, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")

        for col in self.columns_all:
            shown = "✔" if col in self.visible else "✖"
            preview = ", ".join(sorted(self.excluded_values.get(col, [])))[:200]
            self.tree.insert("", "end", values=(shown, col, preview))

        self.tree.bind("<Double-1>", self._on_double)
        self.tree.bind("<Return>", self._on_double)

        btns = ttk.Frame(self); btns.pack(fill="x", padx=10, pady=(0,10))
        ttk.Button(btns, text="Réinitialiser filtres maîtres", command=self.reset_all).pack(side="left")
        ttk.Button(btns, text="Annuler", command=self._cancel).pack(side="right")
        ttk.Button(btns, text="OK", command=self._ok).pack(side="right", padx=6)

        self.minsize(880, 520)

    def _on_double(self, event):
        region = self.tree.identify("region", event.x, event.y)
        item = self.tree.identify_row(event.y)
        colid = self.tree.identify_column(event.x)  # "#1", "#2", "#3"
        if not item:
            return
        vals = list(self.tree.item(item, "values"))
        if region == "cell" and colid == "#1":  # toggle visibilité
            vals[0] = "✖" if vals[0] == "✔" else "✔"
            self.tree.item(item, values=vals)
            return
        if region == "cell" and colid == "#3":  # choisir valeurs à exclure
            col_name = vals[1]
            if col_name not in HEADERS_ALL:
                return
            col_idx = HEADERS_ALL.index(col_name)
            values_all = unique_values(self.all_rows, col_idx)
            picker = ValuePicker(self, col_name, values_all, self.excluded_values.get(col_name, set()))
            self.wait_window(picker)
            if picker.excluded is None:
                return
            self.excluded_values[col_name] = set(picker.excluded)
            preview = ", ".join(sorted(self.excluded_values[col_name]))[:200]
            vals[2] = preview
            self.tree.item(item, values=vals)

    def reset_all(self):
        for iid in self.tree.get_children():
            v = list(self.tree.item(iid, "values"))
            v[0] = "✔"
            v[2] = ""
            self.tree.item(iid, values=v)
        self.excluded_values.clear()

    def _ok(self):
        self.visible.clear()
        for iid in self.tree.get_children():
            v = self.tree.item(iid, "values")
            shown = (v[0] == "✔")
            col   = v[1]
            if shown:
                self.visible.add(col)
        self.destroy()

    def _cancel(self):
        self.visible = None
        self.excluded_values = None
        self.destroy()

# --- APPLICATION ---------------------------------------------------------------
class SessionLogViewer(tk.Tk):
    def __init__(self, path=LOG_PATH_DEFAULT):
        super().__init__()
        self.title("Session Log Viewer")
        self.geometry("1180x680+80+60")
        self.minsize(980, 560)

        # --- état global (session) ---
        self.path = path
        self.all_rows = []          # lignes complètes (base de travail)
        self.view_indices = []      # indices globaux visibles (après filtres/tri)
        self.filters = {}           # filtres temporaires par entête: col_idx_all -> set(values)
        self.sort_col_all = HEADERS_ALL.index("HORODATAGE_SESSION")
        self.sort_asc = True

        # "Filtres maîtres" (apparat – persistants sur la session)
        # -> colonnes visibles par défaut (sans CODE... et sans INHERITED CODE...)
        self.visible_headers = set([
            "PROJECT", "DRAWING", "DESIGNATION", "REV", "DATE", "ISSUE", "STATE",
            "UTILISATEUR_SESSION", "HORODATAGE_SESSION",
            "STATUT_NATURE_VARIATION"
        ])
        self.master_excluded_values = {}  # col_name -> set(valeurs à exclure)

        # mémorisation de la cellule "active" sous le clic-droit
        self._ctx_active_iid = None
        self._ctx_active_col_vis = None

        # statut fichier (sonde)
        self.status_var = tk.StringVar(value="à jour")
        self._file_sig = None
        self._poll_job = None

        # --- Notebook (Viewer + Paramètres) ---
        notebook = ttk.Notebook(self)
        self.tab_view = ttk.Frame(notebook)
        self.tab_settings = ttk.Frame(notebook)
        notebook.add(self.tab_view, text="Viewer")
        notebook.add(self.tab_settings, text="Paramètres")
        notebook.pack(fill="both", expand=True)

        # ====== VIEWER ======
        topbar = ttk.Frame(self.tab_view); topbar.pack(fill="x", padx=10, pady=(8,6))
        ttk.Label(topbar, text="Tri :").pack(side="left")
        self.cmb_sort = ttk.Combobox(topbar, values=self._headers_show_current(), state="readonly", width=28)
        self.cmb_sort.set("HORODATAGE_SESSION")
        self.cmb_sort.pack(side="left", padx=6)
        self.var_asc = tk.BooleanVar(value=True)
        ttk.Radiobutton(topbar, text="Asc", variable=self.var_asc, value=True).pack(side="left")
        ttk.Radiobutton(topbar, text="Desc", variable=self.var_asc, value=False).pack(side="left")
        ttk.Button(topbar, text="Appliquer tri", command=self.apply_sort_only).pack(side="left", padx=8)
        ttk.Button(topbar, text="MàJ (défiltrer + recharger)", command=self.reload_and_reset).pack(side="left", padx=12)

        # --- Indicateur de fraîcheur fichier (point + libellé)
        status_holder = ttk.Frame(topbar); status_holder.pack(side="right")
        self.status_canvas = tk.Canvas(status_holder, width=14, height=14, highlightthickness=0, bd=0)
        self.status_canvas.pack(side="left", padx=(0, 6))
        self._status_dot = self.status_canvas.create_oval(2, 2, 12, 12, fill="#2ecc71", outline="#1b9e58")
        ttk.Label(status_holder, textvariable=self.status_var).pack(side="left")

        self.filters_var = tk.StringVar(value="Filtres : Aucun")
        ttk.Label(self.tab_view, textvariable=self.filters_var, foreground="#444").pack(anchor="w", padx=12, pady=(0,6))

        center = ttk.Frame(self.tab_view)
        center.pack(fill="both", expand=True, padx=10)

        self.table_holder = ttk.Frame(center)
        self.table_holder.pack(fill="both", expand=True)

        # Treeview
        self.tree = ttk.Treeview(
            self.table_holder,
            columns=self._headers_show_current(),
            show="headings",
            selectmode="extended"
        )

        # Scrollbars
        self.vsb = ttk.Scrollbar(self.table_holder, orient="vertical", command=self.tree.yview)
        self.hsb = ttk.Scrollbar(self.table_holder, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=self.vsb.set, xscrollcommand=self.hsb.set)

        # Grid
        self.table_holder.rowconfigure(0, weight=1)
        self.table_holder.columnconfigure(0, weight=1)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.hsb.grid(row=1, column=0, sticky="ew")

        for col in self._headers_show_current():
            self.tree.heading(col, text=col, anchor="center" if col in CENTER_COLS else "w")
            self.tree.column(col, anchor=("center" if col in CENTER_COLS else "w"), width=120)

        # Clic sur en-têtes : ouvre la boîte de filtre
        self.tree.bind("<ButtonRelease-1>", self.on_tree_click)
        self.tree.bind("<Double-1>", self.on_tree_click)

        # Molette
        self.tree.bind("<MouseWheel>", self._wheel)         # Windows / macOS
        self.tree.bind("<Button-4>", self._wheel_linux_up)  # Linux
        self.tree.bind("<Button-5>", self._wheel_linux_down)

        # Menu contextuel (copie)
        self.ctx = tk.Menu(self, tearoff=0)
        self.ctx_add_cell = tk.Menu(self.ctx, tearoff=0)
        self.ctx.add_command(label="Copier cellule", command=self.copy_cell)
        self.ctx.add_command(label="Copier ligne individuelle", command=self.copy_row)
        self.ctx.add_command(label="Copier sélection", command=self.copy_selection_rows)
        self.ctx.add_separator()
        self.ctx.add_command(label="Copier colonne visible", command=self.copy_visible_column)
        self.tree.bind("<Button-3>", self.on_right_click)
        self.bind_all("<Control-c>", lambda e: self.copy_selection_rows())

        # palette couleurs (par PROJECT)
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass
        self.style.configure("Treeview.Heading", background="#FFF4A3", foreground="black")
        self.style.map("Treeview.Heading", background=[("active", "#FFE97A")])
        for i, col in enumerate([
            "#E8F6E8", "#E8F1FF", "#E8FFF8", "#FFF0E6", "#F2ECFF",
            "#F0F8E8", "#E8F8FF", "#FFF7E6", "#FDE8F2", "#EAF0FF",
            "#E8FFE0", "#E9F7F6", "#F5F0FF", "#FFEFE8", "#E8EEF8",
        ]):
            self.tree.tag_configure(f"c{i}", background=col)

        # ====== PARAMÈTRES ======
        frm_set = ttk.Frame(self.tab_settings); frm_set.pack(fill="x", padx=12, pady=12)
        ttk.Label(frm_set, text="Chemin vers txt :").grid(row=0, column=0, sticky="w")
        self.lbl_path = ttk.Label(frm_set, text=self.path, foreground="#333")
        self.lbl_path.grid(row=0, column=1, sticky="w")
        ttk.Button(frm_set, text="Chemin vers txt…", command=self.browse_in_settings).grid(row=0, column=2, padx=8)

        ttk.Separator(self.tab_settings, orient="horizontal").pack(fill="x", padx=12, pady=10)

        frm_filters_master = ttk.Frame(self.tab_settings); frm_filters_master.pack(fill="x", padx=12, pady=8)
        ttk.Label(frm_filters_master, text="Filtres maîtres (affichage) :").pack(side="left")
        ttk.Button(frm_filters_master, text="Ouvrir…", command=self.open_master_filters).pack(side="left", padx=8)

        # --- Chargement initial ---
        try:
            self.load_file(self.path)
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible de lire le fichier :\n{e}")
        self.apply_filters_sort_and_refresh()

        # Lancer la sonde périodique du fichier (30 s)
        self._update_file_signature()
        self._start_polling()

        # Arrêt propre
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    # === Helpers UI ===
    @property
    def font(self):
        return tkfont.nametofont("TkDefaultFont")

    def _headers_show_current(self):
        # colonnes visibles = No + visibles (ordre DEFAULT respecté)
        cols = [NO_LIGNE_COL]
        for h in DEFAULT_HEADERS_SHOW[1:]:
            if h in self.visible_headers:
                cols.append(h)
        return cols

    def _build_show_to_all_idx(self):
        show = self._headers_show_current()
        mapping = [None]  # No
        for h in show[1:]:
            mapping.append(HEADERS_ALL.index(h))
        return show, mapping

    def char_px(self, s: str) -> int:
        return self.font.measure(s or "")

    def autosize_columns(self):
        MIN_W = {
            NO_LIGNE_COL: 72,
            "PROJECT": 120, "DRAWING": 260, "DESIGNATION": 300, "REV": 70,
            "DATE": 110, "ISSUE": 90, "STATE": 90, "UTILISATEUR_SESSION": 160,
            "HORODATAGE_SESSION": 170, "STATUT_NATURE_VARIATION": 180
        }
        MAX_W = {
            NO_LIGNE_COL: 90,
            "PROJECT": 260, "DRAWING": 540, "DESIGNATION": 780, "REV": 120,
            "DATE": 160, "ISSUE": 160, "STATE": 160, "UTILISATEUR_SESSION": 260,
            "HORODATAGE_SESSION": 240, "STATUT_NATURE_VARIATION": 260
        }
        PAD = 18

        headers_show, show_to_all = self._build_show_to_all_idx()

        widths = {}
        sample_idx = self.view_indices[:MEASURE_SAMPLE]
        for vis_idx, col in enumerate(headers_show):
            if col in (NO_LIGNE_COL,):
                header_px = self.char_px(col) + PAD
                cell_px = max(header_px, self.char_px("999999")+PAD)
                w = max(MIN_W.get(col, 100), min(cell_px, MAX_W.get(col, 300)))
                widths[col] = w
                self.tree.column(col, width=w)
                continue

            idx_all = show_to_all[vis_idx]
            header_px = self.char_px(col) + PAD
            cell_px = header_px
            for gi in sample_idx:
                r = self.all_rows[gi]
                cell_px = max(cell_px, self.char_px(str(r[idx_all])) + PAD)
            w = max(MIN_W.get(col, 100), min(cell_px, MAX_W.get(col, 300)))
            widths[col] = w
            self.tree.column(col, width=w)

        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        max_w = max(980, int(screen_w * 0.95))

        total_width = 0
        for col in headers_show:
            total_width += int(self.tree.column(col, option="width"))
        total_width += 40

        desired_w = min(max(total_width, 980), max_w)

        geo = self.winfo_geometry()
        m = re.match(r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", geo)
        if m:
            cur_h = int(m.group(2))
            x = int(m.group(3)); y = int(m.group(4))
            self.geometry(f"{desired_w}x{cur_h}+{x}+{y}")

        self.update_idletasks()

    # === Paramètres ===
    def browse_in_settings(self):
        p = filedialog.askopenfilename(
            title="Choisir session_enregistrement.txt",
            initialdir=os.path.dirname(self.path or LOG_PATH_DEFAULT),
            filetypes=[("TSV", "*.txt"), ("TSV", "*.tsv"), ("Tous", "*.*")],
        )
        if p:
            self.path = p
            self.lbl_path.config(text=p)
            self.reload_and_reset()

    def open_master_filters(self):
        dlg = MasterFiltersDialog(self,
                                  columns_all=DEFAULT_HEADERS_SHOW,
                                  visible_set=set(self.visible_headers),
                                  keywords_map=self.master_excluded_values,
                                  all_rows=self.all_rows)
        self.wait_window(dlg)
        if dlg.visible is None:
            return  # annulé
        self.visible_headers = set(dlg.visible)
        self.master_excluded_values = dict(dlg.excluded_values)
        self._rebuild_tree_columns()
        self.apply_filters_sort_and_refresh()

    def _rebuild_tree_columns(self):
        headers_show = self._headers_show_current()

        for w in (getattr(self, 'tree', None), getattr(self, 'vsb', None), getattr(self, 'hsb', None)):
            try:
                if w: w.destroy()
            except Exception:
                pass

        self.tree = ttk.Treeview(self.table_holder, columns=headers_show, show="headings", selectmode="extended")
        self.vsb = ttk.Scrollbar(self.table_holder, orient="vertical", command=self.tree.yview)
        self.hsb = ttk.Scrollbar(self.table_holder, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=self.vsb.set, xscrollcommand=self.hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.hsb.grid(row=1, column=0, sticky="ew")

        for col in headers_show:
            self.tree.heading(col, text=col, anchor="center" if col in CENTER_COLS else "w")
            self.tree.column(col, anchor=("center" if col in CENTER_COLS else "w"), width=120)

        for i, col in enumerate([
            "#E8F6E8", "#E8F1FF", "#E8FFF8", "#FFF0E6", "#F2ECFF",
            "#F0F8E8", "#E8F8FF", "#FFF7E6", "#FDE8F2", "#EAF0FF",
            "#E8FFE0", "#E9F7F6", "#F5F0FF", "#FFEFE8", "#E8EEF8",
        ]):
            self.tree.tag_configure(f"c{i}", background=col)

        self.tree.bind("<ButtonRelease-1>", self.on_tree_click)
        self.tree.bind("<Double-1>", self.on_tree_click)
        self.tree.bind("<Button-3>", self.on_right_click)
        self.tree.bind("<MouseWheel>", self._wheel)
        self.tree.bind("<Button-4>", self._wheel_linux_up)
        self.tree.bind("<Button-5>", self._wheel_linux_down)

    # === Data I/O & traitement métier ===
    def load_file(self, path):
        self.all_rows = read_tsv_with_project(path)
        # Correction d’affichage "sauvegarde sans modif ligne"
        self.apply_nochange_status_on_load()

        # Index annexes (peuvent rester pour d’éventuelles évolutions)
        by_code = defaultdict(list)
        by_inh = defaultdict(list)
        by_concat = defaultdict(list)
        for i, r in enumerate(self.all_rows):
            code = _norm(r[CODE_ALL_IDX])
            inh  = _norm(r[INH_CODE_ALL_IDX])
            cat  = _norm(r[CONCATENE_ALL_IDX])
            if code: by_code[code].append(i)
            if inh:  by_inh[inh].append(i)
            if cat:  by_concat[cat].append(i)
        self.idx_by_code = by_code
        self.idx_by_inh  = by_inh
        self.idx_by_concat = by_concat

        self._update_file_signature()
        self._set_status("green", "à jour")

    def apply_nochange_status_on_load(self):
        code_to_idx = {}
        for i, r in enumerate(self.all_rows):
            c = _norm(r[CODE_ALL_IDX])
            if c:
                code_to_idx[c] = i
        for i, r in enumerate(self.all_rows):
            if _norm(r[STATUS_ALL_IDX]).lower() != "sauvegarde":
                continue
            inh = _norm(r[INH_CODE_ALL_IDX])
            if not inh:
                continue
            j = code_to_idx.get(inh)
            if j is None:
                continue
            prev = self.all_rows[j]
            if (_norm(prev[CONCATENE_ALL_IDX]) == _norm(r[CONCATENE_ALL_IDX])
                and _norm(prev[USER_SESSION_ALL_IDX]).lower() == _norm(r[USER_SESSION_ALL_IDX]).lower()
                and _norm(prev[STATUS_ALL_IDX]).lower() == "sauvegarde"):
                r[STATUS_ALL_IDX] = "sauvegarde sans modif ligne"

    def reload_and_reset(self):
        try:
            self.filters.clear()
            self.load_file(self.path)
            # réinit tri visuel
            self.sort_col_all = HEADERS_ALL.index("HORODATAGE_SESSION")
            self.sort_asc = True
            self.cmb_sort.config(values=self._headers_show_current())
            if "HORODATAGE_SESSION" in self._headers_show_current():
                self.cmb_sort.set("HORODATAGE_SESSION")
            self.apply_filters_sort_and_refresh()
            self._update_file_signature()
            self._set_status("green", "à jour")
        except Exception as e:
            messagebox.showerror("Erreur", f"Recharge impossible :\n{e}")

    # === Filtres & Tri ===
    def on_tree_click(self, event):
        headers_show, show_to_all = self._build_show_to_all_idx()
        region = self.tree.identify("region", event.x, event.y)
        col_id = self.tree.identify_column(event.x)
        if region == "heading":
            try:
                vis_idx = int(col_id.replace("#", "")) - 1
            except Exception:
                return
            if 0 <= vis_idx < len(headers_show):
                idx_all = show_to_all[vis_idx]
                if idx_all is not None and headers_show[vis_idx] != NO_LIGNE_COL:
                    self.open_filter_dialog(idx_all)
            return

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
        self.apply_filters_sort_and_refresh()

    def apply_sort_only(self):
        col_name = self.cmb_sort.get()
        if not col_name:
            return
        if col_name != NO_LIGNE_COL:
            self.sort_col_all = HEADERS_ALL.index(col_name)
        self.sort_asc = bool(self.var_asc.get())
        self.apply_filters_sort_and_refresh()

    def _apply_master_filters(self, indices):
        if not self.master_excluded_values:
            return indices
        col_to_idx = {col: HEADERS_ALL.index(col) for col in self.master_excluded_values.keys() if col in HEADERS_ALL}
        out = []
        for i in indices:
            r = self.all_rows[i]
            drop = False
            for col, ex_vals in self.master_excluded_values.items():
                idx = col_to_idx.get(col)
                if idx is None:
                    continue
                if r[idx] in ex_vals:
                    drop = True
                    break
            if not drop:
                out.append(i)
        return out

    def apply_filters_sort_and_refresh(self):
        indices = list(range(len(self.all_rows)))
        # 1) filtres maîtres d’apparat (exclusion par valeurs)
        indices = self._apply_master_filters(indices)
        # 2) filtres en-tête existants
        for col_idx_all, allowed in self.filters.items():
            indices = [i for i in indices if self.all_rows[i][col_idx_all] in allowed]
        # 3) tri
        def _key(i):
            v = self.all_rows[i][self.sort_col_all]
            return v.lower() if isinstance(v, str) else v
        indices.sort(key=_key, reverse=not self.sort_asc)
        # 4) vue
        self.view_indices = indices
        self.refresh_tree()

        # état filtres
        if not self.filters and not self.master_excluded_values:
            self.filters_var.set("Filtres : Aucun")
        else:
            parts = []
            for idx, v in sorted(self.filters.items()):
                parts.append(f"{HEADERS_ALL[idx]} ({len(v)} sel.)")
            for col, vals in self.master_excluded_values.items():
                if vals:
                    parts.append(f"{col} [-{len(vals)} val.]")
            self.filters_var.set("Filtres : " + " | ".join(parts))

        self.autosize_columns()

    # === Menu contextuel / COPIE ==============================================
    def on_right_click(self, event):
        self._ctx_active_iid = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)  # "#1" -> index visible 1-based
        try:
            self._ctx_active_col_vis = int(col_id.replace("#", "")) - 1
        except Exception:
            self._ctx_active_col_vis = None

        sel = self.tree.selection()
        if self._ctx_active_iid and self._ctx_active_iid not in sel:
            self.tree.selection_set(self._ctx_active_iid)
            sel = self.tree.selection()

        if len(sel) <= 1:
            self.ctx.entryconfig("Copier sélection", state="disabled")
            self.ctx.entryconfig("Copier cellule", state=("normal" if self._ctx_active_iid and self._ctx_active_col_vis is not None else "disabled"))
            self.ctx.entryconfig("Copier ligne individuelle", state=("normal" if self._ctx_active_iid else "disabled"))
            self.ctx.entryconfig("Copier colonne visible", state=("normal" if self._ctx_active_col_vis is not None else "disabled"))
        else:
            self.ctx.entryconfig("Copier sélection", state="normal")
            self.ctx.entryconfig("Copier cellule", state="disabled")
            self.ctx.entryconfig("Copier ligne individuelle", state="disabled")
            self.ctx.entryconfig("Copier colonne visible", state="disabled")

        try:
            self.ctx.tk_popup(event.x_root, event.y_root)
        finally:
            self.ctx.grab_release()

    def _headers_current_for_copy(self):
        return self._headers_show_current()

    def _row_values_visible(self, gi):
        headers_show, show_to_all = self._build_show_to_all_idx()
        r = self.all_rows[gi]
        out = []
        for all_idx in show_to_all[1:]:
            out.append("" if all_idx is None else str(r[all_idx]))
        return out

    def copy_cell(self):
        if not self._ctx_active_iid or self._ctx_active_col_vis is None:
            return
        pos_view = self.row_items.get(self._ctx_active_iid)
        if pos_view is None or not (0 <= pos_view < len(self.view_indices)):
            return
        gi = self.view_indices[pos_view]
        headers_show, show_to_all = self._build_show_to_all_idx()
        vis_idx = self._ctx_active_col_vis
        if vis_idx < 1:
            return  # No Ligne
        all_idx = show_to_all[vis_idx]
        val = "" if all_idx is None else str(self.all_rows[gi][all_idx])
        try:
            self.clipboard_clear(); self.clipboard_append(val)
        except Exception:
            pass

    def copy_row(self):
        if not self._ctx_active_iid:
            return
        pos_view = self.row_items.get(self._ctx_active_iid)
        if pos_view is None:
            return
        gi = self.view_indices[pos_view]
        vals = self._row_values_visible(gi)
        text = "\t".join(vals)
        try:
            self.clipboard_clear(); self.clipboard_append(text)
        except Exception:
            pass

    def copy_selection_rows(self):
        sel = self.tree.selection()
        if not sel:
            return
        lines = []
        for iid in sel:
            pos_view = self.row_items.get(iid)
            if pos_view is None or not (0 <= pos_view < len(self.view_indices)):
                continue
            gi = self.view_indices[pos_view]
            lines.append("\t".join(self._row_values_visible(gi)))
        text = "\n".join(lines)
        try:
            self.clipboard_clear(); self.clipboard_append(text)
        except Exception:
            pass

    def copy_visible_column(self):
        if self._ctx_active_col_vis is None:
            return
        headers_show, show_to_all = self._build_show_to_all_idx()
        vis_idx = self._ctx_active_col_vis
        if vis_idx < 1:
            return
        all_idx = show_to_all[vis_idx]
        col_vals = []
        for gi in self.view_indices:
            v = "" if all_idx is None else str(self.all_rows[gi][all_idx])
            col_vals.append(v)
        text = "\n".join(col_vals)
        try:
            self.clipboard_clear(); self.clipboard_append(text)
        except Exception:
            pass

    # === Rendu ===
    def _project_to_tag(self, project: str) -> str:
        try:
            key = project.encode("utf-8")
        except Exception:
            key = str(project).encode("utf-8", errors="ignore")
        idx = zlib.crc32(key) % 15
        return f"c{idx}"

    def refresh_tree(self):
        headers_show, show_to_all = self._build_show_to_all_idx()
        self.tree["columns"] = headers_show
        for col in headers_show:
            self.tree.heading(col, text=col, anchor="center" if col in CENTER_COLS else "w")

        self.tree.delete(*self.tree.get_children())
        self.row_items = {}

        for pos, gi in enumerate(self.view_indices, start=1):
            r = self.all_rows[gi]
            tag = self._project_to_tag(r[PROJECT_ALL_IDX])

            row_visible = [pos]
            for all_idx in show_to_all[1:]:
                val = r[all_idx]
                row_visible.append(val)

            item_id = self.tree.insert("", "end", values=row_visible, tags=(tag,))
            self.row_items[item_id] = pos - 1

    # === Molette / Scroll doux ===
    def _wheel(self, event):
        try:
            delta = int(-1 * (event.delta / 120))
        except Exception:
            delta = -1 if event.delta < 0 else 1
        self.tree.yview_scroll(delta, "units")

    def _wheel_linux_up(self, _event):
        self.tree.yview_scroll(-1, "units")

    def _wheel_linux_down(self, _event):
        self.tree.yview_scroll(1, "units")

    # === Statut "à jour / nouveaux logs" & polling ============================
    def _set_status(self, color: str, text: str):
        palette = {
            "green": ("#2ecc71", "#1b9e58"),
            "red":   ("#e74c3c", "#a93226"),
            "gray":  ("#bdc3c7", "#95a5a6"),
        }
        fill, outline = palette.get(color, (color, color))
        try:
            self.status_canvas.itemconfig(self._status_dot, fill=fill, outline=outline)
        except Exception:
            pass
        self.status_var.set(text)

    def _read_file_signature(self, path):
        try:
            st = os.stat(path)
            return (st.st_mtime_ns, st.st_size)
        except Exception:
            return None

    def _update_file_signature(self):
        self._file_sig = self._read_file_signature(self.path)

    def _poll_file_tick(self):
        current = self._read_file_signature(self.path)
        if current is None:
            self._set_status("gray", "fichier introuvable")
        else:
            if self._file_sig is None:
                self._file_sig = current
                self._set_status("green", "à jour")
            else:
                if current != self._file_sig:
                    self._set_status("red", "nouveaux logs en txt")
                else:
                    self._set_status("green", "à jour")

    def _start_polling(self):
        if self._poll_job is not None:
            return
        self._poll_file_tick()
        def _loop():
            self._poll_job = None
            self._poll_file_tick()
            if self.winfo_exists():
                self._poll_job = self.after(POLL_INTERVAL_MS, _loop)
        self._poll_job = self.after(POLL_INTERVAL_MS, _loop)

    def _stop_polling(self):
        try:
            if self._poll_job is not None:
                self.after_cancel(self._poll_job)
                self._poll_job = None
        except Exception:
            pass

    def on_close(self):
        self._stop_polling()
        self.destroy()

# --- MAIN ---------------------------------------------------------------------
def main():
    path = LOG_PATH_DEFAULT
    if len(sys.argv) > 1:
        path = sys.argv[1]
    app = SessionLogViewer(path=path)
    app.mainloop()

if __name__ == "__main__":
    main()
