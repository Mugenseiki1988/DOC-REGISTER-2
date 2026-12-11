# -*- coding: utf-8 -*-
from pathlib import Path
from datetime import datetime, date, time, timedelta
from zoneinfo import ZoneInfo
import csv
import re
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
from openpyxl.utils import get_column_letter


# =========================
# Utilitaires génériques
# =========================
def _normalize_projnum(s: str) -> str:
    """Normalise pour la jointure: supprime tout ce qui n'est pas alphanumérique et met en MAJ."""
    if not s:
        return ""
    return re.sub(r"[^A-Za-z0-9]", "", str(s)).upper()


def _read_csv_rows(csv_path: Path, delimiter: str = ";") -> list[list[str]]:
    """Lecture robuste d'un CSV avec quelques encodages usuels."""
    if not csv_path.exists():
        return []
    encodings = ("utf-8", "utf-8-sig", "cp1252", "latin-1")
    for enc in encodings:
        try:
            with open(csv_path, "r", encoding=enc, newline="") as f:
                return [[(c or "").strip() for c in row] for row in csv.reader(f, delimiter=delimiter)]
        except UnicodeDecodeError:
            continue
    # dernier repli (remplace les caractères illégaux)
    with open(csv_path, "r", encoding="latin-1", errors="replace", newline="") as f:
        return [[(c or "").strip() for c in row] for row in csv.reader(f, delimiter=delimiter)]


def _excel_serial_to_date(n):
    """Convertit un nombre Excel (série) en date (base 1899-12-30)."""
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(n))).date()
    except Exception:
        return None


def _to_date_str(v) -> str:
    """
    Convertit une valeur hétérogène (datetime/date/float/str) en 'JJ/MM/AAAA'.
    Si échec, renvoie str(v).
    """
    if isinstance(v, datetime):
        return v.date().strftime("%d/%m/%Y")
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, (int, float)):
        d = _excel_serial_to_date(v)
        if d is not None:
            return d.strftime("%d/%m/%Y")
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            d = datetime.strptime(s, fmt).date()
            return d.strftime("%d/%m/%Y")
        except Exception:
            pass
    return s


# =========================
# Compteur de lignes de données dans un rapport
# =========================
def _count_data_rows_in_report(xlsx_path: Path) -> int:
    EXPECTED_HEADERS = {"POS", "PIPE", "TAG", "TYPE", "DN", "CON", "CHECK", "SITE", "PHASE", "CODERR"}
    try:
        wb = load_workbook(filename=str(xlsx_path), read_only=True, data_only=True)
        ws = wb.worksheets[0]
    except Exception:
        return 0

    rows_values = []
    try:
        for row in ws.iter_rows(values_only=True):
            vals = [("" if v is None else str(v).strip()) for v in row]
            rows_values.append(vals)
    except Exception:
        return 0

    if not rows_values:
        return 0

    def line_has_value(vals):
        return any(v != "" for v in vals)

    last_non_empty_idx = len(rows_values) - 1
    while last_non_empty_idx >= 0 and not line_has_value(rows_values[last_non_empty_idx]):
        last_non_empty_idx -= 1
    if last_non_empty_idx < 0:
        return 0

    header_row_idx = None
    for idx, vals in enumerate(rows_values[: last_non_empty_idx + 1]):
        hits = sum(1 for v in (vv.upper() for vv in vals if vv != "") if v in EXPECTED_HEADERS)
        if hits >= 3:
            header_row_idx = idx
            break
    if header_row_idx is None:
        return 0

    return max(0, last_non_empty_idx - header_row_idx)


def _clean_report_filename(filename: str) -> str:
    """Extrait la partie après 'UNCONSISTENCY_' et supprime l'extension."""
    base = Path(filename).name
    for ext in (".xlsx", ".xlsm"):
        if base.lower().endswith(ext):
            base = base[: -len(ext)]
            break
    marker = "UNCONSISTENCY_"
    up = base.upper()
    pos = up.rfind(marker)
    if pos != -1:
        return base[pos + len(marker):]
    return base.split("_")[-1]


# =========================
# Lecture du CHECK BOARD fixe (7 colonnes, VERIF_HEBDO non vide)
# =========================
CB_HEADERS = ["PROJECT", "TRIGRAMME", "PROJECT_NUMBER", "CH_AFF", "REF_CONS", "REF_BE", "VERIF_HEBDO"]

def read_check_board_map(cb_csv_path: Path) -> dict[str, list[str]]:
    """
    Lit EOR_CHECK_BOARD.csv (fixe) et retourne un mapping:
      key = normalize(PROJECT_NUMBER)
      value = [PROJECT, TRIGRAMME, PROJECT_NUMBER, CH_AFF, REF_CONS, REF_BE, VERIF_HEBDO]
    Ne garde que les lignes avec VERIF_HEBDO non vide.
    """
    rows = _read_csv_rows(cb_csv_path, delimiter=";")
    if not rows:
        return {}

    head = [h.strip().lower() for h in rows[0]]

    def idx(colname_variants):
        for name in colname_variants:
            if name in head:
                return head.index(name)
        return None

    i_project = idx(["project"])
    i_tri     = idx(["trigramme"])
    i_pnum    = idx(["project_number", "project number"])
    i_chaff   = idx(["ch_aff", "ch aff"])
    i_refcons = idx(["ref_cons", "ref cons"])
    i_refbe   = idx(["ref_be", "ref be"])
    i_verif   = idx(["verif_hebdo", "verif hebdo"])

    if None in (i_project, i_tri, i_pnum, i_chaff, i_refcons, i_refbe, i_verif):
        return {}

    out: dict[str, list[str]] = {}
    for r in rows[1:]:
        if not r:
            continue
        verif = (r[i_verif] if i_verif < len(r) else "").strip()
        if not verif:
            continue

        proj_num = (r[i_pnum] if i_pnum < len(r) else "").strip()
        key = _normalize_projnum(proj_num)
        if not key:
            continue

        row7 = [
            (r[i_project] if i_project < len(r) else "").strip(),
            (r[i_tri]     if i_tri     < len(r) else "").strip(),
            proj_num,
            (r[i_chaff]   if i_chaff   < len(r) else "").strip(),
            (r[i_refcons] if i_refcons < len(r) else "").strip(),
            (r[i_refbe]   if i_refbe   < len(r) else "").strip(),
            verif,
        ]
        out[key] = row7
    return out


# =========================
# Export XLSX (RECAP du jour)
# =========================
def recap_check_reports_to_xlsx(
    base_dir=r"S:\23-PYT_CHECK",
    sub_report_dir="01-CHECK_REPORT",
    must_contain="-M-CH-",
    tz_name="Europe/Paris",
    output_folder=r"S:\23-PYT_CHECK\0_DEBUG\NMARTIN\RECAPITULATIF_CHECK_REPORT",
    output_filename_prefix="recap_check_report",
    check_board_csv=r"S:\22-PYT_EXE\ROUTINE\ROUTINE_EXPORT_RVM\CHECK_BOARD_CSV\CB_SANS_INDICE_DATE\EOR_CHECK_BOARD.csv",
):
    tz = ZoneInfo(tz_name)
    now_local = datetime.now(tz)
    today_midnight = datetime.combine(now_local.date(), time(0, 0, 0), tz)

    base_path = Path(base_dir)
    if not base_path.exists():
        raise FileNotFoundError(f"Base introuvable : {base_path}")

    cb_map = read_check_board_map(Path(check_board_csv))

    rows_17 = []  # 7 (CB) + 10 (report)
    first_levels = sorted([p for p in base_path.iterdir() if p.is_dir()], key=lambda p: p.name.lower())

    for first_level in first_levels:
        report_dir = first_level / sub_report_dir
        if not report_dir.is_dir():
            continue

        proj_key = _normalize_projnum(first_level.name)
        cb_row7 = cb_map.get(proj_key)
        if not cb_row7:
            continue

        try:
            direct_files = [fp for fp in report_dir.iterdir() if fp.is_file()]
        except Exception:
            continue

        for file_path in sorted(direct_files, key=lambda p: p.name.lower()):
            if must_contain not in file_path.name:
                continue

            try:
                mtime_local = datetime.fromtimestamp(file_path.stat().st_mtime, tz)
            except Exception:
                continue

            if mtime_local < today_midnight:
                continue  # garder seulement "A JOUR DEPUIS AUJOURD'HUI"

            mtime_d_only = mtime_local.strftime("%d/%m/%Y")
            mtime_full   = mtime_local.strftime("%d/%m/%Y %H:%M")
            statut = "A JOUR DEPUIS AUJOURD'HUI"
            nb_lignes = _count_data_rows_in_report(file_path) if file_path.suffix.lower() in (".xlsx", ".xlsm") else 0
            cleaned = _clean_report_filename(file_path.name)

            report_cols = [
                str(base_path),          # REPERTOIRE
                first_level.name,        # PROJET
                sub_report_dir,          # 01-CHECK_REPORT
                file_path.name,          # FICHIER CHECK REPORT
                cleaned,                 # FICHIER CHECK REPORT 2
                mtime_d_only,            # MODIFIE LE
                mtime_full,              # MODIFIE LE 2
                statut,                  # STATUT
                nb_lignes,               # NB LIGNES (HORS ENTETE)
                str(file_path),          # LIEN (cible)
            ]
            rows_17.append(cb_row7 + report_cols)

    stamp = now_local.strftime("%Y%m%d_%H%M")
    out_dir = Path(output_folder)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"{output_filename_prefix}_{stamp}.xlsx"
    _write_recap_sheet(out_path, rows_17)

    print(f"✅ Fichier généré : {out_path}")

    # Génération du SUIVI
    suivi_dir = out_dir / "SUIVI"
    suivi_dir.mkdir(parents=True, exist_ok=True)
    suivi_path = suivi_dir / "recap_check_report_SUIVI.xlsx"
    _build_suivi_from_recaps(out_dir, suivi_path)


# =========================
# Mise en forme commune (RECAP)
# =========================
def _apply_common_styles(ws, headers, group_key_func):
    jaune = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    bleu_ciel = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    blanc = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    thin = Side(border_style="thin", color="000000")
    border_all_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    double_bottom = Border(bottom=Side(border_style="double", color="000000"))

    # En-tête
    for c, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=header)
        cell.fill = jaune
        cell.font = header_font
        cell.alignment = center
        cell.border = double_bottom
    ws.row_dimensions[1].height = 28

    def add_bottom_border_preserving_sides(cell):
        curr = cell.border
        cell.border = Border(
            left=curr.left or thin, right=curr.right or thin,
            top=curr.top or thin, bottom=thin
        )

    # Alternance par groupe
    current_group = None
    current_fill = blanc
    start_data_row = 2
    max_row = ws.max_row
    max_col = ws.max_column

    for r in range(start_data_row, max_row + 1):
        group = group_key_func(r)
        if group != current_group:
            current_group = group
            current_fill = bleu_ciel if current_fill == blanc else blanc
            if r > start_data_row:
                for col in range(1, max_col + 1):
                    add_bottom_border_preserving_sides(ws.cell(row=r - 1, column=col))

        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = current_fill
            cell.alignment = center
            cell.border = border_all_thin

        # champs textuels à gauche
        left_cols_by_name = {"PROJECT", "CH_AFF", "REF_CONS", "REF_BE", "FICHIER CHECK REPORT", "FICHIER CHECK REPORT 2"}
        header_to_col = {ws.cell(row=1, column=c).value: c for c in range(1, max_col + 1)}
        for name in left_cols_by_name:
            if name in header_to_col:
                ws.cell(row=r, column=header_to_col[name]).alignment = left

    if ws.max_row >= start_data_row:
        for col in range(1, ws.max_column + 1):
            add_bottom_border_preserving_sides(ws.cell(row=ws.max_row, column=col))

    ws.freeze_panes = "A2"

    # Largeurs auto
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for cell in ws[col_letter]:
            val = "" if cell.value is None else str(cell.value)
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = max(14, int((max_len + 4) * 1.05))


def _write_recap_sheet(out_path: Path, rows_17: list[list]):
    headers = [
        # 7 colonnes Check Board
        "PROJECT", "TRIGRAMME", "PROJECT_NUMBER", "CH_AFF", "REF_CONS", "REF_BE", "VERIF_HEBDO",
        # colonnes rapports
        "REPERTOIRE", "PROJET", "01-CHECK_REPORT",
        "FICHIER CHECK REPORT", "FICHIER CHECK REPORT 2",
        "MODIFIE LE", "MODIFIE LE 2", "STATUT", "NB LIGNES (HORS ENTETE)", "LIEN"
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "RECAP"
    ws.append(headers)

    link_font = Font(color="0563C1", underline="single")
    for r_idx, data in enumerate(rows_17, start=2):
        ws.append(data[:-1])  # on écrit tout sauf le chemin brut
        raw_path = data[-1]
        # Colonne LIEN = hyperlien "Ouvrir le fichier"
        link_cell = ws.cell(row=r_idx, column=len(headers), value="Ouvrir le fichier")
        link_cell.hyperlink = "file:///" + raw_path.replace("\\", "/")
        link_cell.font = (link_cell.font + link_font)

    # styles communs (groupe par colonne "PROJET" = index 9)
    _apply_common_styles(ws, headers, group_key_func=lambda r: ws.cell(row=r, column=9).value)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# =========================
# Construction du SUIVI (fenêtre glissante 5 jours + LIEN en K)
# =========================
def _build_suivi_from_recaps(recap_folder: Path, suivi_path: Path):
    """
    Construit le SUIVI :
    - fenêtre glissante des 5 dernières dates,
    - colonnes: TRIGRAMME, PROJECT_NUMBER, PROJECT, REF_BE, FICHIER CHECK REPORT 2, <date1..date5>, LIEN
    - valeurs: moyennes de NB LIGNES (HORS ENTETE),
    - 'AUCUN CHECK REPORT' si le projet est présent mais pas ce report,
      'PAS DANS RECAP' si le projet n'apparaît pas ce jour-là.
    - colonne K (LIEN) = hyperlien vers le **dernier report en date** si dispo.
    """
    recap_files = sorted(recap_folder.glob("recap_check_report_*.xlsx"))
    if not recap_files:
        if suivi_path.exists():
            try:
                suivi_path.unlink()
            except Exception:
                pass
        return

    # On doit lire AUSSI la cible d'hyperlien de la col. LIEN des RECAP.
    # => ne pas utiliser values_only=True pour cette partie.
    data = []
    link_by_key_date = {}  # (tri,pn,proj,refbe,report,date) -> hyperlink target

    for fp in recap_files:
        try:
            wb = load_workbook(filename=str(fp), read_only=False, data_only=True)
            ws = wb["RECAP"]
        except Exception:
            continue

        # Colonnes (1-based) d'après _write_recap_sheet:
        # A=PROJECT(1), B=TRIGRAMME(2), C=PROJECT_NUMBER(3), F=REF_BE(6),
        # M=MODIFIE LE(13), Q=NB LIGNES(16), R=LIEN(17), L=FICHIER CHECK REPORT 2(12)
        for r in range(2, ws.max_row + 1):
            project = (ws.cell(row=r, column=1).value or "").strip()
            trig    = (ws.cell(row=r, column=2).value or "").strip()
            projnum = (ws.cell(row=r, column=3).value or "").strip()
            ref_be  = (ws.cell(row=r, column=6).value or "").strip()
            file2   = (ws.cell(row=r, column=12).value or "").strip()
            date_s  = _to_date_str(ws.cell(row=r, column=13).value)
            nb      = ws.cell(row=r, column=16).value

            try:
                nb_val = float(nb)
            except Exception:
                nb_val = None

            if not (trig and projnum and file2 and date_s):
                continue

            data.append((trig, projnum, project, ref_be, file2, date_s, nb_val))

            # hyperlien
            link_cell = ws.cell(row=r, column=17)
            if link_cell.hyperlink and link_cell.hyperlink.target:
                link_by_key_date[(trig, projnum, project, ref_be, file2, date_s)] = link_cell.hyperlink.target

    if not data:
        if suivi_path.exists():
            try:
                suivi_path.unlink()
            except Exception:
                pass
        return

    # Fenêtre glissante 5 dates (tri chrono)
    all_dates_sorted = sorted({d for *_, d, __ in data},
                              key=lambda s: datetime.strptime(s, "%d/%m/%Y"))
    all_dates = all_dates_sorted[-5:]
    last_date = all_dates[-1]  # la plus récente pour la col. LIEN

    # Types de report
    all_reports = sorted({f for *_, f, __, ___ in data})

    # Présence projet par date (pour distinguer AUCUN vs PAS DANS RECAP)
    presence_by_date = defaultdict(set)
    for tri, pn, proj, refbe, _f, d, _nb in data:
        if d in all_dates:
            presence_by_date[d].add((tri, pn, proj, refbe))

    # Moyennes par clé
    buckets = defaultdict(list)  # (tri,pn,proj,refbe,report,date) -> [nb,...]
    for tri, pn, proj, refbe, f2, d, nb in data:
        if d in all_dates and nb is not None:
            buckets[(tri, pn, proj, refbe, f2, d)].append(nb)
    avg_by_key = {k: (sum(v) / len(v) if v else None) for k, v in buckets.items()}

    # Projets présents au moins une fois dans la fenêtre
    projects = sorted(
        {(tri, pn, proj, refbe)
         for tri, pn, proj, refbe, _f, d, _nb in data if d in all_dates},
        key=lambda t: (t[0], t[1], t[2], t[3])
    )

    # Écriture SUIVI
    if suivi_path.exists():
        try:
            suivi_path.unlink()
        except Exception:
            pass

    wb = Workbook()
    ws = wb.active
    ws.title = "SUIVI"

    headers = ["TRIGRAMME", "PROJECT_NUMBER", "PROJECT", "REF_BE", "FICHIER CHECK REPORT 2"] + all_dates + ["LIEN"]
    ws.append(headers)

    # Préparer style de lien
    link_font = Font(color="0563C1", underline="single")

    # Construit lignes et installe le LIEN (K) si dispo
    for tri, pn, proj, refbe in projects:
        for f2 in all_reports:
            # valeurs des 5 dates
            values = []
            for d in all_dates:
                if (tri, pn, proj, refbe) not in presence_by_date.get(d, set()):
                    values.append("PAS DANS RECAP")
                else:
                    v = avg_by_key.get((tri, pn, proj, refbe, f2, d), None)
                    values.append("AUCUN CHECK REPORT" if v is None else (int(v) if abs(v - int(v)) < 1e-9 else round(v, 6)))

            row_vals = [tri, pn, proj, refbe, f2] + values + [""]  # placeholder LIEN
            ws.append(row_vals)

            r = ws.max_row
            # Déterminer le lien pour la dernière date
            last_val = values[-1]
            lien_cell = ws.cell(row=r, column=len(headers))  # col K (avec 5 dates): A..E(5) + 5 dates = 10 => K
            if isinstance(last_val, (int, float)) or (isinstance(last_val, str) and last_val.strip().isdigit()):
                # on tente l'hyperlien du RECAP correspondant à la dernière date
                target = link_by_key_date.get((tri, pn, proj, refbe, f2, last_date))
                if target:
                    lien_cell.value = "Ouvrir le fichier"
                    lien_cell.hyperlink = target
                    lien_cell.font = (lien_cell.font + link_font)
                else:
                    lien_cell.value = "—"
            else:
                # pas de lien pour AUCUN/PAS
                lien_cell.value = "—"

    # Styles
    _style_suivi_sheet(ws, dates_start_col=6, link_col=6 + len(all_dates))

    wb.save(suivi_path)
    print(f"✅ SUIVI généré : {suivi_path}")


def _style_suivi_sheet(ws, dates_start_col: int, link_col: int):
    """
    Style spécifique au SUIVI :
    - En-tête jaune, bordures fines partout
    - Alternance uniquement sur A..E
    - Bordure droite épaisse sur E **dès la ligne 2**
    - Bordure basse épaisse sous la dernière ligne de chaque PROJECT_NUMBER,
      de A jusqu'à la dernière colonne (y compris la colonne LIEN).
    - Couleurs des dates :
        * Orange si 'AUCUN CHECK REPORT'
        * Rouge pastel si 'PAS DANS RECAP'
        * Rouge si croissance vs N-1, Vert si décroissance vs N-1
    - Colonne LIEN (K) :
        * par défaut même alternance que A..E,
        * si dernière date = 'AUCUN CHECK REPORT' → orange,
        * si dernière date = 'PAS DANS RECAP' → rouge pastel.
    """
    jaune  = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    bleu   = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    blanc  = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    orange = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")
    red    = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    green  = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
    red_pastel = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left   = Alignment(horizontal="left",   vertical="center")

    thin  = Side(border_style="thin",  color="000000")
    thick = Side(border_style="thick", color="000000")
    border_all_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    dbl_bottom = Border(bottom=Side(border_style="double", color="000000"))

    max_row = ws.max_row
    max_col = ws.max_column

    # En-tête
    for c in range(1, max_col + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = jaune
        cell.font = header_font
        cell.alignment = center
        cell.border = dbl_bottom
    ws.row_dimensions[1].height = 28

    # Alternance A..E + dates + LIEN
    current_fill = blanc
    nb_dates = max_col - 5 - 1  # colonnes dates = tout après E jusqu'à avant LIEN

    for r in range(2, max_row + 1):
        key_curr = (ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value)
        key_prev = (ws.cell(row=r-1, column=1).value, ws.cell(row=r-1, column=2).value) if r > 2 else None
        if key_curr != key_prev:
            current_fill = bleu if current_fill == blanc else blanc

        # Colonnes A..E
        for c in range(1, min(dates_start_col, max_col + 1)):
            cell = ws.cell(row=r, column=c)
            cell.fill = current_fill
            cell.alignment = left if c in (1,3,4,5) else center
            cell.border = border_all_thin

        # Bordure droite épaisse en E (dès ligne 2) si ligne non vide
        if any(ws.cell(row=r, column=k).value not in (None, "") for k in range(1, 6)):
            e = ws.cell(row=r, column=5)
            e.border = Border(left=thin, right=thick, top=thin, bottom=thin)

        # Colonnes de dates : bordures fines, différentiel N-1
        prev_numeric = None
        last_date_col = dates_start_col + nb_dates - 1
        for c in range(dates_start_col, last_date_col + 1):
            cell = ws.cell(row=r, column=c)
            v = cell.value
            cell.border = border_all_thin
            cell.alignment = center

            if isinstance(v, str):
                s = v.strip().upper()
                if s == "AUCUN CHECK REPORT":
                    cell.fill = orange
                    continue
                if s == "PAS DANS RECAP":
                    cell.fill = red_pastel
                    continue

            try:
                curr = float(v)
            except Exception:
                curr = None

            if curr is not None and prev_numeric is not None:
                if curr > prev_numeric:
                    cell.fill = red
                elif curr < prev_numeric:
                    cell.fill = green
            if curr is not None:
                prev_numeric = curr

        # Colonne LIEN (K)
        cellK = ws.cell(row=r, column=link_col)
        cellK.border = border_all_thin
        cellK.alignment = center
        # par défaut, même alternance que A..E
        cellK.fill = current_fill

        # si dernière date = AUCUN/PAS, on applique couleur correspondante
        last_v = ws.cell(row=r, column=last_date_col).value
        if isinstance(last_v, str):
            s = last_v.strip().upper()
            if s == "AUCUN CHECK REPORT":
                cellK.fill = orange
            elif s == "PAS DANS RECAP":
                cellK.fill = red_pastel

    # Bordure basse épaisse sous la dernière ligne de chaque PROJECT_NUMBER (A..fin, y compris K)
    for r in range(2, max_row + 1):
        curr_key = (ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value)
        next_key = (ws.cell(row=r+1, column=1).value, ws.cell(row=r+1, column=2).value) if r < max_row else None
        if curr_key != next_key:
            for c in range(1, max_col + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = Border(
                    left=cell.border.left or thin,
                    right=cell.border.right or thin,
                    top=cell.border.top or thin,
                    bottom=thick
                )

    ws.freeze_panes = "A2"

    # Largeurs auto
    for col_idx in range(1, max_col + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for cell in ws[col_letter]:
            txt = "" if cell.value is None else str(cell.value)
            if len(txt) > max_len:
                max_len = len(txt)
        ws.column_dimensions[col_letter].width = max(14, int((max_len + 4) * 1.05))


# =========================
# Exécution
# =========================
if __name__ == "__main__":
    recap_check_reports_to_xlsx(
        base_dir=r"S:\23-PYT_CHECK",
        sub_report_dir="01-CHECK_REPORT",
        must_contain="-M-CH-",
        tz_name="Europe/Paris",
        output_folder=r"S:\23-PYT_CHECK\0_DEBUG\NMARTIN\RECAPITULATIF_CHECK_REPORT",
        output_filename_prefix="recap_check_report",
        check_board_csv=r"S:\22-PYT_EXE\ROUTINE\ROUTINE_EXPORT_RVM\CHECK_BOARD_CSV\CB_SANS_INDICE_DATE\EOR_CHECK_BOARD.csv",
    )
