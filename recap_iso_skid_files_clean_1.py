# -*- coding: utf-8 -*-
r"""
RECAP ISOS EXCHG & ENG — 2 feuilles (09-EXCHG_BE, 02-ENG_BE)

- Jointure Check Board (VERIF_HEBDO non vide) par égalité stricte :
    dossier_projet[:10] == PROJECT_NUMBER (ex: '231-D-0010')

- EXCHG :
    Racine : <PROJET>\5-Engineering\3-Mechanical\03-ISOMETRICS
    Parcours : sous-dossiers DIRECTS de 03-ISOMETRICS (niveau SKID), puis
               fichiers DIRECTS dans ces sous-dossiers (pas de récursion).

- ENG :
    Racine : <V1>\<V2>\3-ISOS  et  <V1>\<V2>\4-ISOS_SPOOL
    Parcours : pour chacun des deux, sous-dossiers DIRECTS, puis
               fichiers DIRECTS dans ces sous-dossiers (pas de récursion).

- Colonnes:
  A..G : infos Check Board
  H..L : racine, projet, SKID, fichier, modifié le
  M    : MOIS (FR en MAJ)
  N    : ANNEE (YYYY)
  O..P : hyperliens Excel (O = dossier, P = fichier)

- Autofit sur TOUTES les colonnes + filtres en en-tête (ligne 1)

Dépendances : openpyxl
"""

from __future__ import annotations

from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import os
import csv
from typing import Dict, List, Tuple, Optional

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
from openpyxl.utils import get_column_letter

# =========================
# Paramètres EXCHG & ENG
# =========================
# EXCHG
EXCHG_BASE = r"S:\09-EXCHG_BE\02-ENG-CLIENTS\11-BE\1-Projets"
EXCHG_FIXED_TAIL = os.path.join("5-Engineering", "3-Mechanical", "03-ISOMETRICS")

# ENG
ENG_BASE = r"S:\02-ENG_BE\1-ENG_OaG\1-PRJ_CLIENTS"   # V1 = projet (ex: 231-D-0010_VIETSOVPETRO)
ENG_VARIANT2_ROOTS = ("3-ISOS", "4-ISOS_SPOOL")      # V2\<root>\

# Commun
CHECK_BOARD_CSV = r"S:\22-PYT_EXE\ROUTINE\ROUTINE_EXPORT_RVM\CHECK_BOARD_CSV\CB_SANS_INDICE_DATE\EOR_CHECK_BOARD.csv"
OUTPUT_XLSX = r"S:\23-PYT_CHECK\0_DEBUG\NMARTIN\RECAPITULATIF ISOS EXCHG ET ENG\recap_ISO_SKID_files.xlsx"
TZ_NAME = "Europe/Paris"

MONTHS_FR = [
    "JANVIER", "FEVRIER", "MARS", "AVRIL", "MAI", "JUIN",
    "JUILLET", "AOUT", "SEPTEMBRE", "OCTOBRE", "NOVEMBRE", "DECEMBRE"
]

# =========================
# CSV utils
# =========================
def _sniff_delimiter(csv_path: Path) -> str:
    with open(csv_path, "r", encoding="utf-8", errors="ignore") as f:
        sample = f.read(2048)
    for d in ("\t", ";", ","):
        if d in sample:
            return d
    return ";"


def _read_csv_rows(csv_path: Path) -> Tuple[List[str], List[List[str]]]:
    if not csv_path.exists():
        return [], []
    encodings = ("utf-8", "utf-8-sig", "cp1252", "latin-1")
    for enc in encodings:
        try:
            delim = _sniff_delimiter(csv_path)
            with open(csv_path, "r", encoding=enc, newline="") as f:
                rdr = csv.reader(f, delimiter=delim)
                rows = [[(c or "").strip() for c in row] for row in rdr]
                if not rows:
                    return [], []
                headers = [h.strip() for h in rows[0]]
                return headers, rows[1:]
        except UnicodeDecodeError:
            continue
    delim = _sniff_delimiter(csv_path)
    with open(csv_path, "r", encoding="latin-1", errors="replace", newline="") as f:
        rdr = csv.reader(f, delimiter=delim)
        rows = [[(c or "").strip() for c in row] for row in rdr]
        if not rows:
            return [], []
        headers = [h.strip() for h in rows[0]]
        return headers, rows[1:]


def _find_idx(headers: List[str], candidates: List[str]) -> Optional[int]:
    low = [h.lower() for h in headers]
    for name in candidates:
        if name.lower() in low:
            return low.index(name.lower())
    return None


# =========================
# Check board
# =========================
CB_HEADERS = ["PROJECT", "TRIGRAMME", "PROJECT_NUMBER", "CH_AFF", "REF_CONS", "REF_BE", "VERIF_HEBDO"]

def read_active_projects(cb_csv_path: Path) -> Dict[str, List[str]]:
    """
    key   = PROJECT_NUMBER (majuscules, avec tirets)
    value = [PROJECT, TRIGRAMME, PROJECT_NUMBER, CH_AFF, REF_CONS, REF_BE, VERIF_HEBDO]
    garde uniquement VERIF_HEBDO non vide
    """
    headers, rows = _read_csv_rows(cb_csv_path)
    if not headers:
        return {}

    i_proj  = _find_idx(headers, ["PROJECT"])
    i_tri   = _find_idx(headers, ["TRIGRAMME"])
    i_pnum  = _find_idx(headers, ["PROJECT_NUMBER", "PROJECT NUMBER"])
    i_chaff = _find_idx(headers, ["CH_AFF", "CH AFF"])
    i_cons  = _find_idx(headers, ["REF_CONS", "REF CONS"])
    i_be    = _find_idx(headers, ["REF_BE", "REF BE"])
    i_verif = _find_idx(headers, ["VERIF_HEBDO", "VERIF HEBDO"])

    needed = (i_proj, i_tri, i_pnum, i_chaff, i_cons, i_be, i_verif)
    if any(v is None for v in needed):
        return {}

    out: Dict[str, List[str]] = {}
    for r in rows:
        if not r:
            continue
        verif = (r[i_verif] if i_verif < len(r) else "").strip()
        if not verif:
            continue
        pnum = (r[i_pnum] if i_pnum < len(r) else "").strip().upper()
        if not pnum:
            continue
        out[pnum] = [
            (r[i_proj]  if i_proj  < len(r) else "").strip(),
            (r[i_tri]   if i_tri   < len(r) else "").strip(),
            pnum,
            (r[i_chaff] if i_chaff < len(r) else "").strip(),
            (r[i_cons]  if i_cons  < len(r) else "").strip(),
            (r[i_be]    if i_be    < len(r) else "").strip(),
            verif,
        ]
    return out


# =========================
# Divers
# =========================
def _format_mtime(path: Path, tz: ZoneInfo) -> Tuple[str, str, str]:
    """
    Renvoie (str_datetime 'JJ/MM/YYYY HH:MM', mois_FR_MAJ, year_str).
    """
    try:
        ts = path.stat().st_mtime
        dt = datetime.fromtimestamp(ts, tz)
        s = dt.strftime("%d/%m/%Y %H:%M")
        mois = MONTHS_FR[dt.month - 1]
        annee = str(dt.year)
        return s, mois, annee
    except Exception:
        return "", "", ""


# =========================
# Mise en forme Excel
# =========================
def _apply_styles(ws):
    jaune = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    bleu_ciel = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    blanc = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    thin = Side(border_style="thin", color="000000")
    border_all_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    double_bottom = Border(bottom=Side(border_style="double", color="000000"))

    max_row = ws.max_row
    max_col = ws.max_column

    # En-têtes
    for c in range(1, max_col + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = jaune
        cell.font = header_font
        cell.alignment = center
        cell.border = double_bottom
    ws.row_dimensions[1].height = 28

    # Alternance par projet (col I)
    current_group = None
    current_fill = blanc
    for r in range(2, max_row + 1):
        proj = ws.cell(row=r, column=9).value
        if proj != current_group:
            current_group = proj
            current_fill = bleu_ciel if current_fill == blanc else blanc
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            left_cols = {1,3,4,5,6,9,10,11,12,13,14,15,16}
            cell.alignment = left if c in left_cols else center
            cell.fill = current_fill
            cell.border = border_all_thin

    ws.freeze_panes = "A2"

    # Filtres en ligne 1
    last_col = get_column_letter(ws.max_column)
    ws.auto_filter.ref = f"A1:{last_col}{ws.max_row}"


def _auto_fit_columns(ws):
    """
    Autofit pour TOUTES les colonnes (A..P) basé sur la longueur affichée (en-tête inclus),
    avec bornes min/max pour rester lisible.
    """
    MIN_W = 10
    MAX_W = 100  # ajuste si nécessaire

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
            txt = "" if cell.value is None else str(cell.value)
            if len(txt) > max_len:
                max_len = len(txt)
        width = max(MIN_W, min(max_len + 2, MAX_W))
        ws.column_dimensions[col_letter].width = width


# =========================
# Ecriture d'une feuille
# =========================
HEADERS = [
    "PROJECT","TRIGRAMME","PROJECT_NUMBER","CH_AFF","REF_CONS","REF_BE","VERIF_HEBDO",
    "1-PROJETS (RACINE)","PROJET","SKID","FICHIER","MODIFIE LE",
    "MOIS","ANNEE","OUVRIR LE RÉPERTOIRE","OUVRIR LE LIEN"
]

def _write_sheet(ws, rows: List[List[str]]):
    # entêtes
    ws.append(HEADERS)

    link_font = Font(color="0563C1", underline="single")

    # lignes
    for r in rows:
        # structure des rows : A..N + [dir_path, file_path]
        a_to_n = r[:14]
        dir_path = Path(r[14])
        file_path = Path(r[15])

        ws.append(a_to_n + ["Ouvrir le répertoire", "Ouvrir le lien"])
        row_idx = ws.max_row

        # Hyperliens O,P (15,16)
        o_cell = ws.cell(row=row_idx, column=15)
        o_cell.hyperlink = "file:///" + str(dir_path).replace("\\", "/") + "/"
        o_cell.font = (o_cell.font + link_font)

        p_cell = ws.cell(row=row_idx, column=16)
        p_cell.hyperlink = "file:///" + str(file_path).replace("\\", "/")
        p_cell.font = (p_cell.font + link_font)

    _apply_styles(ws)
    _auto_fit_columns(ws)


# =========================
# Collecte EXCHG (03-ISOMETRICS : sous-dossiers directs)
# =========================
def build_rows_exchg(
    base_exchg: str,
    fixed_tail: str,
    cb_map: Dict[str, List[str]],
    tz_name: str = TZ_NAME,
) -> List[List[str]]:
    tz = ZoneInfo(tz_name)
    base_path = Path(base_exchg)
    if not base_path.is_dir():
        return []

    rows: List[List[str]] = []

    for proj_dir in sorted([p for p in base_path.iterdir() if p.is_dir()], key=lambda p: p.name.lower()):
        proj_key = proj_dir.name[:10].upper()
        cb_row7 = cb_map.get(proj_key)
        if not cb_row7:
            continue

        iso_root = proj_dir / fixed_tail
        if not iso_root.is_dir():
            continue

        # sous-dossiers DIRECTS de 03-ISOMETRICS
        try:
            subdirs = [d for d in iso_root.iterdir() if d.is_dir()]
        except Exception:
            subdirs = []

        for subdir in sorted(subdirs, key=lambda p: p.name.lower()):
            # fichiers DIRECTS (pas de récursion)
            try:
                files = [f for f in subdir.iterdir() if f.is_file()]
            except Exception:
                continue

            for fpath in sorted(files, key=lambda p: p.name.lower()):
                modif_str, mois, annee = _format_mtime(fpath, tz)
                row_HL = [
                    str(base_path),      # H
                    proj_dir.name,       # I
                    subdir.name,         # J (SKID = sous-dossier direct)
                    fpath.name,          # K
                    modif_str,           # L
                    mois,                # M
                    annee,               # N
                ]
                rows.append(cb_row7 + row_HL + [str(subdir), str(fpath)])
    return rows


# =========================
# Collecte ENG (3-ISOS & 4-ISOS_SPOOL : sous-dossiers directs)
# =========================
def build_rows_eng(
    base_eng: str,
    roots_under_v2: Tuple[str, ...],
    cb_map: Dict[str, List[str]],
    tz_name: str = TZ_NAME,
) -> List[List[str]]:
    r"""
    Parcours : <base_eng>\<V1>\<V2>\<root>\*sous-dossiers* puis *fichiers directs*
    - Pas de récursion au-delà de ces sous-dossiers.
    - SKID (=col J) = V2\NomSousDossier (pour être explicite).
    """
    tz = ZoneInfo(tz_name)
    base_path = Path(base_eng)
    if not base_path.is_dir():
        return []

    rows: List[List[str]] = []

    # V1 = projet
    for v1_dir in sorted([p for p in base_path.iterdir() if p.is_dir()], key=lambda p: p.name.lower()):
        proj_key = v1_dir.name[:10].upper()
        cb_row7 = cb_map.get(proj_key)
        if not cb_row7:
            continue

        # V2 = ex. SKID_00
        try:
            v2_dirs = [d for d in v1_dir.iterdir() if d.is_dir()]
        except Exception:
            v2_dirs = []

        for v2_dir in sorted(v2_dirs, key=lambda p: p.name.lower()):
            for root_name in roots_under_v2:
                root_path = v2_dir / root_name
                if not root_path.is_dir():
                    continue

                # sous-dossiers DIRECTS de 3-ISOS / 4-ISOS_SPOOL
                try:
                    subdirs = [d for d in root_path.iterdir() if d.is_dir()]
                except Exception:
                    subdirs = []

                for subdir in sorted(subdirs, key=lambda p: p.name.lower()):
                    # fichiers DIRECTS (pas de récursion)
                    try:
                        files = [f for f in subdir.iterdir() if f.is_file()]
                    except Exception:
                        continue

                    for fpath in sorted(files, key=lambda p: p.name.lower()):
                        modif_str, mois, annee = _format_mtime(fpath, tz)
                        row_HL = [
                            str(base_path),                  # H
                            v1_dir.name,                     # I
                            f"{v2_dir.name}\\{subdir.name}", # J (SKID = V2\SousDossier)
                            fpath.name,                      # K
                            modif_str,                       # L
                            mois,                            # M
                            annee,                           # N
                        ]
                        rows.append(cb_row7 + row_HL + [str(subdir), str(fpath)])
    return rows


# =========================
# Ecriture workbook
# =========================
def _write_sheet(ws, rows: List[List[str]]):
    # entêtes
    HEADERS = [
        "PROJECT","TRIGRAMME","PROJECT_NUMBER","CH_AFF","REF_CONS","REF_BE","VERIF_HEBDO",
        "1-PROJETS (RACINE)","PROJET","SKID","FICHIER","MODIFIE LE",
        "MOIS","ANNEE","OUVRIR LE RÉPERTOIRE","OUVRIR LE LIEN"
    ]
    ws.append(HEADERS)

    link_font = Font(color="0563C1", underline="single")

    # lignes
    for r in rows:
        # structure des rows : A..N + [dir_path, file_path]
        a_to_n = r[:14]
        dir_path = Path(r[14])
        file_path = Path(r[15])

        ws.append(a_to_n + ["Ouvrir le répertoire", "Ouvrir le lien"])
        row_idx = ws.max_row

        # Hyperliens O,P (15,16)
        o_cell = ws.cell(row=row_idx, column=15)
        o_cell.hyperlink = "file:///" + str(dir_path).replace("\\", "/") + "/"
        o_cell.font = (o_cell.font + link_font)

        p_cell = ws.cell(row=row_idx, column=16)
        p_cell.hyperlink = "file:///" + str(file_path).replace("\\", "/")
        p_cell.font = (p_cell.font + link_font)

    _apply_styles(ws)
    _auto_fit_columns(ws)


# =========================
# Main
# =========================
def main():
    cb_map = read_active_projects(Path(CHECK_BOARD_CSV))

    wb = Workbook()

    # Feuille EXCHG (03-ISOMETRICS)
    ws_exchg = wb.active
    ws_exchg.title = "09-EXCHG_BE"
    rows_exchg = build_rows_exchg(EXCHG_BASE, EXCHG_FIXED_TAIL, cb_map, TZ_NAME)
    _write_sheet(ws_exchg, rows_exchg)

    # Feuille ENG (3-ISOS & 4-ISOS_SPOOL)
    ws_eng = wb.create_sheet(title="02-ENG_BE")
    rows_eng = build_rows_eng(ENG_BASE, ENG_VARIANT2_ROOTS, cb_map, TZ_NAME)
    _write_sheet(ws_eng, rows_eng)

    out_path = Path(OUTPUT_XLSX)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"✅ Fichier généré : {out_path} (EXCHG: {len(rows_exchg)} lignes, ENG: {len(rows_eng)} lignes)")

if __name__ == "__main__":
    main()
