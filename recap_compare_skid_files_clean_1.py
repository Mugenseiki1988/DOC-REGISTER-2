# -*- coding: utf-8 -*-
r"""
RECAP *COMPARE* EXCHG & ENG — 3 feuilles (09-EXCHG_BE, 02-ENG_BE, 00-COMPARE)

- Jointure Check Board stricte (VERIF_HEBDO non vide) :
    EXCHG/ENG : dossier_projet[:10] == PROJECT_NUMBER (ex: '231-D-0010')
    PYT_CHECK : nom projet = '231D0010' -> converti en '231-D-0010' pour jointure
- Filtrage : **ne garder QUE** les fichiers dont le nom contient 'COMPARE' (insensible à la casse)
- EXCHG : fichiers DIRECTS dans <PROJET>\5-Engineering\3-Mechanical\05-BOQ\<SKID_xx>\*
- ENG   : fichiers DIRECTS dans <V1>\<V2>\5-REPORT\*
- 00-COMPARE (PYT_CHECK) :
    parcourir S:\23-PYT_CHECK\<PROJET_SANS_TIRETS>\*\00-COMPARE\* (fichiers directs)
- Colonnes A..P identiques sur les 3 feuilles
- Autofit + filtres en ligne 1

Dépendances : openpyxl
"""

from __future__ import annotations

from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import os
import re
import csv
from typing import Dict, List, Tuple, Optional

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
from openpyxl.utils import get_column_letter

# =========================
# Paramètres EXCHG & ENG & PYT_CHECK
# =========================
# EXCHG
EXCHG_BASE = r"S:\09-EXCHG_BE\02-ENG-CLIENTS\11-BE\1-Projets"
EXCHG_FIXED_TAIL = os.path.join("5-Engineering", "3-Mechanical", "05-BOQ")

# ENG
ENG_BASE = r"S:\02-ENG_BE\1-ENG_OaG\1-PRJ_CLIENTS"   # V1 = projet (ex: 231-D-0010_VIETSOVPETRO)
ENG_VARIANT2_REPORT = "5-REPORT"                     # V2\5-REPORT

# PYT_CHECK root (feuille 00-COMPARE)
PYT_CHECK_BASE = r"S:\23-PYT_CHECK"                  # contient des projets "231D0010"\variantX\00-COMPARE

# Commun
CHECK_BOARD_CSV = r"S:\22-PYT_EXE\ROUTINE\ROUTINE_EXPORT_RVM\CHECK_BOARD_CSV\CB_SANS_INDICE_DATE\EOR_CHECK_BOARD.csv"
OUTPUT_XLSX = r"S:\23-PYT_CHECK\0_DEBUG\NMARTIN\RECAPITULATIF COMPARE PYT_CHECK EXCHG ET ENG\recap_COMPARE_SKID_files.xlsx"
TZ_NAME = "Europe/Paris"

MONTHS_FR = [
    "JANVIER", "FEVRIER", "MARS", "AVRIL", "MAI", "JUIN",
    "JUILLET", "AOUT", "SEPTEMBRE", "OCTOBRE", "NOVEMBRE", "DECEMBRE"
]

# =========================
# Utils CSV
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
    try:
        ts = path.stat().st_mtime
        dt = datetime.fromtimestamp(ts, tz)
        s = dt.strftime("%d/%m/%Y %H:%M")
        mois = MONTHS_FR[dt.month - 1]
        annee = str(dt.year)
        return s, mois, annee
    except Exception:
        return "", "", ""


def _normalize_pnum_from_pytcheck(token: str) -> Optional[str]:
    """
    Convertit '231D0010' -> '231-D-0010' pour match avec PROJECT_NUMBER.
    Attend un motif 3 chiffres + 1 lettre + 4 chiffres (8 chars).
    """
    t = token.strip().upper()
    if re.fullmatch(r"\d{3}[A-Z]\d{4}", t):
        return f"{t[:3]}-{t[3]}-{t[4:]}"
    return None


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
    last_col = get_column_letter(ws.max_column)
    ws.auto_filter.ref = f"A1:{last_col}{ws.max_row}"


def _auto_fit_columns(ws):
    MIN_W = 10
    MAX_W = 100
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
            txt = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(txt))
        ws.column_dimensions[col_letter].width = max(MIN_W, min(max_len + 2, MAX_W))


# =========================
# Ecriture d'une feuille
# =========================
HEADERS = [
    "PROJECT","TRIGRAMME","PROJECT_NUMBER","CH_AFF","REF_CONS","REF_BE","VERIF_HEBDO",
    "1-PROJETS (RACINE)","PROJET","SKID","FICHIER","MODIFIE LE",
    "MOIS","ANNEE","OUVRIR LE RÉPERTOIRE","OUVRIR LE LIEN"
]

def _write_sheet(ws, rows: List[List[str]]):
    ws.append(HEADERS)
    link_font = Font(color="0563C1", underline="single")

    for r in rows:
        a_to_n = r[:14]
        dir_path = Path(r[14])
        file_path = Path(r[15])

        ws.append(a_to_n + ["Ouvrir le répertoire", "Ouvrir le lien"])
        row_idx = ws.max_row

        o_cell = ws.cell(row=row_idx, column=15)
        o_cell.hyperlink = "file:///" + str(dir_path).replace("\\", "/") + "/"
        o_cell.font = (o_cell.font + link_font)

        p_cell = ws.cell(row=row_idx, column=16)
        p_cell.hyperlink = "file:///" + str(file_path).replace("\\", "/")
        p_cell.font = (p_cell.font + link_font)

    _apply_styles(ws)
    _auto_fit_columns(ws)

# =========================
# Collecte EXCHG — garder uniquement "compare"
# =========================
def build_rows_exchg(base_exchg: str, fixed_tail: str, cb_map: Dict[str, List[str]], tz_name: str = TZ_NAME) -> List[List[str]]:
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

        boq_dir = proj_dir / fixed_tail
        if not boq_dir.is_dir():
            continue

        try:
            skid_dirs = [d for d in boq_dir.iterdir() if d.is_dir()]
        except Exception:
            skid_dirs = []

        for skid_dir in sorted(skid_dirs, key=lambda p: p.name.lower()):
            try:
                files = [f for f in skid_dir.iterdir() if f.is_file() and "compare" in f.name.lower()]
            except Exception:
                continue

            for fpath in sorted(files, key=lambda p: p.name.lower()):
                modif_str, mois, annee = _format_mtime(fpath, tz)
                row_HL = [
                    str(base_path), proj_dir.name, skid_dir.name,
                    fpath.name, modif_str, mois, annee
                ]
                rows.append(cb_row7 + row_HL + [str(skid_dir), str(fpath)])
    return rows

# =========================
# Collecte ENG — garder uniquement "compare"
# =========================
def build_rows_eng(base_eng: str, variant2_report: str, cb_map: Dict[str, List[str]], tz_name: str = TZ_NAME) -> List[List[str]]:
    tz = ZoneInfo(tz_name)
    base_path = Path(base_eng)
    if not base_path.is_dir():
        return []
    rows: List[List[str]] = []

    for v1_dir in sorted([p for p in base_path.iterdir() if p.is_dir()], key=lambda p: p.name.lower()):
        proj_key = v1_dir.name[:10].upper()
        cb_row7 = cb_map.get(proj_key)
        if not cb_row7:
            continue

        try:
            v2_dirs = [d for d in v1_dir.iterdir() if d.is_dir()]
        except Exception:
            v2_dirs = []

        for v2_dir in sorted(v2_dirs, key=lambda p: p.name.lower()):
            report_root = v2_dir / variant2_report
            if not report_root.is_dir():
                continue

            try:
                files = [f for f in report_root.iterdir() if f.is_file() and "compare" in f.name.lower()]
            except Exception:
                continue

            for fpath in sorted(files, key=lambda p: p.name.lower()):
                modif_str, mois, annee = _format_mtime(fpath, tz)
                row_HL = [
                    str(base_path), v1_dir.name, v2_dir.name,
                    fpath.name, modif_str, mois, annee
                ]
                rows.append(cb_row7 + row_HL + [str(report_root), str(fpath)])
    return rows

# =========================
# Collecte PYT_CHECK (00-COMPARE) — garder uniquement "compare" + jointure CB via conversion
# =========================
def build_rows_pytcheck(base_dir: str, cb_map: Dict[str, List[str]], tz_name: str = TZ_NAME) -> List[List[str]]:
    """
    Parcours PYT_CHECK en gérant 2 layouts :
    - A: S:\23-PYT_CHECK\<231Dxxxx>\00-COMPARE\* (direct)
    - B: S:\23-PYT_CHECK\<231Dxxxx>\<variantX>\00-COMPARE\* (avec niveau variant)
    Ne garde que les fichiers dont le nom contient 'compare' (insensible casse).
    Jointure CB via conversion 231Dxxxx -> 231-D-xxxx.
    """
    tz = ZoneInfo(tz_name)
    base = Path(base_dir)
    if not base.is_dir():
        return []
    rows: List[List[str]] = []

    for proj_dir in sorted([d for d in base.iterdir() if d.is_dir()], key=lambda p: p.name.lower()):
        norm = _normalize_pnum_from_pytcheck(proj_dir.name)
        if not norm:
            continue
        cb_row7 = cb_map.get(norm)
        if not cb_row7:
            continue  # projet non actif (ou VERIF_HEBDO vide)

        # ---- Layout A: <proj>\00-COMPARE
        compare_a = proj_dir / "00-COMPARE"
        if compare_a.is_dir():
            try:
                files = [f for f in compare_a.iterdir() if f.is_file() and "compare" in f.name.lower()]
            except Exception:
                files = []
            for fpath in sorted(files, key=lambda p: p.name.lower()):
                modif_str, mois, annee = _format_mtime(fpath, tz)
                rows.append(
                    cb_row7 + [
                        str(base),                 # H racine
                        proj_dir.name,             # I projet (231Dxxxx)
                        "00-COMPARE",              # J
                        fpath.name,                # K
                        modif_str,                 # L
                        mois,                      # M
                        annee,                     # N
                    ] + [str(compare_a), str(fpath)]
                )

        # ---- Layout B: <proj>\<variantX>\00-COMPARE
        try:
            variant_dirs = [v for v in proj_dir.iterdir() if v.is_dir()]
        except Exception:
            variant_dirs = []
        for variant in sorted(variant_dirs, key=lambda p: p.name.lower()):
            compare_b = variant / "00-COMPARE"
            if not compare_b.is_dir():
                continue
            try:
                files = [f for f in compare_b.iterdir() if f.is_file() and "compare" in f.name.lower()]
            except Exception:
                files = []
            for fpath in sorted(files, key=lambda p: p.name.lower()):
                modif_str, mois, annee = _format_mtime(fpath, tz)
                rows.append(
                    cb_row7 + [
                        str(base),                        # H
                        proj_dir.name,                    # I
                        f"{variant.name}\\00-COMPARE",    # J
                        fpath.name,                       # K
                        modif_str,                        # L
                        mois,                             # M
                        annee,                            # N
                    ] + [str(compare_b), str(fpath)]
                )

    return rows


# =========================
# Main
# =========================
def main():
    cb_map = read_active_projects(Path(CHECK_BOARD_CSV))
    wb = Workbook()

    # 1) EXCHG
    ws_exchg = wb.active
    ws_exchg.title = "09-EXCHG_BE"
    rows_exchg = build_rows_exchg(EXCHG_BASE, EXCHG_FIXED_TAIL, cb_map, TZ_NAME)
    _write_sheet(ws_exchg, rows_exchg)

    # 2) ENG
    ws_eng = wb.create_sheet(title="02-ENG_BE")
    rows_eng = build_rows_eng(ENG_BASE, ENG_VARIANT2_REPORT, cb_map, TZ_NAME)
    _write_sheet(ws_eng, rows_eng)

    # 3) 00-COMPARE (PYT_CHECK)
    ws_cmp = wb.create_sheet(title="00-COMPARE")
    rows_cmp = build_rows_pytcheck(PYT_CHECK_BASE, cb_map, TZ_NAME)
    _write_sheet(ws_cmp, rows_cmp)

    out_path = Path(OUTPUT_XLSX)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(
        f"✅ COMPARE généré : {out_path} "
        f"(EXCHG: {len(rows_exchg)} lignes, ENG: {len(rows_eng)} lignes, 00-COMPARE: {len(rows_cmp)} lignes)"
    )

if __name__ == "__main__":
    main()
