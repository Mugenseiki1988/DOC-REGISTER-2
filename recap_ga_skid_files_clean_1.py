# -*- coding: utf-8 -*-
r"""
RECAP GA EXCHG & ENG — 2 feuilles (09-EXCHG_BE, 02-ENG_BE)

- EXCHG :
    <PROJET>\5-Engineering\3-Mechanical\01-GA\SKID*\*fichiers
    (on entre UNIQUEMENT dans les sous-dossiers dont le nom commence par 'SKID',
     et on ne descend PAS plus bas)

- ENG :
    <V1>\<V2>\0-LAYOUT\*fichiers  (aucun sous-dossier)

- Jointure Check Board stricte : dossier_projet[:10] == PROJECT_NUMBER
- Colonnes A..P : CB(7) + racine, projet, SKID, fichier, date, MOIS, ANNEE, liens
- Filtres en ligne 1 + autofit sur TOUTES les colonnes
"""

from __future__ import annotations

from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import os, csv
from typing import Dict, List, Tuple, Optional

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
from openpyxl.utils import get_column_letter

# =========================
# Paramètres (GA)
# =========================
# EXCHG
EXCHG_BASE = r"S:\09-EXCHG_BE\02-ENG-CLIENTS\11-BE\1-Projets"
EXCHG_FIXED_TAIL = os.path.join("5-Engineering", "3-Mechanical", "01-GA")

# ENG
ENG_BASE = r"S:\02-ENG_BE\1-ENG_OaG\1-PRJ_CLIENTS"   # <V1>
ENG_ROOT_UNDER_V2 = "0-LAYOUT"                       # <V1>\<V2>\0-LAYOUT

# Commun
CHECK_BOARD_CSV = r"S:\22-PYT_EXE\ROUTINE\ROUTINE_EXPORT_RVM\CHECK_BOARD_CSV\CB_SANS_INDICE_DATE\EOR_CHECK_BOARD.csv"
OUTPUT_XLSX = r"S:\23-PYT_CHECK\0_DEBUG\NMARTIN\RECAPITULATIF GA EXCHG ET ENG\recap_GA_SKID_files.xlsx"
TZ_NAME = "Europe/Paris"

MONTHS_FR = ["JANVIER","FEVRIER","MARS","AVRIL","MAI","JUIN","JUILLET","AOUT","SEPTEMBRE","OCTOBRE","NOVEMBRE","DECEMBRE"]

# =========================
# CSV utils
# =========================
def _sniff_delimiter(csv_path: Path) -> str:
    with open(csv_path, "r", encoding="utf-8", errors="ignore") as f:
        sample = f.read(2048)
    for d in ("\t",";",","):
        if d in sample:
            return d
    return ";"

def _read_csv_rows(csv_path: Path) -> Tuple[List[str], List[List[str]]]:
    if not csv_path.exists():
        return [], []
    for enc in ("utf-8","utf-8-sig","cp1252","latin-1"):
        try:
            delim = _sniff_delimiter(csv_path)
            with open(csv_path, "r", encoding=enc, newline="") as f:
                rdr = csv.reader(f, delimiter=delim)
                rows = [[(c or "").strip() for c in row] for row in rdr]
            if not rows:
                return [], []
            return [h.strip() for h in rows[0]], rows[1:]
        except UnicodeDecodeError:
            continue
    delim = _sniff_delimiter(csv_path)
    with open(csv_path, "r", encoding="latin-1", errors="replace", newline="") as f:
        rdr = csv.reader(f, delimiter=delim)
        rows = [[(c or "").strip() for c in row] for row in rdr]
    if not rows:
        return [], []
    return [h.strip() for h in rows[0]], rows[1:]

def _find_idx(headers: List[str], candidates: List[str]) -> Optional[int]:
    low = [h.lower() for h in headers]
    for name in candidates:
        n = name.lower()
        if n in low:
            return low.index(n)
    return None

# =========================
# Check board
# =========================
def read_active_projects(cb_csv_path: Path) -> Dict[str, List[str]]:
    headers, rows = _read_csv_rows(cb_csv_path)
    if not headers:
        return {}
    i_proj  = _find_idx(headers, ["PROJECT"])
    i_tri   = _find_idx(headers, ["TRIGRAMME"])
    i_pnum  = _find_idx(headers, ["PROJECT_NUMBER","PROJECT NUMBER"])
    i_chaff = _find_idx(headers, ["CH_AFF","CH AFF"])
    i_cons  = _find_idx(headers, ["REF_CONS","REF CONS"])
    i_be    = _find_idx(headers, ["REF_BE","REF BE"])
    i_verif = _find_idx(headers, ["VERIF_HEBDO","VERIF HEBDO"])
    if None in (i_proj,i_tri,i_pnum,i_chaff,i_cons,i_be,i_verif):
        return {}
    out: Dict[str,List[str]] = {}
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
def _format_mtime(path: Path, tz: ZoneInfo) -> Tuple[str,str,str]:
    try:
        dt = datetime.fromtimestamp(path.stat().st_mtime, tz)
        return dt.strftime("%d/%m/%Y %H:%M"), MONTHS_FR[dt.month-1], str(dt.year)
    except Exception:
        return "", "", ""

# =========================
# Mise en forme Excel
# =========================
HEADERS = [
    "PROJECT","TRIGRAMME","PROJECT_NUMBER","CH_AFF","REF_CONS","REF_BE","VERIF_HEBDO",
    "1-PROJETS (RACINE)","PROJET","SKID","FICHIER","MODIFIE LE",
    "MOIS","ANNEE","OUVRIR LE RÉPERTOIRE","OUVRIR LE LIEN"
]

def _apply_styles(ws):
    jaune = PatternFill("solid", fgColor="FFFF00")
    bleu  = PatternFill("solid", fgColor="DDEBF7")
    blanc = PatternFill("solid", fgColor="FFFFFF")
    header_font = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")
    left   = Alignment(horizontal="left",   vertical="center")
    thin = Side(border_style="thin", color="000000")
    dbl  = Side(border_style="double", color="000000")
    border_all = Border(left=thin,right=thin,top=thin,bottom=thin)

    for c in range(1, ws.max_column+1):
        cell = ws.cell(1, c)
        cell.fill = jaune; cell.font = header_font; cell.alignment = center
        cell.border = Border(bottom=dbl)
    ws.row_dimensions[1].height = 28

    current=None; fill=blanc
    for r in range(2, ws.max_row+1):
        proj = ws.cell(r,9).value
        if proj != current:
            current = proj
            fill = bleu if fill==blanc else blanc
        for c in range(1, ws.max_column+1):
            cell = ws.cell(r,c)
            cell.fill = fill
            cell.border = border_all
            cell.alignment = left if c in {1,3,4,5,6,9,10,11,12,13,14,15,16} else center

    ws.freeze_panes = "A2"
    last = get_column_letter(ws.max_column)
    ws.auto_filter.ref = f"A1:{last}{ws.max_row}"

def _auto_fit_columns(ws):
    MIN_W, MAX_W = 10, 100
    for idx in range(1, ws.max_column+1):
        letter = get_column_letter(idx)
        max_len = 0
        for cell in ws[letter]:
            s = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(s))
        ws.column_dimensions[letter].width = max(MIN_W, min(max_len+2, MAX_W))

def _write_sheet(ws, rows: List[List[str]]):
    ws.append(HEADERS)
    link_font = Font(color="0563C1", underline="single")
    for r in rows:
        a_to_n = r[:14]
        dir_path = Path(r[14]); file_path = Path(r[15])
        ws.append(a_to_n + ["Ouvrir le répertoire","Ouvrir le lien"])
        ridx = ws.max_row
        o = ws.cell(ridx,15); o.hyperlink = "file:///" + str(dir_path).replace("\\","/") + "/"; o.font = (o.font + link_font)
        p = ws.cell(ridx,16); p.hyperlink = "file:///" + str(file_path).replace("\\","/");    p.font = (p.font + link_font)
    _apply_styles(ws)
    _auto_fit_columns(ws)

# =========================
# Collecte — EXCHG (01-GA\SKID* au 1er niveau)
# =========================
def build_rows_exchg(base_exchg: str, fixed_tail: str, cb_map: Dict[str,List[str]], tz_name: str) -> List[List[str]]:
    tz = ZoneInfo(tz_name)
    base = Path(base_exchg)
    if not base.is_dir():
        return []
    rows: List[List[str]] = []
    for proj_dir in sorted([p for p in base.iterdir() if p.is_dir()], key=lambda p: p.name.lower()):
        key = proj_dir.name[:10].upper()
        cb = cb_map.get(key)
        if not cb:
            continue
        ga_root = proj_dir / fixed_tail
        if not ga_root.is_dir():
            continue

        # On **entre seulement** dans les sous-dossiers commençant par 'SKID'
        try:
            skid_dirs = [d for d in ga_root.iterdir() if d.is_dir() and d.name.upper().startswith("SKID")]
        except Exception:
            skid_dirs = []

        for skid in sorted(skid_dirs, key=lambda p: p.name.lower()):
            try:
                files = [f for f in skid.iterdir() if f.is_file()]
            except Exception:
                continue
            for fp in sorted(files, key=lambda p: p.name.lower()):
                modif, mois, annee = _format_mtime(fp, tz)
                rows.append(cb + [
                    str(base), proj_dir.name, skid.name, fp.name, modif, mois, annee,
                    str(skid), str(fp)
                ])
    return rows

# =========================
# Collecte — ENG (0-LAYOUT, fichiers directs)
# =========================
def build_rows_eng(base_eng: str, root_under_v2: str, cb_map: Dict[str,List[str]], tz_name: str) -> List[List[str]]:
    tz = ZoneInfo(tz_name)
    base = Path(base_eng)
    if not base.is_dir():
        return []
    rows: List[List[str]] = []
    for v1 in sorted([p for p in base.iterdir() if p.is_dir()], key=lambda p: p.name.lower()):
        key = v1.name[:10].upper()
        cb = cb_map.get(key)
        if not cb:
            continue
        try:
            v2_dirs = [d for d in v1.iterdir() if d.is_dir()]
        except Exception:
            v2_dirs = []
        for v2 in sorted(v2_dirs, key=lambda p: p.name.lower()):
            lay = v2 / root_under_v2
            if not lay.is_dir():
                continue
            try:
                files = [f for f in lay.iterdir() if f.is_file()]
            except Exception:
                files = []
            for fp in sorted(files, key=lambda p: p.name.lower()):
                modif, mois, annee = _format_mtime(fp, tz)
                rows.append(cb + [
                    str(base), v1.name, v2.name, fp.name, modif, mois, annee,
                    str(lay), str(fp)
                ])
    return rows

# =========================
# Main
# =========================
def main():
    cb_map = read_active_projects(Path(CHECK_BOARD_CSV))
    wb = Workbook()

    ws1 = wb.active; ws1.title = "09-EXCHG_BE"
    rows_exchg = build_rows_exchg(EXCHG_BASE, EXCHG_FIXED_TAIL, cb_map, TZ_NAME)
    _write_sheet(ws1, rows_exchg)

    ws2 = wb.create_sheet("02-ENG_BE")
    rows_eng = build_rows_eng(ENG_BASE, ENG_ROOT_UNDER_V2, cb_map, TZ_NAME)
    _write_sheet(ws2, rows_eng)

    out = Path(OUTPUT_XLSX); out.parent.mkdir(parents=True, exist_ok=True); wb.save(out)
    print(f"✅ GA généré : {out} (EXCHG: {len(rows_exchg)} lignes, ENG: {len(rows_eng)} lignes)")

if __name__ == "__main__":
    main()
