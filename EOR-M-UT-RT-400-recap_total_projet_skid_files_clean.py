# -*- coding: utf-8 -*-
"""
GUI PyQt5 :
- Saisie orientation, dimensions, CoG, W, dossier PNG, TRIGRAMME PROJET
- Calcul des poids nodaux par répartition d'aires
- Génération d'un PNG sans axes, avec : rectangle bleu, pointillés au CoG,
  S1..S4, w1..w4 (arrondis selon règle 00/50/100), indicateur "N" (sans tige) en haut à gauche
- 2 containers : header (Orientation + CoG + W) et zone d'aperçu du plot
- Ouverture automatique de l'explorateur + de l'image

Dépendances : pip install pyqt5 matplotlib
"""

import os
import sys
import math
import re
from dataclasses import dataclass
from typing import Tuple, Dict
from datetime import datetime

# Matplotlib offscreen
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from PyQt5 import QtWidgets, QtCore, QtGui


# ======================
# Logique de calcul
# ======================

@dataclass
class Geometry:
    E: float    # dimension Est (horizontale)
    N: float    # dimension Nord (verticale)
    Ec: float   # abscisse du CoG depuis S1
    Nc: float   # ordonnée du CoG depuis S1
    W: float    # poids total


def dims_from_orientation(orientation: str, width: float, length: float) -> Tuple[float, float]:
    """
    Renvoie (E_dim, N_dim) selon l'orientation.
    - "E" : width -> horizontal (E), length -> vertical (N)
    - "N" : width -> vertical (N),   length -> horizontal (E)
    """
    o = (orientation or "").strip().upper()
    if o == "E":
        E_dim = width
        N_dim = length
    elif o == "N":
        E_dim = length
        N_dim = width
    else:
        raise ValueError('Orientation invalide : utiliser "E" ou "N".')
    return E_dim, N_dim


def compute_nodal_weights(E: float, N: float, Ec: float, Nc: float, W: float) -> Dict[str, float]:
    """
    Répartition par aires (équivalente bilinéaire) :
        A = E * N
        w1 = W * (E - Ec) * (N - Nc) / A
        w2 = W *  Ec      * (N - Nc) / A
        w3 = W *  Ec      *  Nc      / A
        w4 = W * (E - Ec) *  Nc      / A
    """
    if not (0.0 <= Ec <= E and 0.0 <= Nc <= N):
        raise ValueError(
            f"Ec ({Ec}) doit être dans [0, {E}] et Nc ({Nc}) dans [0, {N}] (origine S1 au sud-ouest)."
        )

    A = E * N
    if A == 0:
        raise ValueError("Dimensions E et N doivent être strictement positives.")

    w1 = W * (E - Ec) * (N - Nc) / A
    w2 = W *  Ec      * (N - Nc) / A
    w3 = W *  Ec      *  Nc      / A
    w4 = W * (E - Ec) *  Nc      / A

    # Correction minime des arrondis (numérique)
    total = w1 + w2 + w3 + w4
    if not math.isclose(total, W, rel_tol=1e-9, abs_tol=1e-6):
        w3 += (W - total)

    return {"w1": w1, "w2": w2, "w3": w3, "w4": w4}


# ======================
# Utilitaires
# ======================

def parse_float_any(text: str) -> float:
    """
    Accepte : "1128.15", "1128,15", "1128.15mm", "1128,15 mm", "23634.14kg"…
    - remplace ',' par '.'
    - retire espaces et suffixes mm/kg (insensibles à la casse)
    - extrait le premier flottant
    """
    if text is None:
        return 0.0
    s = str(text).strip().replace(" ", "")
    s = s.replace(",", ".")
    s = re.sub(r'(mm|kg)$', '', s, flags=re.IGNORECASE)
    m = re.search(r'[-+]?\d+(?:\.\d+)?', s)
    if not m:
        return 0.0
    try:
        return float(m.group(0))
    except Exception:
        return 0.0


def round_w_rule(x: float) -> float:
    """
    Arrondi spécial par tranches de 100 :
    - reste (x % 100) ∈ [0, 25.5]   -> vers "00"
    - reste ∈ (25.5, 75.5]          -> vers "50"
    - reste ∈ (75.5, 100)           -> vers "+100"
    Exemples : 525.4 -> 500 ; 525.6 -> 550 ; 550.1 -> 550 ; 575.6 -> 600
    """
    if x < 0:
        # applique la même logique sur la valeur absolue puis remet le signe
        return -round_w_rule(-x)
    base = math.floor(x / 100.0) * 100.0
    r = x - base
    if r <= 25.5:
        return base
    elif r <= 75.5:
        return base + 50.0
    else:
        return base + 100.0


def rounded_weights(weights: Dict[str, float]) -> Dict[str, float]:
    """Applique la règle d'arrondi à chaque Wn."""
    return {k: round_w_rule(v) for k, v in weights.items()}


def _timestamp() -> str:
    """Renvoie YYYYMMDD_HHMMSS."""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _safe_trigram(s: str) -> str:
    """Nettoie le trigramme : majuscules, lettres/chiffres/underscore uniquement."""
    s = (s or "TRI").upper()
    s = re.sub(r"[^A-Z0-9_]", "", s)
    return s or "TRI"


# ======================
# Dessin PNG (sans axes) + indicateur Nord
# ======================

def _draw_origin_symbol(ax, x, y, size):
    """Symbole d'origine (cercle + croix) centré en (x,y). 'size' = rayon."""
    circ = plt.Circle((x, y), radius=size, fill=False, linewidth=1.8, color="#0b5ed7")
    ax.add_patch(circ)
    ax.plot([x - size, x + size], [y, y], color="#0b5ed7", linewidth=1.4)
    ax.plot([x, x], [y - size, y + size], color="#0b5ed7", linewidth=1.4)


def _draw_n_indicator(ax, color="#0b5ed7"):
    """Affiche 'N' + un petit triangle ▲ en HAUT-GAUCHE (coordonnées d'axes)."""
    ax.text(0.02, 0.98, "N", transform=ax.transAxes, ha="left", va="top",
            fontsize=12, color=color, fontweight="bold")
    ax.text(0.023, 0.955, "▲", transform=ax.transAxes, ha="left", va="top",
            fontsize=10, color=color)


def draw_png(geom: Geometry, w_raw: Dict[str, float], w_round: Dict[str, float],
             out_png: str) -> None:
    """
    Dessine le plan 2D et exporte le PNG.
    - Affiche les Wn arrondis selon la règle 00/50/100
    - Affiche ΣWn(arrondis) en bas-droite du PNG (coordonnées d'axes)
    """
    E, N, Ec, Nc = geom.E, geom.N, geom.Ec, geom.Nc

    fig, ax = plt.subplots(figsize=(8, 8), dpi=150)

    # Rectangle (cadre)
    ax.plot([0, E, E, 0, 0], [0, 0, N, N, 0], color="#0b5ed7", linewidth=2)

    # Lignes de repère CoG
    ax.axvline(Ec, linestyle="--", color="#0b5ed7", linewidth=1)
    ax.axhline(Nc, linestyle="--", color="#0b5ed7", linewidth=1)

    # CoG
    ax.plot(Ec, Nc, marker="o", markersize=6, color="#ff7f0e")

    # Offsets d'étiquettes (basés sur l'échelle dominante)
    M = max(E, N) if max(E, N) > 0 else 1.0
    s_off_x = 0.025 * M
    s_off_y = 0.025 * M
    w_off_x = 0.045 * M
    w_off_y = 0.055 * M

    # Sommets (avec marges)
    ax.text(0 - s_off_x, 0 - s_off_y, "S1", ha="right", va="top")
    ax.text(E + s_off_x, 0 - s_off_y, "S2", ha="left",  va="top")
    ax.text(E + s_off_x, N + s_off_y, "S3", ha="left",  va="bottom")
    ax.text(0 - s_off_x, N + s_off_y, "S4", ha="right", va="bottom")

    # Symbole d'origine sur S1 — diamètre doublé (rayon ×2)
    _draw_origin_symbol(ax, 0.0, 0.0, size=0.04 * min(E, N))

    # Poids (SO/SE/NE/NO) — affichage ARRONDI sans décimales
    ax.text(0 - w_off_x, 0 - w_off_y, f"w1 = {w_round['w1']:.0f} kg", ha="right", va="top")
    ax.text(E + w_off_x, 0 - w_off_y, f"w2 = {w_round['w2']:.0f} kg", ha="left",  va="top")
    ax.text(E + w_off_x, N + w_off_y, f"w3 = {w_round['w3']:.0f} kg", ha="left",  va="bottom")
    ax.text(0 - w_off_x, N + w_off_y, f"w4 = {w_round['w4']:.0f} kg", ha="right", va="bottom")

    # Indicateur "N" en haut-gauche (fixe)
    _draw_n_indicator(ax, color="#0b5ed7")

    # Total recalculé (somme des Wn arrondis) — bas-droite du canevas
    total_r = sum(w_round.values())
    ax.text(0.98, 0.02, f"ΣWn (arrondis) = {total_r:.0f} kg",
            transform=ax.transAxes, ha="right", va="bottom",
            fontsize=10, color="#0b5ed7", fontweight="bold")

    # Mise en page
    ax.set_aspect("equal", adjustable="box")
    ax.set_xlim(-0.50*E, 1.30*E)
    ax.set_ylim(-0.30*N, 1.35*N)
    ax.axis("off")

    plt.tight_layout()
    plt.savefig(out_png, bbox_inches="tight", pad_inches=0.15)
    plt.close(fig)


def open_folder_and_file(path_to_file: str) -> None:
    """Ouvre l'explorateur sur le dossier et tente d'ouvrir le fichier."""
    try:
        file_path = os.path.abspath(path_to_file)
        folder = os.path.dirname(file_path)

        if os.name == "nt":
            try:
                os.system(f'explorer /select,"{file_path}"')
            except Exception:
                pass
            try:
                os.startfile(file_path)  # type: ignore[attr-defined]
            except Exception:
                pass
            try:
                os.startfile(folder)  # type: ignore[attr-defined]
            except Exception:
                pass
        else:
            if sys.platform == "darwin":
                os.system(f'open "{folder}"')
                os.system(f'open "{file_path}"')
            else:
                os.system(f'xdg-open "{folder}"')
                os.system(f'xdg-open "{file_path}"')
    except Exception as e:
        print(f"Ouverture explorateur/fichier échouée : {e}")


# ======================
# Interface Qt5 (2 containers)
# ======================

class MainWindow(QtWidgets.QDialog):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Répartition nodale et génération PNG")
        self.setMinimumWidth(780)
        self._build_ui()
        self._set_defaults()

    def _build_ui(self):
        root = QtWidgets.QVBoxLayout(self)

        # -------- Container 1 (Header : Orientation + CoG + W) --------
        self.header_box = QtWidgets.QGroupBox()
        header_layout = QtWidgets.QHBoxLayout(self.header_box)
        self.orientation_lbl = QtWidgets.QLabel()
        self.cog_lbl = QtWidgets.QLabel()
        self.w_lbl = QtWidgets.QLabel()
        for lbl in (self.orientation_lbl, self.cog_lbl, self.w_lbl):
            lbl.setStyleSheet("font-weight:600;")
        header_layout.addWidget(self.orientation_lbl)
        header_layout.addSpacing(20)
        header_layout.addWidget(self.cog_lbl)
        header_layout.addSpacing(20)
        header_layout.addWidget(self.w_lbl)
        header_layout.addStretch(1)
        root.addWidget(self.header_box)

        # -------- Formulaire de paramètres --------
        form = QtWidgets.QFormLayout()

        self.orientation_cb = QtWidgets.QComboBox()
        self.orientation_cb.addItems(["E", "N"])
        form.addRow("Orientation (E/N)", self.orientation_cb)

        # LineEdits pour collages libres (1128,15mm etc.)
        def mk_lineedit(placeholder: str, style: str = ""):
            le = QtWidgets.QLineEdit()
            le.setPlaceholderText(placeholder)
            if style:
                le.setStyleSheet(style)
            return le

        self.width_le   = mk_lineedit("ex. 2438.4 mm")
        self.length_le  = mk_lineedit("ex. 12192 mm")
        self.Ec_le      = mk_lineedit("ex. 1095.91 mm", style="background-color:#dff6dd;")
        self.Nc_le      = mk_lineedit("ex. 5805.25 mm", style="background-color:#dff6dd;")
        self.W_le       = mk_lineedit("ex. 12109.65 kg", style="background-color:#dff6dd;")

        form.addRow("Largeur (fixée)", self.width_le)
        form.addRow("Longueur (qui suit)", self.length_le)
        form.addRow("Ec (mm)", self.Ec_le)
        form.addRow("Nc (mm)", self.Nc_le)
        form.addRow("W (kg)", self.W_le)

        # Sortie PNG : dossier + TRIGRAMME PROJET
        h_out = QtWidgets.QHBoxLayout()
        self.out_dir_le = QtWidgets.QLineEdit()
        self.out_browse_btn = QtWidgets.QPushButton("Parcourir…")
        self.out_browse_btn.clicked.connect(self._browse_dir)
        h_out.addWidget(self.out_dir_le)
        h_out.addWidget(self.out_browse_btn)
        form.addRow("Dossier de sortie PNG", h_out)

        self.trigram_le = QtWidgets.QLineEdit()
        self.trigram_le.setPlaceholderText("ex. ABC")
        form.addRow("TRIGRAMME PROJET", self.trigram_le)

        root.addLayout(form)

        # -------- Container 2 (Plot viewer) --------
        self.plot_box = QtWidgets.QGroupBox("Aperçu du PNG")
        plot_layout = QtWidgets.QVBoxLayout(self.plot_box)
        self.image_label = QtWidgets.QLabel()
        self.image_label.setAlignment(QtCore.Qt.AlignCenter)
        self.image_label.setMinimumHeight(380)
        self.image_label.setStyleSheet("background:#f6f8fa; border:1px solid #d0d7de;")
        plot_layout.addWidget(self.image_label)
        root.addWidget(self.plot_box)

        # -------- Logs --------
        self.log_te = QtWidgets.QPlainTextEdit()
        self.log_te.setReadOnly(True)
        self.log_te.setMaximumBlockCount(500)
        self.log_te.setFixedHeight(120)
        font = QtGui.QFont("Consolas")
        self.log_te.setFont(font)
        root.addWidget(self.log_te)

        # -------- Boutons --------
        btns = QtWidgets.QDialogButtonBox()
        self.run_btn = btns.addButton("Exécuter", QtWidgets.QDialogButtonBox.AcceptRole)
        self.cancel_btn = btns.addButton("Annuler", QtWidgets.QDialogButtonBox.RejectRole)
        self.run_btn.clicked.connect(self.on_run)
        self.cancel_btn.clicked.connect(self.reject)
        root.addWidget(btns)

        # Couleurs du champ Orientation (bleu E / rouge N)
        self.orientation_cb.currentTextChanged.connect(self._style_orientation)

    def _set_defaults(self):
        self.orientation_cb.setCurrentText("E")
        self.width_le.setText("2438.4 mm")
        self.length_le.setText("12192.0 mm")
        self.Ec_le.setText("1095.91 mm")
        self.Nc_le.setText("5805.25 mm")
        self.W_le.setText("12109.65 kg")
        self.out_dir_le.setText(os.path.abspath("."))
        self.trigram_le.setText("TRI")

        # Header init & connexions
        self._update_header()
        for le in (self.Ec_le, self.Nc_le, self.W_le, self.width_le, self.length_le):
            le.textChanged.connect(self._update_header)
        self.orientation_cb.currentTextChanged.connect(self._update_header)

        # Applique le style initial du champ Orientation
        self._style_orientation(self.orientation_cb.currentText())

    def _style_orientation(self, value: str):
        """Bleu pastel si E, rouge pastel si N (sur le champ Orientation)."""
        v = (value or "").strip().upper()
        if v == "E":
            self.orientation_cb.setStyleSheet("QComboBox{background-color:#dbeafe;}")
        elif v == "N":
            self.orientation_cb.setStyleSheet("QComboBox{background-color:#fde2e1;}")
        else:
            self.orientation_cb.setStyleSheet("")

    def _update_header(self):
        orientation = self.orientation_cb.currentText().strip().upper()
        Ecv = parse_float_any(self.Ec_le.text())
        Ncv = parse_float_any(self.Nc_le.text())
        Wv  = parse_float_any(self.W_le.text())
        self.orientation_lbl.setText(f"Orientation : {orientation}")
        self.cog_lbl.setText(f"CoG : Ec={Ecv:.2f}  Nc={Ncv:.2f}")
        self.w_lbl.setText(f"W : {Wv:.2f} kg")

    def _browse_dir(self):
        d = QtWidgets.QFileDialog.getExistingDirectory(self, "Choisir un dossier de sortie", self.out_dir_le.text())
        if d:
            self.out_dir_le.setText(d)

    def log(self, msg: str):
        self.log_te.appendPlainText(msg)
        self.log_te.verticalScrollBar().setValue(self.log_te.verticalScrollBar().maximum())

    def _show_image(self, path: str):
        pix = QtGui.QPixmap(path)
        if not pix.isNull():
            self.image_label.setPixmap(
                pix.scaled(self.image_label.size(), QtCore.Qt.KeepAspectRatio, QtCore.Qt.SmoothTransformation)
            )

    def resizeEvent(self, event: QtGui.QResizeEvent) -> None:
        super().resizeEvent(event)
        if getattr(self, "_last_png_path", None) and self.image_label.pixmap():
            self._show_image(self._last_png_path)

    def on_run(self):
        try:
            orientation = self.orientation_cb.currentText().strip().upper()

            width  = parse_float_any(self.width_le.text())
            length = parse_float_any(self.length_le.text())
            Ec     = parse_float_any(self.Ec_le.text())
            Nc     = parse_float_any(self.Nc_le.text())
            W      = parse_float_any(self.W_le.text())

            out_dir = self.out_dir_le.text().strip()
            tri = _safe_trigram(self.trigram_le.text())

            if not out_dir:
                raise ValueError("Veuillez choisir un dossier de sortie.")
            if not os.path.isdir(out_dir):
                os.makedirs(out_dir, exist_ok=True)

            # Nouveau fichier à chaque exécution
            filename = f"{tri}_répartition_poids_{_timestamp()}.png"
            out_png = os.path.join(out_dir, filename)

            # 1) Dimensions E,N selon orientation
            E_dim, N_dim = dims_from_orientation(orientation, width, length)

            # 2) Vérification Ec,Nc
            if not (0.0 <= Ec <= E_dim and 0.0 <= Nc <= N_dim):
                raise ValueError(
                    f"Ec ({Ec}) doit être dans [0, {E_dim}] et Nc ({Nc}) dans [0, {N_dim}] "
                    "(origine S1 au sud-ouest)."
                )

            geom = Geometry(E=E_dim, N=N_dim, Ec=Ec, Nc=Nc, W=W)

            # 3) Poids nodaux (bruts)
            w_raw = compute_nodal_weights(geom.E, geom.N, geom.Ec, geom.Nc, geom.W)
            # 3b) Poids arrondis selon la règle 00/50/100
            w_round = rounded_weights(w_raw)

            # 4) Dessin PNG (affiche les arrondis + total arrondi)
            draw_png(geom, w_raw, w_round, out_png=out_png)
            self._last_png_path = out_png

            # 5) Aperçu
            self._show_image(out_png)

            # 6) Logs + ouverture explorateur + image
            self.log(f"Fichier : {out_png}")
            self.log(f"Orientation={orientation} | E={geom.E:.3f} N={geom.N:.3f} | "
                     f"Ec={geom.Ec:.2f} Nc={geom.Nc:.2f} | W={geom.W:.2f}")
            self.log("Poids bruts : " + ", ".join(f"{k}={v:.2f}" for k, v in w_raw.items()))
            self.log("Poids arrondis : " + ", ".join(f"{k}={v:.0f}" for k, v in w_round.items()))
            self.log(f"ΣWn (arrondis) = {sum(w_round.values()):.0f} kg")

            open_folder_and_file(out_png)

        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Erreur", str(e))
            self.log(f"[ERREUR] {e}")


def main():
    app = QtWidgets.QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()

