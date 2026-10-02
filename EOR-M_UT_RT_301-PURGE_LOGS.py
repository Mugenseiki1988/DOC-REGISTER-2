# purge_logs.py
from pathlib import Path

FILES = [
    r"S:\23-PYT_CHECK\0_TRACABILITY\state_log.txt",
    r"S:\23-PYT_CHECK\0_TRACABILITY\session_enregistrement.txt",
]

def purge_file(p: Path) -> None:
    # Crée le dossier si nécessaire
    p.parent.mkdir(parents=True, exist_ok=True)
    # Tronque (vide) le fichier — le crée s'il n'existe pas
    p.write_text("", encoding="utf-8")
    # Vérifie qu'il n'y a plus aucune ligne
    content = p.read_text(encoding="utf-8")
    lines = 0 if content == "" else content.count("\n") + 1
    if lines == 0:
        print(f"OK : « {p} » est vide (0 ligne).")
    else:
        print(f"ATTENTION : « {p} » contient encore {lines} ligne(s).")

def main():
    for fp in FILES:
        try:
            purge_file(Path(fp))
        except PermissionError:
            print(f"ERREUR : accès refusé à « {fp} ». Ferme le fichier et réessaie.")
        except Exception as e:
            print(f"ERREUR : impossible de purger « {fp} » ({e}).")

if __name__ == "__main__":
    main()