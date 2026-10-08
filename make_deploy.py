"""Fabrique l'archive de déploiement de MCP Office (code + modèles embarqués + kit d'installation locale).

Usage :
    python make_deploy.py [--out ..]

Contenu, sous un dossier racine `mcp-office/` : fichiers suivis par git et nouveaux fichiers non ignorés, plus
`catalog/bundle/` (modèles d'entreprise C2 et bibliothèque d'UO, jamais versionnés) et un fichier `VERSION`.
Jamais de `.env` (clé d'API). ⚠ L'archive est C2 - restricted : diffusion interne uniquement.
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
import zipfile
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def git(*args: str) -> str:
    return subprocess.run(["git", "-C", str(ROOT), *args], capture_output=True, text=True, check=True).stdout


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, default=ROOT.parent)
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    fichiers = set(f for f in git("ls-files", "--cached", "--others", "--exclude-standard", "-z").split("\0")
                   if f and (ROOT / f).is_file())
    bundle = ROOT / "catalog" / "bundle"
    if bundle.is_dir():
        fichiers |= {p.relative_to(ROOT).as_posix() for p in bundle.rglob("*") if p.is_file()}
    else:
        print("⚠ catalog/bundle absent : l'archive ne contiendra pas les modèles d'entreprise")
    interdits = [f for f in fichiers if re.search(r"(^|/)\.env(?!\.example$)|(^|/)(__pycache__|\.git)/", f)]
    if interdits:
        print("❌ archive refusée :", interdits)
        return 1
    commit = git("rev-parse", "--short", "HEAD").strip()
    modifie = bool(git("status", "--porcelain").strip())
    nom = f"mcp-office-deploiement-{datetime.now():%Y-%m-%d}-{commit}{'-modifie' if modifie else ''}.zip"
    dest = args.out / nom
    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(fichiers):
            z.write(ROOT / f, f"mcp-office/{f}")
        z.writestr("mcp-office/VERSION", f"mcp-office\ncommit: {commit}\ndate: {datetime.now().isoformat(timespec='seconds')}\n"
                                         f"modifications non commitées incluses: {'oui' if modifie else 'non'}\n"
                                         f"modèles embarqués: {'oui' if bundle.is_dir() else 'non'}\n")
    print(f"✅ {dest} — {len(fichiers)} fichiers, {dest.stat().st_size / 1e6:.1f} Mo (C2 - restricted)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
