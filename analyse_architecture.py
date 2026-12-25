"""Analyse edt_app.py : taille des fonctions, doublons, code mort et diagramme Mermaid (ARCHITECTURE.md)."""
import ast
import re
import sys
from collections import Counter, defaultdict

chemin = sys.argv[1] if len(sys.argv) > 1 else "edt_app.py"
source = open(chemin, encoding="utf-8").read()
arbre = ast.parse(source)
lignes = source.split("\n")

fonctions = [n for n in arbre.body if isinstance(n, ast.FunctionDef)]
usages = Counter(re.findall(r"[A-Za-z_0-9\u00C0-\u00FF]+", source))


def groupe(nom):
    n = nom.lstrip("_")
    for prefixe, g in [("pfe", "PFE"), ("lab", "Lab virtuel"), ("notes", "Notes"), ("au", "Surveillances"),
                       ("pe", "Examens"), ("edt", "Emplois du temps"), ("generate", "Exports"),
                       ("generer", "Exports"), ("run", "Modules principaux"), ("render", "Interface"),
                       ("afficher", "Interface"), ("kv", "Persistance"), ("stats", "Statistiques")]:
        if n.lower().startswith(prefixe):
            return g
    return "Utilitaires"


groupes = defaultdict(list)
for f in fonctions:
    groupes[groupe(f.name)].append(f)

sorties = ["# Architecture de edt_app.py", "",
           f"- Lignes : {len(lignes)} | fonctions de premier niveau : {len(fonctions)}", "",
           "## Fonctions les plus volumineuses"]
for f in sorted(fonctions, key=lambda x: x.end_lineno - x.lineno, reverse=True)[:15]:
    sorties.append(f"- `{f.name}` : {f.end_lineno - f.lineno + 1} lignes (l.{f.lineno})")

doublons = [k for k, v in Counter(f.name for f in fonctions).items() if v > 1]
sorties += ["", "## Fonctions définies plusieurs fois", *(f"- `{d}`" for d in doublons)]
morts = [f for f in fonctions if usages[f.name] <= 1]
sorties += ["", f"## Fonctions jamais appelées ({len(morts)})",
            *(f"- `{f.name}` ({f.end_lineno - f.lineno + 1} lignes)" for f in morts[:60])]

sorties += ["", "## Diagramme Mermaid", "```mermaid", "flowchart TD",
            "  APP[edt_app.py - Streamlit] --> CFG[Semestre S1/S2 + fichiers sources]",
            "  CFG --> DB[(Supabase)]", "  CFG --> XLS[Fichiers Excel]"]
for i, (g, fs) in enumerate(sorted(groupes.items())):
    gid = f"G{i}"
    taille = sum(f.end_lineno - f.lineno + 1 for f in fs)
    sorties.append(f"  APP --> {gid}[{g} : {len(fs)} fonctions, {taille} lignes]")
sorties.append("```")
open("ARCHITECTURE.md", "w", encoding="utf-8").write("\n".join(sorties) + "\n")
print("ARCHITECTURE.md généré")
