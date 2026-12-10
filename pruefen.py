"""Wird vor jedem Bau ausgefuehrt: bricht ab, wenn im Programm ein Name fehlt
(z. B. eine geloeschte Funktion), damit so ein Fehler nie in eine Version kommt."""
import ast
import builtins
import sys

quelle = open("Briefpapier.py", encoding="utf-8").read()
baum = ast.parse(quelle)
bekannt = set(dir(builtins)) | {"__file__"}
for n in ast.walk(baum):
    if isinstance(n, (ast.FunctionDef, ast.ClassDef)):
        bekannt.add(n.name)
    elif isinstance(n, ast.Name) and isinstance(n.ctx, ast.Store):
        bekannt.add(n.id)
    elif isinstance(n, (ast.Import, ast.ImportFrom)):
        for a in n.names:
            bekannt.add((a.asname or a.name).split(".")[0])
    elif isinstance(n, ast.arg):
        bekannt.add(n.arg)
    elif isinstance(n, ast.ExceptHandler) and n.name:
        bekannt.add(n.name)
fehlend = sorted({n.id for n in ast.walk(baum)
                  if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load)} - bekannt)
if fehlend:
    print("FEHLER – nicht definierte Namen:", ", ".join(fehlend))
    sys.exit(1)
print("Pruefung ok: keine fehlenden Namen")
