#!/usr/bin/env bash
# Crea etiquetas, milestones e issues en GitHub a partir de docs/issues.csv
# Requisitos: gh instalado y sesion iniciada (gh auth login). Uso: ./scripts/crear_issues.sh usuario/repositorio
set -euo pipefail
REPO="$1"
gh api repos/$REPO/milestones -f title="Beta" -f due_on="2026-11-27T23:59:00Z" -f description="Todo el codigo de desarrollo" >/dev/null || true
gh api repos/$REPO/milestones -f title="GA" -f due_on="2026-12-10T23:59:00Z" -f description="Codigo final (General Availability)" >/dev/null || true
for l in feature bug mejora seguridad pruebas documentación fuera-de-alcance-v1 futuro prioridad-alta prioridad-media E1 E2 E3 E4 E5 E6 E7 E8 "E3/E4"; do gh label create "$l" -R "$REPO" 2>/dev/null || true; done
python3 - "$REPO" <<'PY'
import csv,subprocess,sys
repo=sys.argv[1]
for r in csv.DictReader(open('docs/issues.csv',encoding='utf-8-sig')):
    body=f"{r['Descripcion y detalle']}\n\n**Justificacion:** {r['Justificacion']}\n**Criterio de aceptacion:** {r['Criterio de aceptacion']}\n**No se cubre en la primera version:** {r['No se cubre en la primera version']}\n**Estimacion:** {r['Horas estimadas']} h"
    cmd=["gh","issue","create","-R",repo,"--title",r['Titulo'],"--body",body,"--label",r['Etiquetas']]
    if r['Milestone'] in ('Beta','GA'): cmd+=["--milestone",r['Milestone']]
    subprocess.run(cmd,check=True)
PY
