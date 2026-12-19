#!/bin/sh
# FiscaHUB (b2863): escribe fuentes_huellas.txt, el SHA-256 de cada .csv/.json del repo en formato de sha256sum
# ("<hash>  <archivo>"). El libro lo baja una vez por ACTUALIZAR FUENTES y solo baja y recarga las listas cuyo archivo
# cambio. El hash es el de los bytes que sirve raw.githubusercontent.com: los del blob de git, no los del disco.
#   sh huellas.sh        -> desde el indice (gancho pre-commit y workflow, antes del commit)
#   sh huellas.sh HEAD   -> desde un commit (workflow de huellas, despues de un push)
ref="${1:-}"
git ls-files -- '*.csv' '*.json' | LC_ALL=C sort | while read -r f; do
  h=$(git show "${ref}:${f}" | sha256sum | cut -d' ' -f1)
  printf '%s  %s\n' "$h" "$f"
done > fuentes_huellas.txt
git add fuentes_huellas.txt
