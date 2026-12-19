#!/bin/sh
# FiscaHUB (b2863): escribe fuentes_huellas.txt, el SHA-256 de cada .csv/.json del repo en formato de sha256sum
# ("<hash>  <archivo>"). El libro lo baja una vez por ACTUALIZAR FUENTES y solo baja y recarga las listas cuyo archivo
# cambio. El hash es el de los bytes que sirve raw.githubusercontent.com: los del blob de git, no los del disco.
# (b2865) Y mantiene fuentes_huellas_hist.txt: un bloque "@<sello>" por cada fuentes_version.txt publicado, con las
# huellas de ese momento. Un libro que nunca registro sus huellas mira el bloque del sello con que se actualizo por
# ultima vez y da por al dia las listas que no cambiaron desde entonces, sin rehacerlas.
#   sh huellas.sh        -> desde el indice (gancho pre-commit y workflow, antes del commit)
#   sh huellas.sh HEAD   -> desde un commit (workflow de huellas, despues de un push)
ref="${1:-}"
git ls-files -- '*.csv' '*.json' | LC_ALL=C sort | while read -r f; do
  h=$(git show "${ref}:${f}" | sha256sum | cut -d' ' -f1)
  printf '%s  %s\n' "$h" "$f"
done > fuentes_huellas.txt
git add fuentes_huellas.txt

sello=$(git show "${ref}:fuentes_version.txt" 2>/dev/null | tr -d '\r\n')
if [ -n "$sello" ]; then
  {
    if [ -f fuentes_huellas_hist.txt ]; then
      awk -v s="@$sello" '/^@/{salta=($0==s)} !salta' fuentes_huellas_hist.txt
    fi
    printf '@%s\n' "$sello"
    cat fuentes_huellas.txt
  } > fuentes_huellas_hist.tmp && mv fuentes_huellas_hist.tmp fuentes_huellas_hist.txt
  git add fuentes_huellas_hist.txt
fi
