#!/bin/bash
# The oracle of redevelopment-act-fewer-pages, in the container of the run's word processor, which the run's
# config names in WORD4WORD_PROCESSOR (f-office, the task's own image, without a config):
# - f-office: writes the space of a style's paragraphs with foffice.
# - libreoffice: copies the output with the space of a style's paragraphs that the build wrote into the package's XML, because LibreOffice's save moves Word's pages.
set -euo pipefail
processor=${WORD4WORD_PROCESSOR:-f-office}
case "$processor" in
  f-office)
    foffice=/opt/foffice/bin/foffice
    cd /app
    mkdir -p out
    "$foffice" edit redevelopment-act.docx /solution/edits-1.json --out out/redevelopment-act.docx --overwrite --format json > /dev/null
    ;;
  libreoffice)
    cd /app
    mkdir -p out
    cp /solution/out/redevelopment-act.docx out/redevelopment-act.docx
    ;;
  *)
    echo "no oracle for the word processor '$processor'" >&2
    exit 2
    ;;
esac
