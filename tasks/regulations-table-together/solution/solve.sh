#!/bin/bash
# The oracle of regulations-table-together, in the container of the run's word processor, which the run's
# config names in WORD4WORD_PROCESSOR (f-office, the task's own image, without a config):
# - f-office: writes the options that keep the item together with foffice.
# - libreoffice: copies the output with the options that keep the item together that the build wrote into the package's XML, because LibreOffice's save moves Word's pages.
set -euo pipefail
processor=${WORD4WORD_PROCESSOR:-f-office}
case "$processor" in
  f-office)
    foffice=/opt/foffice/bin/foffice
    cd /app
    mkdir -p out
    "$foffice" edit regulations.docx /solution/edits-1.json --out out/regulations.docx --overwrite --format json > /dev/null
    ;;
  libreoffice)
    cd /app
    mkdir -p out
    cp /solution/out/regulations.docx out/regulations.docx
    ;;
  *)
    echo "no oracle for the word processor '$processor'" >&2
    exit 2
    ;;
esac
