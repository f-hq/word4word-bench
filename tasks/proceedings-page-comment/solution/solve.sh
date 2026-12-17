#!/bin/bash
# The oracle of proceedings-page-comment, in the container of the run's word processor, which the run's
# config names in WORD4WORD_PROCESSOR (f-office, the task's own image, without a config):
# - f-office: writes the comment with foffice.
# - libreoffice: copies the output with the comment that the build wrote into the package's XML, because LibreOffice's save moves Word's pages.
set -euo pipefail
processor=${WORD4WORD_PROCESSOR:-f-office}
case "$processor" in
  f-office)
    foffice=/opt/foffice/bin/foffice
    cd /app
    mkdir -p out
    "$foffice" edit proceedings.docx /solution/edits-1.json --out out/proceedings.docx --overwrite --format json > /dev/null
    ;;
  libreoffice)
    cd /app
    mkdir -p out
    cp /solution/out/proceedings.docx out/proceedings.docx
    ;;
  *)
    echo "no oracle for the word processor '$processor'" >&2
    exit 2
    ;;
esac
