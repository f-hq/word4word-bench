#!/bin/bash
# The oracle of municipal-report-landscape-pages: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":[16,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,36,37,38,39]}' > /app/out/answer.json
