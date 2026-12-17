#!/bin/bash
# The oracle of report-landscape-pages: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":[21,22,23,24,25,26,27,28,29]}' > /app/out/answer.json
