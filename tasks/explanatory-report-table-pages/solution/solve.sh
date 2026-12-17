#!/bin/bash
# The oracle of explanatory-report-table-pages: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":[13]}' > /app/out/answer.json
