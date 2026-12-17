#!/bin/bash
# The oracle of paper-table-pages: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":[20,21,22]}' > /app/out/answer.json
