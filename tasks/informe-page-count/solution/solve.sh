#!/bin/bash
# The oracle of informe-page-count: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":37}' > /app/out/answer.json
