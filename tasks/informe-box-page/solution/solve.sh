#!/bin/bash
# The oracle of informe-box-page: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"page":31}' > /app/out/answer.json
