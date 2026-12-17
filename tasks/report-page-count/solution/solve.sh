#!/bin/bash
# The oracle of report-page-count: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":35}' > /app/out/answer.json
