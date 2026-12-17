#!/bin/bash
# The oracle of guideline-heading-page: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"page":50}' > /app/out/answer.json
