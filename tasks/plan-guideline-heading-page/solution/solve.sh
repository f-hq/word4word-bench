#!/bin/bash
# The oracle of plan-guideline-heading-page: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"page":4}' > /app/out/answer.json
