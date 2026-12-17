#!/bin/bash
# The oracle of health-plan-chart-page: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"page":13}' > /app/out/answer.json
