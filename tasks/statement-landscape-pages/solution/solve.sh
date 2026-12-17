#!/bin/bash
# The oracle of statement-landscape-pages: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":[10,11,12,25]}' > /app/out/answer.json
