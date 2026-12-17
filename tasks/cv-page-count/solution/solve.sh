#!/bin/bash
# The oracle of cv-page-count: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":36}' > /app/out/answer.json
