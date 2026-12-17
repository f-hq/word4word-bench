#!/bin/bash
# The oracle of memorandum-heading-page: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"page":12}' > /app/out/answer.json
