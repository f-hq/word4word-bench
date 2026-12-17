#!/bin/bash
# The oracle of article-heading-page: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"page":23}' > /app/out/answer.json
