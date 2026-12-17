#!/bin/bash
# The oracle of law-article-page-count: writes the answer that Word's pages give.
set -euo pipefail
mkdir -p /app/out
printf '%s\n' '{"pages":39}' > /app/out/answer.json
