#!/usr/bin/env bash
# Builds the images of Word4Word Bench in the local Docker store from the Dockerfiles next to this
# script, writes the list of them to images.txt next to it, and writes the skill of F-Office to
# skills/foffice in the folder above it, which the runs of the command line arm give the agent
# with `--skill`. Every Dockerfile takes what it installs from a pinned source: Debian by digest
# with exact package versions, and Codex and F-Office from their public releases, checked against
# their SHA-256. No build reads a file of the machine.
#
# First it builds Codex's image (codex.Dockerfile), which holds only the agent's program. Each
# word processor then has the agent's images of its arms, from <name>.Dockerfile, such as
# f-office or libreoffice: one for each condition, from the Dockerfile's target of the
# condition's name, tool-only or open, named <name>-<condition> in images.txt. Each copies Codex
# from Codex's image. The verifier's image (verifier.Dockerfile) builds on top of F-Office's
# tool-only image, the image that each task names, since the verifier checks the package with
# foffice. The skill comes out of F-Office's tool-only image, where `foffice skill` wrote it.
#
# Each tag names the first 12 hexadecimal digits of a SHA-256 of what the image is made from: the
# Dockerfile, and for an agent's image also its target and the tag of Codex's image, and for the
# verifier the tag of F-Office's tool-only image. So the same Dockerfiles give the same tags, and
# the tags in the tasks and the configs match the images that this script builds.
# Usage: image/build-images.sh
set -euo pipefail
# Docker's default builder keeps the images in the local store, where the later builds and Harbor
# find them.
export BUILDX_BUILDER=default
here=$(cd "$(dirname "$0")" && pwd)
root=$(dirname "$here")
repository=word4word-bench
# The first 12 hexadecimal digits of the SHA-256 of the Dockerfile $1 and the words $2.
digest() {
  { sha256sum <"$1"; echo "$2"; } | sha256sum | cut -c1-12
}
# Builds the Dockerfile $1 as the tag $2 with no context folder, with the further arguments.
build() {
  local dockerfile=$1 tag=$2
  shift 2
  docker build -q "$@" -t "$tag" - <"$dockerfile" >/dev/null
}
codex=$repository:codex-$(digest "$here/codex.Dockerfile" "")
build "$here/codex.Dockerfile" "$codex"
lines=""
agent=""
for dockerfile in "$here"/*.Dockerfile; do
  name=${dockerfile##*/}
  name=${name%.Dockerfile}
  case "$name" in codex | verifier) continue ;; esac
  for condition in tool-only open; do
    tag=$repository:$name-$condition-$(digest "$dockerfile" "$condition $codex")
    build "$dockerfile" "$tag" --target "$condition" --build-arg "CODEX=$codex"
    lines+="$name-$condition $tag"$'\n'
    [ "$name-$condition" = f-office-tool-only ] && agent=$tag
  done
done
if [ -z "$agent" ]; then
  echo "no f-office.Dockerfile, on which the verifier's image builds" >&2
  exit 2
fi
verifier=$repository:verifier-$(digest "$here/verifier.Dockerfile" "$agent")
build "$here/verifier.Dockerfile" "$verifier" --build-arg "AGENT=$agent"
rm -rf -- "${root:?}/skills"
mkdir -p "$root/skills"
container=$(docker create "$agent")
docker cp -q "$container:/opt/foffice/skills/." "$root/skills/"
docker rm "$container" >/dev/null
printf '%sverifier %s\n' "$lines" "$verifier" >|"$here/images.txt"
cat "$here/images.txt"
