# Codex, the agent of Word4Word Bench's runs, in an image that holds only /opt/codex: OpenAI's
# own package of the release rust-v0.178.0 (the version of the gpt-6.1-sol run of 2026-12-16) for
# the machine's architecture, checked against the SHA-256 that GitHub records for the release's
# file. The package holds what npm's install of the same version runs: `codex`, the host of its
# code mode, through which Codex runs every command, its exec server, and ripgrep. Each word
# processor's image copies it and links /usr/local/bin/codex to it, so that Harbor finds Codex in
# place and installs nothing at the start of a trial: Harbor's own install of Codex brings
# Node.js, npm and Python into the container. image/build-images.sh builds it from this file
# alone, with an empty context folder.
FROM scratch AS release-arm64
ADD --checksum=sha256:bff839b7a3e92e73b3258f3edf5c518ce2c14d25541430f1e74f8bbb2fcaeb5c \
    https://github.com/openai/codex/releases/download/rust-v0.178.0/codex-package-aarch64-unknown-linux-musl.tar.gz \
    /codex.tar.gz

FROM scratch AS release-amd64
ADD --checksum=sha256:493626d618ba486c9322d273f475d28ab55d45301c4827f148b702a39377a84d \
    https://github.com/openai/codex/releases/download/rust-v0.178.0/codex-package-x86_64-unknown-linux-musl.tar.gz \
    /codex.tar.gz

FROM release-${TARGETARCH} AS release

FROM debian@sha256:8aa5a7bf5a1955bddbe7d74fcdd0b91ab30e74362a8b73af672b0481b35b44a0 AS unpack
COPY --from=release /codex.tar.gz /tmp/codex.tar.gz
RUN mkdir /opt/codex && tar -xzf /tmp/codex.tar.gz -C /opt/codex --no-same-owner

FROM scratch
COPY --from=unpack /opt/codex /opt/codex
