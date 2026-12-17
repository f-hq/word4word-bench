# The agent's images of F-Office's arms of Word4Word Bench, one for each condition, which
# image/build-images.sh builds as the targets tool-only and open, with CODEX the image of
# image/codex.Dockerfile. They take foffice from F-Office's public release v0.10.0 for the
# machine's architecture, checked against the SHA-256 that the release's SHA256SUMS.txt gives.
# - tool-only: Debian slim with foffice outside the path, the skill that `foffice skill` writes,
#   and Codex in /opt/codex, with /usr/local/bin/codex on the path. It holds no Python, no
#   Node.js, no zip tool, no office suite, no compiler and no download tool, and its Perl is
#   Debian's base Perl, which has no zip or compression module.
# - open: tool-only with Python 3 and its zip library, and the zip tools unzip and zip.
ARG CODEX
FROM ${CODEX} AS codex

FROM scratch AS release-arm64
ADD --checksum=sha256:8de844103fc3d11f377cb2a5b386237f7fe5863c8756e46b22f3222d05343d06 \
    https://github.com/osolmaz/f-office/releases/download/v0.10.0/foffice-v0.10.0-aarch64-unknown-linux-gnu.tar.gz \
    /foffice.tar.gz

FROM scratch AS release-amd64
ADD --checksum=sha256:0dec6fce1b00b368744f4f2f8d1a5a35ea21385cbbb9bd7cb182f153eeb6c133 \
    https://github.com/osolmaz/f-office/releases/download/v0.10.0/foffice-v0.10.0-x86_64-unknown-linux-gnu.tar.gz \
    /foffice.tar.gz

FROM release-${TARGETARCH} AS release

FROM debian@sha256:8aa5a7bf5a1955bddbe7d74fcdd0b91ab30e74362a8b73af672b0481b35b44a0 AS unpack
COPY --from=release /foffice.tar.gz /tmp/foffice.tar.gz
RUN mkdir -p /opt/foffice/bin \
    && tar -xzf /tmp/foffice.tar.gz -C /opt/foffice/bin --no-same-owner ./foffice

FROM debian@sha256:8aa5a7bf5a1955bddbe7d74fcdd0b91ab30e74362a8b73af672b0481b35b44a0 AS tool-only
COPY --from=codex /opt/codex /opt/codex
RUN ln -s /opt/codex/bin/codex /usr/local/bin/codex
COPY --from=unpack /opt/foffice/bin/foffice /opt/foffice/bin/foffice
RUN /opt/foffice/bin/foffice skill --outdir /opt/foffice/skills --format quiet
WORKDIR /app

FROM tool-only AS open
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
       python3=3.13.5-1 \
       unzip=6.0-29+deb13u1 \
       zip=3.0-15+deb13u1 \
    && rm -r /var/lib/apt/lists
