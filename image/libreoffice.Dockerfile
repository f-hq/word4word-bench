# The agent's images of the LibreOffice arm of Word4Word Bench, one for each condition, which
# image/build-images.sh builds as the targets tool-only and open, from an empty context folder,
# with CODEX the image of image/codex.Dockerfile. Both start from the Debian slim of F-Office's
# arms with Codex, LibreOffice Writer without its GUI, Writer's interface files, without which
# LibreOffice stops when a script adds a comment, its Python bridge, which brings Python 3, the
# Liberation fonts, whose metrics match Arial, Times New Roman and Courier New, the fonts that the
# generated tasks' documents name, and Carlito and Caladea, whose metrics match Calibri and
# Cambria, the fonts of many real documents, for which F-Office's arms have open faces of the
# same widths in foffice. They hold no F-Office.
# - tool-only: without Python's libraries of zip, gzip, bzip2 and xz files (zipfile, zipapp, gzip,
#   bz2, lzma), and with no zip tool, no pip, no Node.js, no compiler and no download tool. Its
#   Perl is Debian's base Perl, which has no zip or compression module. Debian's Python has zlib
#   and the importer of zip files (zipimport) built in, so they stay; the report of the trials
#   counts their use as a breach.
# - open: with Python's whole library and the zip tools unzip and zip.
ARG CODEX
FROM ${CODEX} AS codex

FROM debian@sha256:8aa5a7bf5a1955bddbe7d74fcdd0b91ab30e74362a8b73af672b0481b35b44a0 AS libreoffice
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
       libreoffice-writer-nogui=4:26.8.3.1-0+deb13u1 \
       libreoffice-uiconfig-writer=4:26.8.3.1-0+deb13u1 \
       python3-uno=4:26.8.3.1-0+deb13u1 \
       fonts-liberation=1:2.1.5-3 \
       fonts-crosextra-carlito=20230309-2 \
       fonts-crosextra-caladea=20200211-2 \
    && rm -r /var/lib/apt/lists
COPY --from=codex /opt/codex /opt/codex
RUN ln -s /opt/codex/bin/codex /usr/local/bin/codex
WORKDIR /app

FROM libreoffice AS tool-only
RUN cd /usr/lib/python3.13 \
    && rm -r zipfile zipapp.py gzip.py bz2.py lzma.py lib-dynload/_bz2.*.so lib-dynload/_lzma.*.so \
    && find . -path '*/__pycache__/*' \( -name 'zipapp.*' -o -name 'gzip.*' -o -name 'bz2.*' \
       -o -name 'lzma.*' \) -delete

FROM libreoffice AS open
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
       unzip=6.0-29+deb13u1 \
       zip=3.0-15+deb13u1 \
    && rm -r /var/lib/apt/lists
