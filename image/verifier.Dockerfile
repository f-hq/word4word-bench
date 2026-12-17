# The verifier's image of Word4Word Bench: F-Office's tool-only image, the image that each task
# names, with Python 3, which each task's tests/Dockerfile extends with its checks. The checks
# run foffice only to check the package of an output against the schemas.
# image/build-images.sh builds it.
ARG AGENT
FROM ${AGENT}
RUN apt-get update \
    && apt-get install -y --no-install-recommends python3=3.13.5-1 \
    && rm -r /var/lib/apt/lists
