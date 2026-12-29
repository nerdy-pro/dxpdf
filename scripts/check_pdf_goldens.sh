#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."
docker build --platform linux/arm64 --tag dxpdf-pdf-goldens - < scripts/pdf-goldens.Dockerfile
# Hold the shared cache lock through rendering so a different checkout cannot
# replace the CLI after this checkout has built it.
docker run --rm --platform linux/arm64 \
    --user "$(id -u):$(id -g)" --env XDG_CACHE_HOME=/tmp/dxpdf-golden-cache \
    --mount "type=bind,source=$PWD,target=/workspace" \
    --mount type=volume,source=dxpdf-pdf-goldens-arm64,target=/golden-cache \
    --workdir /workspace dxpdf-pdf-goldens \
    flock /golden-cache/check.lock bash -c 'cargo build --locked --release --bin dxpdf &&
        python3 scripts/check_pdf_goldens.py --dxpdf "$CARGO_TARGET_DIR/release/dxpdf" "$@"' \
    check_pdf_goldens "$@"
