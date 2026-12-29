FROM rust:1.95-bookworm@sha256:8e45ae5b178fa788bbbd818b42a1f93a6e2c03e7144badd5e0a37087537177e1

# Pin the Debian packages that supply the compiler, fonts and pixel decoder.
RUN rm /etc/apt/sources.list.d/debian.sources \
    && printf '%s\n' \
        'deb [check-valid-until=no] https://snapshot.debian.org/archive/debian/20260521T000000Z/ bookworm main' \
        'deb [check-valid-until=no] https://snapshot.debian.org/archive/debian-security/20260521T000000Z/ bookworm-security main' \
        > /etc/apt/sources.list \
    && apt-get -o Acquire::Retries=3 update \
    && apt-get install -y --no-install-recommends \
        clang-19 libclang-19-dev ninja-build pkg-config libfontconfig1-dev libfreetype-dev \
        fonts-dejavu-core fonts-liberation poppler-utils python3-pil \
    && rm -rf /var/lib/apt/lists/* \
    && install -d -m 1777 /golden-cache

# rust-toolchain.toml requests these even for a build.
RUN rustup component add --toolchain 1.95.0 clippy rustfmt

ENV CC=clang-19 CXX=clang++-19 \
    CARGO_HOME=/golden-cache/cargo CARGO_TARGET_DIR=/golden-cache/target \
    LC_ALL=C.UTF-8 TZ=UTC
