#!/bin/sh
# Builds the binaries for Linux in a container: sh native/build-linux.sh
# The GNU ones work from glibc 2.17 on (2012). The program for lib/isolated needs no library of the system, so
# it is the same for both kinds.
set -e
cd "$(dirname "$0")"
docker run --rm --cpus="${CPUS:-4}" --cpu-shares=128 --memory=6g \
  -v "$PWD:/io" -v oxcel-cargo:/usr/local/cargo/registry -w /io \
  -e CARGO_PROFILE_RELEASE_STRIP=symbols -e CARGO_TARGET_DIR=/io/target/linux -e OWNER="$(id -u):$(id -g)" \
  ghcr.io/rust-cross/cargo-zigbuild:latest sh -ec '
    build() { # target, name, version of glibc
      rustup target add "$1" 2>/dev/null
      cargo zigbuild --release --lib --target "$1$3"
      cp "target/linux/$1/release/liboxcel.so" "oxcel.$2.node"
      chown "$OWNER" "oxcel.$2.node"
    }
    program() { # target, processor
      rustup target add "$1" 2>/dev/null
      cargo zigbuild --release --bin oxcel-rows --target "$1"
      for libc in gnu musl; do
        cp "target/linux/$1/release/oxcel-rows" "oxcel-rows.linux-$2-$libc"
        chown "$OWNER" "oxcel-rows.linux-$2-$libc"
      done
    }
    # parts of libdeflate that this library does not use, and that the compiler of zig cannot do
    export CFLAGS="-DLIBDEFLATE_ASSEMBLER_DOES_NOT_SUPPORT_AVX512VNNI -DLIBDEFLATE_ASSEMBLER_DOES_NOT_SUPPORT_VPCLMULQDQ"
    # as in .cargo/config.toml
    ALIGN="-C llvm-args=-align-all-functions=6"
    export RUSTFLAGS="$ALIGN"
    build x86_64-unknown-linux-gnu linux-x64-gnu .2.17
    build aarch64-unknown-linux-gnu linux-arm64-gnu .2.17
    program x86_64-unknown-linux-musl x64
    program aarch64-unknown-linux-musl arm64
    # a library that Node loads cannot have its own copy of musl
    export RUSTFLAGS="$ALIGN -C target-feature=-crt-static"
    build x86_64-unknown-linux-musl linux-x64-musl
    build aarch64-unknown-linux-musl linux-arm64-musl
    chown -R "$OWNER" target/linux
  '
ls -l oxcel.linux-*.node oxcel-rows.linux-*
