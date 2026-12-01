#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "$0")"
base=$PWD
export LC_ALL=C TZ=UTC
python3 "$base/producer_input.py"
mkdir -p "$base/fixtures"
x86=("$base/oracles/gnu/usr/bin/cpio")
s390x=("$base/oracles/qemu/usr/bin/qemu-s390x-static" -L "$base/oracles/s390x" "$base/oracles/s390x/usr/bin/cpio")
cd -- "$base/producer-input"
for endian in le be; do
    if [[ $endian == le ]]; then
        producer=("${x86[@]}")
    else
        producer=("${s390x[@]}")
    fi
    "${producer[@]}" --version | sed -n '1p'
    printf '%s\n' d d/ab empty even sym oddlink hard | "${producer[@]}" -o -H bin --reproducible --owner 0:0 > "$base/fixtures/gnu-bin-$endian.cpio"
    printf '%s\n' wide | "${producer[@]}" -o -H bin --reproducible --owner 0:0 > "$base/fixtures/gnu-bin-$endian-wide.cpio"
done
sha256sum "$base/fixtures"/gnu-bin-*.cpio
