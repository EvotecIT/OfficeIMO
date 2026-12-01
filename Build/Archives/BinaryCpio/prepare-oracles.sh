#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "$0")"
base=$PWD
mkdir -p oracles
cd oracles

fetch() (
    url=$1
    digest=$2
    file=${url##*/}
    if [[ -f $file ]] && printf '%s  %s\n' "$digest" "$file" | sha256sum --check --status; then
        printf '%s: OK\n' "$file"
        return
    fi

    partial=$(mktemp "./$file.part.XXXXXXXX") || exit
    trap 'rm -f -- "$partial"' EXIT
    curl --fail --silent --show-error --location --output "$partial" "$url" || exit
    printf '%s  %s\n' "$digest" "$partial" | sha256sum --check || exit
    mv -fT -- "$partial" "$file"
)

ubuntu=https://archive.ubuntu.com/ubuntu/pool
main=https://deb.debian.org/debian/pool/main
native_cpio=cpio_2.15+dfsg-1ubuntu2.1_amd64.deb
be_cpio=cpio_2.15+dfsg-2_s390x.deb
be_libc=libc6_2.41-12+deb13u5_s390x.deb
qemu=qemu-user-static_8.2.2+ds-0ubuntu1.18_amd64.deb
bsd_tools=libarchive-tools_3.7.2-2ubuntu0.9_amd64.deb
fetch "$ubuntu/main/c/cpio/$native_cpio" fbac731755302d218d785b4c391530e7773527f553e24946f9580636a47641b2
fetch "$main/c/cpio/$be_cpio" aab074ea2e36441ab86f6f36347135dd579194f0df31df8bc03b5fc747a91316
fetch "$main/g/glibc/$be_libc" 5ce86e304957620bf36516132c020f5eb9c4d4a3174466d377b7726e67dd3570
fetch "$ubuntu/universe/q/qemu/$qemu" 5bb397f66063efa349f6fd5cb3b68cd96f29edd0994e4ba5115cf0859a716bf0
fetch "$ubuntu/universe/liba/libarchive/$bsd_tools" fdf82db06032e81bda08a6723dbfeea4fe3cb05a6efb3ac1469c1aa9264fbd15

dpkg-deb -x "$native_cpio" gnu
dpkg-deb -x "$be_cpio" s390x
dpkg-deb -x "$be_libc" s390x
test -e s390x/lib || ln -s usr/lib s390x/lib
mkdir -p qemu
dpkg-deb --fsys-tarfile "$qemu" | tar -xf - -C qemu ./usr/bin/qemu-s390x-static
dpkg-deb -x "$bsd_tools" bsd

gnu/usr/bin/cpio --version | sed -n '1p'
qemu/usr/bin/qemu-s390x-static --version | sed -n '1p'
qemu/usr/bin/qemu-s390x-static -L "$base/oracles/s390x" "$base/oracles/s390x/usr/bin/cpio" --version | sed -n '1p'
bsd/usr/bin/bsdtar --version
