#!/bin/sh
# Regenerate independent ar, Debian package and ASCII cpio fixtures.
# Set BSD_TAR or GNU_CPIO to the pinned tool path when it is outside PATH.
set -eu
export LC_ALL=C
export SOURCE_DATE_EPOCH=1700000000
bsd_tar=${BSD_TAR:-bsdtar}
gnu_cpio=${GNU_CPIO:-cpio}
out=${1:?provide the output directory}
mkdir -p "$out"
out=$(cd "$out" && pwd)
work=$(mktemp -d)
trap 'rm -r -- "$work"' EXIT
cd "$work"

ar --version | sed -n '1p'
"$bsd_tar" --version | sed -n '1p'
"$gnu_cpio" --version | sed -n '1p'
dpkg-deb --version | sed -n '1p'
cc --version | sed -n '1p'

printf 'short ar member\n' > short.txt
printf 'long GNU member\n' > gnu-very-long-payload-name.txt
printf 'long BSD member\n' > 'bsd name with spaces.txt'
printf 'int archive_fixture_value(void) { return 7; }\n' | cc -frandom-seed=officeimo -x c -c -o symbol.o -
ar rcsD gnu.a short.txt gnu-very-long-payload-name.txt symbol.o
mv gnu.a "$out/gnu.a"
ar rcDT thin.a short.txt
mv thin.a "$out/thin.a"
touch -d "@$SOURCE_DATE_EPOCH" short.txt 'bsd name with spaces.txt'
"$bsd_tar" --format=arbsd -cf "$out/bsd.a" short.txt 'bsd name with spaces.txt'

mkdir -p debian/DEBIAN debian/usr/share/officeimo
cat > debian/DEBIAN/control <<'CONTROL'
Package: officeimo-archive-fixture
Version: 1.0
Architecture: all
Maintainer: OfficeIMO
Description: Independent archive fixture
CONTROL
printf 'Debian control and data members stay inert.\n' > debian/usr/share/officeimo/fixture.txt
dpkg-deb --root-owner-group -Zgzip --build debian "$out/debian.deb"

mkdir -p cpio/notes
printf 'independent cpio payload\n' > cpio/notes/message.txt
ln cpio/notes/message.txt cpio/other-name.txt
ln -s message.txt cpio/notes/passive-link
find cpio -exec touch -h -d "@$SOURCE_DATE_EPOCH" {} +
cd cpio
for format in newc crc odc; do
    printf '%s\n' . ./notes ./notes/message.txt ./other-name.txt ./notes/passive-link \
        | "$gnu_cpio" -o -H "$format" --reproducible --owner=0:0 --quiet > "$out/$format.cpio"
done
cd "$out"
sha256sum bsd.a gnu.a thin.a debian.deb newc.cpio crc.cpio odc.cpio
