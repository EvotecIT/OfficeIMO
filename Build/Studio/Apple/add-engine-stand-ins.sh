#!/bin/bash
# Lets the apps compile against an engine that was built before the named functions were added to the native header.
# Every slice gets the header of this checkout and a stand-in for each function that stops the app when it is called.
# For compile checks only: never run or ship an app that was linked with the result.
#
# Usage: add-engine-stand-ins.sh <OfficeIMOStudioEngine.xcframework> <function>...
set -euo pipefail
framework=$1
shift
[ $# -gt 0 ] || { echo "Name at least one function." >&2; exit 1; }
root=$(cd "$(dirname "$0")/../../.." && pwd)
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT

for name in "$@"; do
  [[ $name =~ ^officeimo_[a-z0-9_]+$ ]] || { echo "Not an engine function: $name" >&2; exit 1; }
  # A stand-in must not hide a function that the header declares and the engine never implements.
  grep -rqF --include='*.cs' "EntryPoint = \"$name\"" "$root/Sources/OfficeIMO.Studio.Native" \
    || { echo "The engine sources don't export $name." >&2; exit 1; }
  echo "void $name(void) { __builtin_trap(); }"
done > "$work/stand-ins.c"

slices=0
for library in "$framework"/*/libOfficeIMOStudioEngine.a; do
  slice=$(dirname "$library")
  case "$(basename "$slice")" in
    macos-*) sdk=macosx target=-mmacosx-version-min=26.0 ;;
    ios-*-simulator) sdk=iphonesimulator target=-mios-simulator-version-min=26.0 ;;
    ios-*) sdk=iphoneos target=-miphoneos-version-min=26.0 ;;
    *) echo "Unknown engine slice: $slice" >&2; exit 1 ;;
  esac
  architectures=()
  for architecture in $(lipo -archs "$library"); do architectures+=(-arch "$architecture"); done
  xcrun --sdk "$sdk" clang -c "${architectures[@]}" "$target" "$work/stand-ins.c" -o "$work/stand-ins.o"
  xcrun libtool -static -no_warning_for_no_symbols -o "$work/engine.a" "$library" "$work/stand-ins.o"
  mv "$work/engine.a" "$library"
  cp "$root/Sources/OfficeIMO.Studio.Native/include/officeimo_studio.h" "$slice/Headers/OfficeIMOStudioEngine/"
  slices=$((slices + 1))
done
[ "$slices" -gt 0 ] || { echo "No engine slices in $framework." >&2; exit 1; }
echo "Added stand-ins to $slices engine slices: $*"
