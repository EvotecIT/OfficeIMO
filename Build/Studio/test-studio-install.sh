#!/usr/bin/env bash
# Installs, starts, upgrades and removes the Studio Debian package on a disposable computer.
# Usage: test-studio-install.sh <version> <package> [previous package]. Needs root through sudo, xvfb and xdotool.
set -euo pipefail

version=$1
package=$(realpath "$2")
previous=${3:+$(realpath "$3")}
data="$HOME/.local/share/OfficeIMO/Studio"

fail() { echo "::error::$1"; exit 1; }

install() { sudo DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends "$1" >/dev/null; }

assert_installed() {
  [ "$(dpkg-query -W -f='${Version} ${Status}' officeimo-studio)" = "$version install ok installed" ] || fail "Studio $version is not installed"
  desktop=$(dpkg -L officeimo-studio | grep '/applications/.*\.desktop$')
  desktop-file-validate "$desktop"
  dpkg --verify officeimo-studio
  echo "Studio $version is installed."
}

test_start() {
  # Studio exits with an error when a library or font it needs is missing, so a visible window is the check.
  xvfb-run -a -s '-screen 0 1440x900x24' bash -c '
    officeimo-studio & app=$!
    for _ in $(seq 90); do
      sleep 1
      kill -0 "$app" 2>/dev/null || { echo "::error::Studio closed by itself"; exit 1; }
      window=$(xdotool search --onlyvisible --pid "$app" 2>/dev/null | head -n 1 || true)
      if [ -n "$window" ]; then sleep 5; kill -0 "$app" || exit 1; title=$(xdotool getwindowname "$window" || true); echo "Studio started and shows \"$title\"."; kill "$app"; wait "$app" || true; exit 0; fi
    done
    echo "::error::Studio showed no window within 90 seconds"; kill "$app"; exit 1'
}

remove() {
  sudo apt-get remove -y officeimo-studio >/dev/null
  ! command -v officeimo-studio || fail 'The officeimo-studio command is still there'
  [ ! -e /opt/officeimo-studio ] || fail 'Removing Studio left files in /opt'
}

if [ -n "$previous" ]; then
  install "$previous"
  test_start
  mkdir -p "$data" && echo kept > "$data/install-check.txt"
  install "$package"
  assert_installed
  test_start
  remove
  [ -f "$data/install-check.txt" ] || fail 'Upgrading or removing Studio deleted the user settings'
fi
install "$package"
assert_installed
test_start
remove
echo "Studio $version passed the installation checks."
