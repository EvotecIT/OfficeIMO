#!/usr/bin/env bash
set -euo pipefail

project=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)
scratch=${OFFICEIMO_WPT_SCRATCH:-"$HOME/Developer/Scratch/officeimo-wpt"}
mkdir -p "$scratch"
scratch=$(cd "$scratch" && pwd)
lock="$scratch/.run-lock"
if ! mkdir "$lock" 2>/dev/null; then
    echo "A WPT run is already in progress under $scratch." >&2
    exit 1
fi
trap 'rmdir "$lock"' EXIT

wpt="$scratch/wpt"
repository=https://github.com/web-platform-tests/wpt.git
revision=d63987ce254c38880525061eb87949f3f56716a8
areas=(css/CSS2 css/css-page css/css-break css/css-tables css/css-text css/css-fonts css/css-backgrounds css/css-multicol css/selectors)
# Shared support directories the measured cases load. Every run uses exactly this set, so a reused checkout measures
# the same cases as a fresh one.
shared=(css/reference css/support css/filter-effects common fonts images tools docs)

if [[ ! -e "$wpt/.git" ]]; then
    git init "$wpt"
fi

if ! git -C "$wpt" rev-parse --verify --quiet HEAD >/dev/null; then
    origin=$(git -C "$wpt" config --local --get remote.origin.url || true)
    if [[ -z "$origin" ]]; then
        git -C "$wpt" remote add origin "$repository"
    elif [[ "$origin" != "$repository" ]]; then
        echo "Expected a WPT origin at $repository under $wpt." >&2
        exit 1
    fi

    git -C "$wpt" fetch --depth=1 --filter=blob:none origin "$revision"
    git -C "$wpt" sparse-checkout set --cone "${areas[@]}" "${shared[@]}"
    git -C "$wpt" checkout --detach "$revision"
fi

if [[ $(git -C "$wpt" rev-parse HEAD) != "$revision" || -n $(git -C "$wpt" status --porcelain --untracked-files=all) ]]; then
    echo "Expected a clean WPT checkout at $revision under $wpt." >&2
    exit 1
fi

git -C "$wpt" sparse-checkout set --cone "${areas[@]}" "${shared[@]}"
output=$(mktemp -d "$scratch/run.XXXXXXXX")
paths=()
for area in "${areas[@]}"; do
    paths+=("$wpt/$area")
done

# Use WPT's own manifest compiler at the checkout revision.
"$wpt/wpt" --venv "$scratch/venv" manifest --no-download --rebuild --no-parallel \
    --cache-root "$scratch/cache" -p "$output/MANIFEST.json" "${paths[@]}"

dotnet build "$project" -c Release -m:2 --artifacts-path "$scratch/artifacts"
echo "Writing results to $output"
dotnet "$scratch/artifacts/bin/OfficeIMO.Html.WptReftests/release/OfficeIMO.Html.WptReftests.dll" \
    "$wpt" "$output/MANIFEST.json" "$output" "$@"
