#!/usr/bin/env bash
# Finds the commit to compare a pull request with, fetches it and exports it as PR_BASE.
# The checkout is the merge that CI tests, so its first parent is the base that the PR is merged into.
# The base commit in the event can be older, and would count other merged changes as part of the PR.
# PR_BASE stays empty when the base can't be confirmed or fetched; the caller then runs everything.
set -euo pipefail

read -r -a parents <<< "$(git cat-file commit HEAD | sed -n '/^$/q; s/^parent //p' | tr '\n' ' ')"
base=
# The first parent of anything but this PR's merge could hide part of the PR.
if [ "${#parents[@]}" -eq 2 ] && [ "${parents[1]}" = "${PR_HEAD:?}" ]; then
  auth=$(printf 'x-access-token:%s' "${GH_TOKEN:-}" | base64 | tr -d '\n')
  if GIT_CONFIG_COUNT=1 GIT_CONFIG_KEY_0=http.https://github.com/.extraheader \
    GIT_CONFIG_VALUE_0="AUTHORIZATION: basic $auth" \
    git fetch --no-tags --depth=1 origin "${parents[0]}"; then
    base=${parents[0]}
  fi
fi
[ -n "$base" ] || echo '::warning::The pull request base could not be determined; running every check.'
echo "PR_BASE=$base" >> "$GITHUB_ENV"
