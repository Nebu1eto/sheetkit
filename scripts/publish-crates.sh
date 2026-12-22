#!/usr/bin/env bash
# Runs "cargo publish" for every publishable workspace crate whose version is
# not on crates.io yet.
#
# Usage: scripts/publish-crates.sh <cargo-publish-option>...
#
# The release workflow passes --dry-run to verify the crates and --no-verify
# to upload them. Skipping published crates lets a rerun upload the rest, and
# the patch keeps a skipped sheetkit-zip resolving to vendor/zip. Exits with a
# non-zero status when a lookup or cargo fails.
set -euo pipefail

if [ $# -eq 0 ]; then
  echo "usage: publish-crates.sh <cargo-publish-option>..." >&2
  exit 1
fi

crates=$(cargo metadata --no-deps --format-version 1 \
  | jq -r '.packages[] | select(.publish != []) | "\(.name) \(.version)"')

packages=()
while read -r name version; do
  status=$(curl -s -o /dev/null -w '%{http_code}' \
    -A 'sheetkit-release (https://github.com/Nebu1eto/sheetkit)' \
    "https://crates.io/api/v1/crates/$name/$version") || status=none
  case "$status" in
    200) echo "$name $version already exists; skipping" ;;
    404) packages+=(--package "$name") ;;
    *)
      echo "::error::crates.io lookup for $name returned HTTP $status"
      exit 1
      ;;
  esac
done <<<"$crates"

if [ ${#packages[@]} -eq 0 ]; then
  echo "All workspace crates are already published"
else
  cargo publish "${packages[@]}" "$@" --allow-dirty \
    --config 'patch.crates-io.sheetkit-zip.path="vendor/zip"'
fi
