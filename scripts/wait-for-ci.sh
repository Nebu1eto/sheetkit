#!/usr/bin/env bash
# Waits until the CI workflow has succeeded for one commit on main.
#
# Usage: GH_TOKEN=... scripts/wait-for-ci.sh <commit-sha>
#
# Only runs for a push to main, or started by hand on main, count: a pull
# request run tests a merge commit, not the commit itself. Exits with 0 when
# one such run succeeded, and with 1 when all of them finished without success
# or when the time limit passes. The release tag is usually pushed together
# with the commit, so a missing run means "not started yet", not a failure.
#
# CI_WAIT_TIMEOUT and CI_WAIT_INTERVAL set the limit and the pause between
# lookups in seconds.
set -euo pipefail

sha="${1:?usage: wait-for-ci.sh <commit-sha>}"
timeout="${CI_WAIT_TIMEOUT:-7200}"
interval="${CI_WAIT_INTERVAL:-30}"
max_lookup_failures=5

lookup_failures=0
SECONDS=0

while true; do
  if runs=$(gh run list --workflow ci.yml --commit "$sha" --limit 100 \
    --json status,conclusion,event,headBranch,url); then
    lookup_failures=0
    runs=$(jq -c '[.[] | select(.headBranch == "main"
      and (.event == "push" or .event == "workflow_dispatch"))]' <<<"$runs")
    url=$(jq -r 'map(select(.conclusion == "success")) | .[0].url // empty' <<<"$runs")

    if [ -n "$url" ]; then
      echo "CI succeeded for $sha: $url"
      exit 0
    fi

    if jq -e 'length > 0 and all(.status == "completed")' <<<"$runs" >/dev/null; then
      echo "::error::CI did not succeed for $sha"
      jq -r '.[] | "\(.conclusion): \(.url)"' <<<"$runs"
      exit 1
    fi

    states=$(jq -r 'map(.status) | join(", ")' <<<"$runs")
    echo "Waiting for CI on $sha: ${states:-no run yet}"
  else
    lookup_failures=$((lookup_failures + 1))

    if [ "$lookup_failures" -ge "$max_lookup_failures" ]; then
      echo "::error::Could not list the CI runs for $sha"
      exit 1
    fi
  fi

  if [ "$((SECONDS + interval))" -gt "$timeout" ]; then
    echo "::error::CI did not finish for $sha within $timeout seconds"
    exit 1
  fi

  sleep "$interval"
done
