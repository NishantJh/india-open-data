#!/usr/bin/env bash
# Check out or publish the `data` branch, which holds only the newest copy of each dataset.
#
#   scripts/data_branch.sh checkout DIR          clone the data branch into DIR (an empty folder if none yet)
#   scripts/data_branch.sh publish DIR MESSAGE   replace the data branch with DIR's files as one commit
#
# The branch is rebuilt as a single commit on every publish, so the repository does not grow with
# each day's copies of RBI's list pages. Every document version stays inside the dataset itself.
# Publishing refuses when DIR holds far fewer files than it did at checkout, so a broken clone can
# never wipe the published data.
set -euo pipefail
cmd="$1"; dir="$2"
remote="${DATA_REMOTE:-https://x-access-token:${GITHUB_TOKEN}@github.com/${GITHUB_REPOSITORY}.git}"
count_file="${RUNNER_TEMP:-/tmp}/data-branch-files"

count() { find "$1" -type f -not -path "*/.git/*" | wc -l; }

case "$cmd" in
  checkout)
    if git ls-remote --exit-code --heads "$remote" data >/dev/null 2>&1; then
      git clone --quiet --depth 1 --branch data "$remote" "$dir"
    else
      echo "No data branch yet: starting an empty one."
      mkdir -p "$dir"
      git -C "$dir" init --quiet -b data
      git -C "$dir" remote add origin "$remote"
    fi
    count "$dir" > "$count_file"
    echo "Files at checkout: $(cat "$count_file")"
    ;;
  publish)
    message="$3"
    before="$(cat "$count_file")"
    after="$(count "$dir")"
    echo "Files at checkout: $before, now: $after"
    if [ "$after" -lt $((before * 9 / 10)) ]; then
      echo "::error::The data folder lost more than a tenth of its files; not publishing."
      exit 1
    fi
    cd "$dir"
    git config user.name "github-actions[bot]"
    git config user.email "41898282+github-actions[bot]@users.noreply.github.com"
    git checkout --quiet --orphan publish
    git add -A
    git commit --quiet -m "$message"
    git push --quiet --force origin publish:data
    echo "Published $(git rev-parse --short HEAD) to the data branch."
    ;;
  *)
    echo "usage: $0 checkout DIR | publish DIR MESSAGE" >&2
    exit 2
    ;;
esac
