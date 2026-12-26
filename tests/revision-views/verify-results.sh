#!/usr/bin/env bash
# Check whole-document endpoints against saved Word files. Mixed decisions
# are covered separately by tests/verify.sh. Only aggregate counts leave here.
set -euo pipefail
pairs=${1:?supply pairs directory}
tool=${2:-dist/linux-x64/docx-diff}
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
printf 'case\tview\tpairChanges\titems\tmatching\tuncertain\n'
count=0
failed=0
for compare in "$pairs"/*/compare.docx; do
  [[ -f $compare ]] || continue
  dir=${compare%/*}
  for state in accepted rejected; do
    endpoint="$dir/$state.docx"
    [[ -f $endpoint ]] || continue
    view=final
    if [[ $state == rejected ]]; then view=original; fi
    rc=0
    "$tool" "$endpoint" "$compare" --after-view "$view" --json --stat > "$tmp/pair" || rc=$?
    if ((rc>1)); then exit "$rc"; fi
    pair=$(jq -er '.summary.total' "$tmp/pair")
    rc=0
    "$tool" verify "$compare" "$compare" "$endpoint" --base-view original --json > "$tmp/result" || rc=$?
    if ((rc>1)); then exit "$rc"; fi
    jq -e --argjson rc "$rc" '.summary.total==(.items|length) and (.needsReview==($rc==1))' "$tmp/result" >/dev/null
    read -r total matching uncertain < <(jq -r --arg status "$state" '[.summary.total,.summary[$status],.summary.uncertain]|@tsv' "$tmp/result")
    printf '%s\t%s\t%d\t%d\t%d\t%d\n' "${dir##*/}" "$view" "$pair" "$total" "$matching" "$uncertain"
    count=$((count+1))
    if ((pair==0 && total!=matching)); then failed=$((failed+1)); fi
  done
done
echo "Word endpoints: $count, inconsistent classifications at matching endpoints: $failed" >&2
if ((count==0)); then exit 2; fi
test "$failed" = 0
