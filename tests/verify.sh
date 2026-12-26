#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."
tool=${1:-dist/linux-x64/docx-diff}
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
unzip -qo examples/before.docx -d "$tmp"
w=http://schemas.openxmlformats.org/wordprocessingml/2006/main
m=http://schemas.openxmlformats.org/officeDocument/2006/math
doc(){
  printf '<w:document xmlns:w="%s" xmlns:m="%s"><w:body>%s</w:body></w:document>' "$w" "$m" "$2" > "$tmp/word/document.xml"
  cp examples/before.docx "$tmp/$1.docx"
  (cd "$tmp"; zip -q "$1.docx" word/document.xml word/styles.xml)
}
run(){ printf '<w:r><w:rPr>%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' "${2:-}" "$1"; }
p(){ printf '<w:p>%s</w:p>' "$(run "$@")"; }
verify(){
  local b=$1 c=$2 d=$3 expected=$4 predicate=$5 rc=0
  shift 5
  echo "$b → $c → $d $*"
  "$tool" verify "$tmp/$b.docx" "$tmp/$c.docx" "$tmp/$d.docx" --json --out "$tmp/out" "$@" > "$tmp/check" || rc=$?
  test "$rc" -le 1
  cmp "$tmp/check" "$tmp/out/verify.json"
  if [[ $rc != "$expected" ]] || ! jq -e "$predicate" "$tmp/check" >/dev/null; then
    jq '{summary,warnings,items}' "$tmp/check" >&2
    exit 1
  fi
}
phrase(){
  doc "$1" "<w:p>$(run "$2" "$3")$(run " at $4 K$5")</w:p>"
}
phrase base calculated '<w:i/>' 298 .
phrase proposal evaluated '' 300 .
phrase words evaluated '<w:i/>' 298 .
phrase format calculated '' 298 .
phrase alternate measured '' 301 '. Extra'
sha256sum "$tmp/"*.docx > "$tmp/hash"
verify base base base 0 '.summary.total==0 and (.needsReview|not)'
verify base proposal proposal 0 '.summary.total==2 and .summary.accepted==2 and (.needsReview|not)'
verify base proposal base 1 '.summary.total==2 and .summary.rejected==2'
verify base proposal words 1 '.summary.partial==1 and .summary.rejected==1 and
  any(.items[]; .category=="text" and .parts[0].status=="accepted" and .parts[1].status=="rejected" and
    .parts[1].base.value=="298" and .parts[1].result.value=="298") and
  any(.items[]; .category=="format" and .parts[0].property=="斜体" and .parts[0].result.value=="开启")'
grep -q '部分采纳' "$tmp/out/index.html"
grep -q '<mark>298</mark>' "$tmp/out/index.html"
verify base proposal format 1 '.summary.accepted==1 and .summary.rejected==1 and any(.items[];.category=="format" and .status=="accepted")'
verify base proposal alternate 1 '.summary.rewritten==1 and .summary.extra==1 and .summary.accepted==1'
sha256sum -c "$tmp/hash"
doc insert "$(p 'A X B C')"
doc abc "$(p 'A B C')"
doc remove "$(p 'A C')"
verify abc insert remove 1 '.summary.rejected==1 and .summary.extra==1'
doc part "$(p 'A X Y B C')"
verify abc part insert 1 '.summary.partial==1'
doc repeated "$(p 'Identical')$(p 'Identical')"
doc first "$(p 'New')$(p 'Identical')"
doc second "$(p 'Identical')$(p 'New')"
verify repeated first second 1 '.summary.uncertain>0 and .summary.accepted==0'
doc moved "$(p 'Intro')$(p 'A X B C')"
verify abc insert moved 1 '.summary.accepted==1 and .summary.extra==1'
doc pending '<w:p><w:r><w:t>A </w:t></w:r><w:ins w:id="1" w:author="Test"><w:r><w:t>X </w:t></w:r></w:ins><w:r><w:t>B C</w:t></w:r></w:p>'
verify abc insert pending 1 '.result.revisionMarkCount>0 and .summary.uncertain==1 and (.pending|length)>0'
verify abc insert pending 1 '.result.view=="original" and .summary.uncertain==1' --result-view original
doc html "$(p '&lt;script&gt;alert(42)&lt;/script&gt;')"
verify abc html html 0 '.summary.accepted==1'
if grep -q '<script>alert(42)' "$tmp/out/index.html"; then exit 1; fi
grep -q '&lt;script&gt;' "$tmp/out/index.html"
table(){
  local rows="<w:tr>" name=$1 label=$2 extra=$3
  for cell in Name "$label" $extra; do rows+="<w:tc>$(p "$cell")</w:tc>"; done
  rows+='</w:tr>'
  for i in 1 2 3; do
    rows+="<w:tr><w:tc>$(p "sys$i")</w:tc><w:tc>$(p "$i")</w:tc>"
    if [[ -n $extra ]]; then rows+="<w:tc>$(p "val$i")</w:tc>"; fi
    rows+='</w:tr>'
  done
  doc "$name" "<w:tbl>$rows</w:tbl>"
}
table old Old ''
table both New Add
table renamed New ''
table expanded Old Add
verify old both renamed 1 '.summary.accepted==1 and .summary.rejected==1 and any(.items[]; .status=="rejected" and .parts[0].property=="新增整列")'
verify old both expanded 1 '.summary.accepted==1 and .summary.rejected==1 and any(.items[]; .status=="accepted" and .parts[0].property=="新增整列")'
verify old both both 0 '.summary.accepted==2'
verify old both old 1 '.summary.rejected==2'
rc=0
"$tool" verify "$tmp/old.docx" "$tmp/both.docx" "$tmp/both.docx" --view markup 2>/dev/null || rc=$?
test "$rc" = 2
# Triple comparison must preserve both edits even when they touch identical literals.
doc two "$(p 'left 298 K, right 298 K')"
doc one "$(p 'left 300 K, right 298 K')"
doc other "$(p 'left 298 K, right 300 K')"
verify two one other 1 '.summary.rejected==1 and .summary.extra==1 and .summary.accepted==0'
doc dup "$(p 'cat cat')"
doc once "$(p 'cat')"
doc third "$(p 'cat dog')"
verify dup once third 1 '.summary.uncertain>0 and .summary.accepted==0'
doc asian "$(p '样品加热至20度。')"
doc warmer "$(p '样品冷却至30度。')"
doc cold "$(p '样品冷却至20度。')"
verify asian warmer cold 1 '.summary.partial==1 and any(.items[].parts[]; .result.value=="冷却" and .status=="accepted")'
doc combined "$(p 'AlphaBeta')"
doc split "$(p 'Alpha')$(p 'Beta')"
doc changed "$(p 'AlphaGamma')"
verify combined split changed 1 '.summary.uncertain>0'
doc clone "$(p 'A X B C')"
verify abc insert clone 0 '.summary.accepted==1'
rc=0
"$tool" verify "$tmp/base.docx" "$tmp/proposal.docx" "$tmp/words.docx" --json --stat > "$tmp/stat" || rc=$?
test "$rc" = 1
jq -e '.summary.partial==1 and .items==null and .needsReview' "$tmp/stat"
doc observed "$(p 'Small differences were observed.')"
doc smaller "$(p 'The differences were small.')"
doc appended "$(p 'The differences were small. The samples were stored at 4 °C.')"
verify observed smaller appended 1 '.summary.accepted==1 and .summary.extra==1 and any(.items[]; .status=="extra" and .parts[0].result.value=="The samples were stored at 4 °C.")'
echo "Three-draft verification passed"
