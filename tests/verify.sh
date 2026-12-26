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
verify base proposal proposal 1 '.summary.total==2 and .summary.accepted==2 and .summary.withRisks==2 and .needsReview'
verify base proposal base 1 '.summary.total==2 and .summary.rejected==2'
verify base proposal words 1 '.summary.partial==1 and .summary.rejected==1 and
  any(.items[]; .category=="text" and .parts[0].status=="accepted" and .parts[1].status=="rejected" and
    .parts[1].base.value=="298" and .parts[1].result.value=="298") and
  any(.items[]; .category=="format" and .parts[0].property=="斜体" and .parts[0].result.value=="开启")'
grep -q '部分采纳' "$tmp/out/index.html"
grep -q '<mark>298</mark>' "$tmp/out/index.html"
verify base proposal format 1 '.summary.accepted==1 and .summary.rejected==1 and any(.items[];.category=="format" and .status=="accepted")'
verify base words words 0 '.summary.total==1 and .items[0].category=="text" and .items[0].status=="accepted"'
verify base words format 1 'any(.items[]; .category=="format" and .status=="extra" and any(.risks[]; .code=="italic"))'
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
verify abc html html 1 '.summary.accepted==1'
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
verify old both both 1 '.summary.accepted==2'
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

# Effective formatting. A run-level false overrides italic inherited
# through the paragraph style, even when the plain run signature is unchanged.
cat > "$tmp/word/styles.xml" <<XML
<w:styles xmlns:w="$w">
  <w:style w:type="paragraph" w:styleId="Root"><w:rPr><w:i/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Body"><w:basedOn w:val="Root"/></w:style>
  <w:style w:type="character" w:styleId="Flip"><w:rPr><w:i/></w:rPr></w:style>
</w:styles>
XML
styled(){
  doc "$1" "<w:p><w:pPr><w:pStyle w:val=\"Body\"/></w:pPr>$(run "variable ")$(run "$2" "$3")</w:p>"
}
styled rom x '<w:i w:val="0"/>'
styled ital x ''
styled flip x '<w:rStyle w:val="Flip"/>'
styled next y ''
verify rom rom ital 1 'any(.items[];.status=="extra" and .parts[0].base.value=="关闭" and
 .parts[0].result.value=="开启" and .parts[0].result.source=="样式 Root" and any(.risks[]; .code=="italic"))'
verify rom rom flip 1 '.summary.withRisks==0 and any(.items[].parts[]; .property=="斜体来源")'
verify rom next next 1 'any(.items[]; .status=="accepted" and any(.risks[]; .code=="italic"))'
doc plain "$(p 'plain words')"
doc fontsize "$(p 'plain words' '<w:sz w:val="32"/>')"
verify plain fontsize fontsize 0 '.summary.accepted==1 and .summary.withRisks==0'
doc water "<w:p>$(run H)$(run 2 '<w:vertAlign w:val="subscript"/>')$(run O)</w:p>"
doc flat "$(p 'H2O')"
verify water water flat 1 'any(.items[].risks[];.code=="vertical")'
# Suggestions may add formatted text that has no corresponding run in B.
doc noinsert "$(p 'We recorded values.')"
doc insertsub "<w:p>$(run 'We recorded H')$(run 2 '<w:vertAlign w:val="subscript"/>')$(run 'O values.')</w:p>"
doc insertsimple "$(p 'We recorded H2O values.')"
verify noinsert insertsub insertsimple 1 'any(.items[]; .category=="text" and .status=="accepted") and
  any(.items[]; .category=="format" and .status=="rejected" and any(.risks[]; .code=="vertical")
    and any(.parts[]; .base==null and .suggestion.value=="下标" and .result.value=="基线" and .result.length==1))'
grep -q '<mark><sub>2</sub></mark>' "$tmp/out/index.html"
verify noinsert insertsub noinsert 1 '.summary.withRisks==0 and all(.items[]; .status=="rejected")'
verify noinsert insertsub insertsub 1 'all(.items[]; .status=="accepted") and any(.items[].risks[]; .code=="vertical")'
doc twoformats "<w:p>$(run 'We ' )$(run recorded '<w:i/>')$(run ' H')$(run 2 '<w:vertAlign w:val="subscript"/>')$(run 'O values.')</w:p>"
doc oneformat "<w:p>$(run 'We ' )$(run recorded '<w:i/>')$(run ' H2O values.')</w:p>"
verify noinsert twoformats oneformat 1 'any(.items[]; .category=="format" and .status=="partial" and
    any(.parts[];.property=="斜体" and .status=="accepted") and any(.parts[];.property=="上下标" and .status=="rejected"))'
doc insertmany "<w:p>$(run 'We recorded ')$(run fresh '<w:i/>')$(run ' H')$(run 2 '<w:vertAlign w:val="subscript"/>')$(run 'O values.')</w:p>"
verify noinsert insertmany insertsimple 1 'any(.items[].risks[];.code=="vertical") and all(.items[].risks[]; .code!="italic")'
doc insertitalic "<w:p>$(run 'We recorded ')$(run fresh '<w:i/>')$(run ' values.')</w:p>"
doc insertplain "$(p 'We recorded fresh values.')"
verify insertitalic noinsert insertplain 1 'any(.items[]; .category=="format" and .status=="extra" and
    any(.parts[]; .suggestion==null and .base.value=="开启" and .result.value=="关闭") and any(.risks[]; .code=="italic"))'
verify noinsert insertitalic insertplain 1 'any(.items[]; .status=="rejected" and any(.risks[]; .code=="italic"))'
doc noindex "$(p 'We recorded HO values.')"
verify noindex insertsub insertsimple 1 'any(.items[]; .status=="rejected" and any(.risks[]; .code=="vertical"))'
doc twowater "<w:p>$(run 'We recorded H')$(run 2 '<w:vertAlign w:val="subscript"/>')$(run 'O and H')$(run 2 '<w:vertAlign w:val="subscript"/>')$(run 'O values.')</w:p>"
doc lastwater "<w:p>$(run 'We recorded H2O and H')$(run 2 '<w:vertAlign w:val="subscript"/>')$(run 'O values.')</w:p>"
verify noinsert twowater lastwater 1 'any(.items[]; .category=="format" and .status=="partial" and
   (.parts|length)==2 and .parts[0].status=="rejected" and .parts[1].status=="accepted" and .parts[0].result.start<.parts[1].result.start)'
doc number "$(p 'y = 1.5×10⁻³ K')"
doc exponent "$(p 'y = 1.5×10³ K')"
doc unit "$(p 'y = 1.5×10⁻³ Pa')"
verify number number exponent 1 'any(.items[].risks[];.code=="number")'
verify number number unit 1 'any(.items[].risks[];.code=="number")'
doc field '<w:p><w:fldSimple w:instr=" REF target "><w:r><w:t>Fig. 1</w:t></w:r></w:fldSimple></w:p>'
doc static "$(p 'Fig. 1')"
verify field field static 1 'any(.items[].risks[];.code=="reference" and (.message|contains("静态文字")))'
formula='<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>'
doc math "<w:p>$formula</w:p>"
doc literal "$(p x)"
doc double "<w:p>$formula$formula</w:p>"
verify math math literal 1 'any(.items[].risks[];.code=="formulaLoss")'
verify math math double 1 'any(.items[].risks[];.code=="formulaGain")'
doc start "<w:p>$(run first)$formula</w:p>$(p second)"
doc end "$(p first)<w:p>$(run second)$formula</w:p>"
verify start start end 1 'any(.items[].risks[];.code=="formulaLocation") and all(.items[].risks[]; .code!="formulaLoss" and .code!="formulaGain")'
for name in span single; do
  span=''
  if [[ $name == span ]]; then span='<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>'; fi
  doc "$name" "<w:tbl><w:tr><w:tc>$span$(p A)</w:tc></w:tr></w:tbl>"
done
verify span span single 1 'any(.items[].risks[];.code=="tableSpan")'
echo 'Three-draft verification passed'

# Two-draft risk review uses the usual pair JSON and never hides an explicit
# off override on a run that would otherwise inherit a toggle.
pair(){
  local rc=0
  "$tool" "$tmp/$1.docx" "$tmp/$2.docx" --risks --json --out "$tmp/pair" > "$tmp/check" || rc=$?
  test "$rc" = "$3"
  jq -e "$4" "$tmp/check" >/dev/null
}
pair base proposal 1 'any(.changes[].risks[];.code=="number") and any(.changes[].risks[];.code=="italic")'
jq -e 'any(.changes[]; .category=="content" and ([.reviewSpans[].before.start]==[0,14]) and
    ([.reviewSpans[].after.start]==[0,13])) and
    any(.changes[].reviewSpans[]?; .property=="斜体" and .before.value=="开启" and .after.value=="关闭")' "$tmp/check"
grep -q '局部文字' "$tmp/pair/index.html"
pair plain fontsize 0 '.summary.total==0'
pair flat water 1 'any(.changes[].risks[];.code=="vertical")'
pair field static 1 'any(.changes[].risks[];.code=="reference")'
pair math literal 1 'any(.changes[].risks[];.code=="formulaLoss")'
pair span single 1 'any(.changes[].risks[];.code=="tableSpan")'
pair old both 1 'any(.changes[].risks[];.code=="tableStructure")'
pair rom ital 1 'any(.changes[].styleChanges[];.source=="生效字符格式" and .property=="斜体 [9,10)")'
# Word 16.0 RejectAll for the Title fixture. A simultaneous paragraph
# style change flips the tracked word only. With no style change the old
# run inherits bold unless it explicitly disables it.
cat > "$tmp/word/styles.xml" <<XML
<w:styles xmlns:w="$w"><w:style w:type="paragraph" w:styleId="Title"><w:rPr><w:b/></w:rPr></w:style></w:styles>
XML
prefix='<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr>'
doc inherit "$prefix$(run 'Sample ')$(run 'X')</w:p>"
doc off "$prefix$(run 'Sample ' '<w:b w:val="0"/>')$(run 'X')</w:p>"
for name in empty explicit enabled; do
  prior=''
  if [[ $name == explicit ]]; then prior='<w:b w:val="0"/>'; fi
  if [[ $name == enabled ]]; then prior='<w:b/>'; fi
  word="<w:r><w:rPr><w:i/><w:rPrChange w:id=\"2\" w:author=\"A\"><w:rPr>$prior</w:rPr></w:rPrChange></w:rPr><w:t xml:space=\"preserve\">Sample </w:t></w:r>$(run X)</w:p>"
  doc "$name" "<w:p><w:pPr><w:pPrChange w:id=\"1\" w:author=\"A\"><w:pPr><w:pStyle w:val=\"Title\"/></w:pPr></w:pPrChange></w:pPr>$word"
  doc "same-$name" "$prefix$word"
done
"$tool" "$tmp/off.docx" "$tmp/empty.docx" --after-view original --stat
"$tool" "$tmp/inherit.docx" "$tmp/explicit.docx" --after-view original --stat
"$tool" "$tmp/off.docx" "$tmp/enabled.docx" --after-view original --stat
"$tool" "$tmp/inherit.docx" "$tmp/same-empty.docx" --after-view original --stat
"$tool" "$tmp/off.docx" "$tmp/same-explicit.docx" --after-view original --stat
rc=0
"$tool" "$tmp/inherit.docx" "$tmp/off.docx" --json > "$tmp/off.json" || rc=$?
test "$rc" = 1
jq -e '.summary.format==1 and any(.changes[].styleChanges[]; .property=="加粗 [0,6)" and (.after|contains("关闭")))' "$tmp/off.json"
pair inherit off 1 'any(.changes[].risks[];.code=="bold")'
rc=0
"$tool" "$tmp/old.docx" "$tmp/both.docx" --include-risks --view final --json > "$tmp/full" || rc=$?
test "$rc" = 1
jq -e '.summary.total==2 and .after.revisionMarkCount==0 and
  any(.changes[];.risks==null) and any(.changes[].risks[]?;.code=="tableStructure")' "$tmp/full"
rc=0
"$tool" revisions "$tmp/pending.docx" --include-risks --json > "$tmp/marked" || rc=$?
test "$rc" = 1
jq -e '.before.revisionMarkCount>0 and .after.revisionMarkCount>0 and .summary.total>0' "$tmp/marked"
rc=0
"$tool" "$tmp/old.docx" "$tmp/both.docx" --include-risks --risks --json 2>/dev/null || rc=$?
test "$rc" = 2
echo 'Risk checks passed'
