#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."
tool=${1:-dist/linux-x64/docx-diff}
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
unzip -qo examples/before.docx -d "$tmp"
base="$tmp/基准 稿.docx"
input="$tmp/建议.json"
out="$tmp/新 副本.docx"
rule="$tmp/保护清单.json"
xml="$tmp/word/document.xml"
cat > "$xml" <<'XML'
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
<w:p><w:r><w:t xml:space="preserve">The rate was </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>calculated</w:t></w:r><w:r><w:t xml:space="preserve"> at 298 K.</w:t></w:r></w:p>
<w:p><w:r><w:t>😀甲乙丙丁。</w:t></w:r></w:p>
<w:tbl><w:tr><w:tc><w:p><w:r><w:t>不能修改</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:p><w:r><w:t>H</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>2</w:t></w:r><w:r><w:t>O</w:t></w:r></w:p>
<w:p><w:bookmarkStart w:id="1" w:name="b"/><w:r><w:t>开始</w:t></w:r></w:p>
<w:p><w:r><w:t>受保护</w:t></w:r></w:p>
<w:p><w:bookmarkEnd w:id="1"/></w:p>
<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>
<w:p><w:r><w:t>域内</w:t></w:r></w:p>
<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
<w:p><w:r><w:t>égal</w:t></w:r></w:p>
</w:body></w:document>
XML
cp examples/before.docx "$base"
(cd "$tmp"; zip -q '基准 稿.docx' word/document.xml)
run(){ "$tool" suggest "$@"; }
reject(){
    local rc=0
    run "$@" >"$tmp/stdout" 2>"$tmp/stderr" || rc=$?
    if [[ $rc != 2 ]]; then echo "Expected failure ($rc) $*" >&2; exit 1; fi
    test ! -s "$tmp/stdout" && test -s "$tmp/stderr"
}
run prepare "$base" --out "$tmp/context.json" | jq -e '.count==4 and .skipped==6' >/dev/null
reject prepare "$base" --out "$tmp/context.json"
jq -e '[.paragraphs[].paragraph]==[1,2,3,10] and .paragraphs[0].editable[1]=={"start":13,"length":10}
    and (.paragraphs[2].editable|length)==2' "$tmp/context.json" >/dev/null
jq '{schemaVersion:.suggestionSchema,baseSha256,author:"建议者",protectedRanges:[{paragraph:2,start:4,original:"丙"}],
    suggestions:[
    {id:"word",paragraph:1,start:13,original:"calculated",replacement:"evaluated",reason:"措辞"},
    {id:"number",paragraph:1,start:27,original:"298",replacement:"300",reason:"数值"},
    {id:"early",paragraph:2,start:2,original:"甲",replacement:"<A&B>",reason:"保留 XML 特殊字符"},
    {id:"late",paragraph:2,start:5,original:"丁",replacement:"",reason:"删除"},
    {id:"protected",paragraph:2,start:4,original:"丙",replacement:"七",reason:"受保护"},
    {id:"vertical",paragraph:3,start:1,original:"2",replacement:"5",reason:"下标"},
    {id:"bookmark",paragraph:5,start:0,original:"受保护",replacement:"改",reason:"跨段书签"},
    {id:"field",paragraph:8,start:0,original:"域内",replacement:"改",reason:"域"},
    {id:"combining",paragraph:10,start:0,original:"e",replacement:"a",reason:"组合字符"}]}' "$tmp/context.json" > "$input"
jq '{schemaVersion:"docx-diff.protection/1",baseSha256,protectedRanges:[{paragraph:1,start:27,original:"298 K"}]}' "$input" > "$rule"
sha256sum "$base" "$input" "$rule" > "$tmp/hashes"
run preview "$base" "$input" > "$tmp/unprotected"
jq -e '.items[1].eligible and .items[1].risk!=null' "$tmp/unprotected" >/dev/null
run preview "$base" "$input" --protect "$rule" > "$tmp/check"
jq -e '.protectedCount==2 and [.items[]|select(.eligible)|.edit.id]==["word","early","late"] and
    .items[1].block!=null and .items[8].block!=null' "$tmp/check" >/dev/null
key=$(jq -r .planHash "$tmp/check")
reject apply "$base" "$input" --select word --plan-hash "$key" --out "$out"
reject apply "$base" "$input" --select number,word --protect "$rule" --out "$out"
reject apply "$base" "$input" --select absent --out "$out"
reject apply "$base" "$input" --select word,word --out "$out"
reject apply "$base" "$input" --select word --out "$base"
reject apply "$base" "$input" --out "$out"
test ! -e "$out"
run apply "$base" "$input" --out "$out" --select early,late,word --plan-hash "$key" --protect "$rule" > "$tmp/applied"
test "$(jq -r .resultSha256 "$tmp/applied")" = "$(sha256sum "$out" | cut -d' ' -f1)"
run prepare "$out" | jq -e '.paragraphs[0].text=="The rate was evaluated at 298 K." and
    .paragraphs[1].text=="😀<A&B>乙丙。" and .paragraphs[2].text=="H2O"' >/dev/null
unzip -p "$out" word/document.xml | grep -q '<w:i'
cmp <(unzip -p "$base" word/styles.xml) <(unzip -p "$out" word/styles.xml)
reject preview "$out" "$input"
reject apply "$base" "$input" --select word --out "$out"
for mutation in '.suggestions[1].id="word"' 'del(.protectedRanges)' '.suggestions[0].position=1' \
    '.protectedRanges[0].original="甲"' '.suggestions[0].reason=""' '.suggestions=[null]' '.author=null'; do
    jq "$mutation" "$input" > "$tmp/bad.json"
    reject preview "$base" "$tmp/bad.json"
done
sed 's/"author":/"author":"a","author":/' "$input" > "$tmp/bad.json"
reject preview "$base" "$tmp/bad.json"
jq '.suggestions=[.suggestions[0],(.suggestions[0]|.id="other"),(.suggestions[1]|.start=26)]' "$input" > "$tmp/overlap.json"
run preview "$base" "$tmp/overlap.json" | jq -e 'all(.items[]; .eligible==false)' >/dev/null
jq '.suggestions=[(.suggestions[0]|.start=9|.original="was calculated")]' "$input" > "$tmp/span.json"
run preview "$base" "$tmp/span.json" | jq -e '.items[0].block|contains("跨越")' >/dev/null
jq '.suggestions=[(.suggestions[0]|.replacement=" <sample> ")]' "$input" > "$tmp/space.json"
run apply "$base" "$tmp/space.json" --select word --out "$tmp/space.docx" >/dev/null
unzip -p "$tmp/space.docx" word/document.xml | grep -q 'xml:space="preserve"> &lt;sample&gt; '
cp "$base" "$tmp/pending.docx"
sed -i 's#<w:body>#<w:body><w:p><w:ins w:id="4"><w:r><w:t>X</w:t></w:r></w:ins></w:p>#' "$xml"
(cd "$tmp"; zip -q pending.docx word/document.xml)
reject prepare "$tmp/pending.docx"
sha256sum -c "$tmp/hashes"
! find "$tmp" -name '.docx-diff-*.tmp' -print -quit | grep -q .
echo 'Structured suggestions passed'
