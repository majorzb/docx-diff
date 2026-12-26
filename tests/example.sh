#!/usr/bin/env bash
# Rebuild only the public three-draft example, without any manuscript metadata.
set -euo pipefail
cd "$(dirname "$0")/.."
tool=${1:-dist/linux-x64/docx-diff}
out=examples/verify
mkdir -p "$out"
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
mkdir -p "$tmp/word" "$tmp/_rels"
cat > "$tmp/[Content_Types].xml" <<'XML'
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
XML
cat > "$tmp/_rels/.rels" <<'XML'
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
XML
for name in 基准稿 建议稿 结果稿; do
    word=calculated
    italic='<w:i/>'
    temperature=298
    phrase='Small differences were observed.'
    suffix=''
    index='<w:vertAlign w:val="subscript"/>'
    label='Water'
    if [[ $name != 基准稿 ]]; then
        word=evaluated
        phrase='The differences were small.'
        label='Liquid water'
    fi
    if [[ $name == 建议稿 ]]; then italic=''; temperature=300; fi
    if [[ $name == 结果稿 ]]; then suffix=' The samples were stored at 4 °C.'; index=''; fi
    cat > "$tmp/word/document.xml" <<XML
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
<w:p><w:r><w:t xml:space="preserve">The rate was </w:t></w:r><w:r><w:rPr>$italic</w:rPr><w:t>$word</w:t></w:r>
<w:r><w:t xml:space="preserve"> at $temperature K.</w:t></w:r></w:p>
<w:p><w:r><w:t>$phrase$suffix</w:t></w:r></w:p>
<w:p><w:r><w:t>$label (H</w:t></w:r><w:r><w:rPr>$index</w:rPr><w:t>2</w:t></w:r><w:r><w:t>O) was used.</w:t></w:r></w:p>
</w:body></w:document>
XML
    # Fixed archive timestamps make the same example restore its read markers.
    (cd "$tmp"
        export TZ=UTC
        touch -t 202601010000 '[Content_Types].xml' _rels/.rels word/document.xml
        zip -Xq "$name.docx" '[Content_Types].xml' _rels/.rels word/document.xml)
    cp "$tmp/$name.docx" "$out/$name.docx"
done
rc=0
"$tool" verify "$out/基准稿.docx" "$out/建议稿.docx" "$out/结果稿.docx" --out "$out" || rc=$?
test "$rc" = 1
jq -e '.summary.total==6 and .summary.accepted==2 and .summary.partial==1 and .summary.rejected==1 and
    .summary.extra==2 and .summary.withRisks==2 and ([.items[].risks[].code]|sort)==["number","vertical"]' "$out/verify.json" >/dev/null

"$tool" suggest prepare "$out/基准稿.docx" | jq '{
    schemaVersion:.suggestionSchema, baseSha256, author:"示例助手", protectedRanges:[],
    suggestions:[
      {id:"word",paragraph:1,start:13,original:"calculated",replacement:"evaluated",reason:"用较宽泛的措辞描述评估过程，保留原有斜体。"},
      {id:"temperature",paragraph:1,start:27,original:"298",replacement:"300",reason:"示例中的数值变化，供测试保护清单。"},
      {id:"sentence",paragraph:2,start:0,original:"Small differences were observed.",replacement:"The differences were small.",reason:"简化句子，直接说明差异大小。"},
      {id:"subscript",paragraph:3,start:8,original:"2",replacement:"3",reason:"示例中的化学式变化，供测试下标保护。"}
    ]}' > "$out/建议.json"
jq '{schemaVersion:"docx-diff.protection/1",baseSha256,
    protectedRanges:[{paragraph:1,start:27,original:"298 K"}]}' "$out/建议.json" > "$out/保护清单.json"
"$tool" suggest preview "$out/基准稿.docx" "$out/建议.json" --protect "$out/保护清单.json" |
    jq -e '[.items[]|select(.eligible)|.edit.id]==["word","sentence"]' >/dev/null
