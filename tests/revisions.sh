#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."
tool=${1:-dist/linux-x64/docx-diff}
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
unzip -qo examples/before.docx -d "$tmp"
w=http://schemas.openxmlformats.org/wordprocessingml/2006/main
m=http://schemas.openxmlformats.org/officeDocument/2006/math
for name in original final tracked; do
  old='<w:r><w:t>old</w:t></w:r>'
  new='<w:r><w:t>new</w:t></w:r>'
  one='<w:spacing w:line="240" w:lineRule="auto"/>'
  two='<w:spacing w:line="360" w:lineRule="auto"/>'
  rev='w:id="1" w:author="Reviewer"'
  case $name in
    original)
      text=$old; style=$one; prop='<w:i/>'; formula='<m:t>x</m:t>'
      boundary=''; rows='old'; cols='old';;
    final)
      text=$new; style=$two; prop='<w:b/>'; formula='<m:t>y</m:t>'
      boundary='</w:p><w:p>'; rows='new'; cols='new';;
    tracked)
      text="<w:del $rev><w:r><w:delText>old</w:delText></w:r></w:del><w:ins $rev>$new</w:ins>"
      style="$two<w:pPrChange $rev><w:pPr>$one</w:pPr></w:pPrChange>"
      prop="<w:b/><w:rPrChange $rev><w:rPr><w:i/></w:rPr></w:rPrChange>"
      formula="<w:del $rev><m:t>x</m:t></w:del><w:ins $rev><m:t>y</m:t></w:ins>"
      boundary='</w:p><w:p>'; rows='old new'; cols='old new';;
  esac
  cat > "$tmp/word/styles.xml" <<XML
<w:styles xmlns:w="$w"><w:style w:type="paragraph" w:styleId="Body"><w:pPr>$style</w:pPr></w:style></w:styles>
XML
  {
    echo "<w:document xmlns:w=\"$w\" xmlns:m=\"$m\"><w:body>"
    echo "<w:p><w:pPr><w:pStyle w:val=\"Body\"/></w:pPr>$text</w:p>"
    echo "<w:p><w:r><w:rPr>$prop</w:rPr><w:t>same</w:t></w:r></w:p>"
    echo "<w:p><m:oMath><m:r>$formula</m:r></m:oMath></w:p>"
    case $name in
      original) echo '<w:p><w:r><w:t>XY</w:t></w:r></w:p>' ;;
      final) echo '<w:p><w:r><w:t>YX</w:t></w:r></w:p>' ;;
      tracked)
        cat <<'XML'
<w:p>
<w:moveFromRangeStart w:id="10" w:name="swap" w:author="Reviewer"/>
<w:moveFrom w:id="11" w:author="Reviewer"><w:r><w:delText>X</w:delText></w:r></w:moveFrom>
<w:moveFromRangeEnd w:id="10"/><w:r><w:t>Y</w:t></w:r>
<w:moveToRangeStart w:id="12" w:name="swap" w:author="Reviewer"/>
<w:moveTo w:id="13" w:author="Reviewer"><w:r><w:t>X</w:t></w:r></w:moveTo>
<w:moveToRangeEnd w:id="12"/>
</w:p>
XML
        ;;
    esac
    echo '<w:p>'
    if [[ $name == tracked ]]; then echo "<w:pPr><w:rPr><w:ins $rev/></w:rPr></w:pPr>"; fi
    echo "<w:r><w:t>A</w:t></w:r>$boundary<w:r><w:t>B</w:t></w:r></w:p>"
    echo '<w:tbl>'
    for r in $rows; do
      echo '<w:tr>'
      if [[ $name == tracked ]]; then
        op=ins; if [[ $r == old ]]; then op=del; fi
        echo "<w:trPr><w:$op $rev/></w:trPr>"
      fi
      echo "<w:tc><w:p><w:r><w:t>$r</w:t></w:r></w:p></w:tc></w:tr>"
    done
    echo '<w:tr>'
    for c in $cols; do
      echo '<w:tc><w:tcPr>'
      if [[ $name == tracked ]]; then
        op=cellIns; if [[ $c == old ]]; then op=cellDel; fi
        echo "<w:$op $rev/><w:tcPrChange $rev><w:tcPr/></w:tcPrChange>"
      fi
      echo "</w:tcPr><w:p><w:r><w:t>$c</w:t></w:r></w:p></w:tc>"
    done
    echo '</w:tr></w:tbl></w:body></w:document>'
  } > "$tmp/word/document.xml"
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml word/styles.xml)
done
doc=$tmp/tracked.docx
sha256sum "$doc" > "$tmp/hash"
for view in original final; do
  "$tool" "$tmp/$view.docx" "$doc" --after-view "$view" --json > "$tmp/check"
  jq -e --arg v "$view" '.summary.total==0 and .after.view==$v' "$tmp/check"
  "$tool" "$doc" "$tmp/$view.docx" --before-view "$view" --stat
done
rc=0
"$tool" revisions "$doc" --json --out "$tmp/report" > "$tmp/changes" || rc=$?
test "$rc" = 1
jq -e '.before.view=="original" and .after.view=="final" and
  any(.changes[]; .beforeText=="old" and .afterText=="new") and
  any(.changes[]; .category=="format")' "$tmp/changes"
grep -q '拒绝后' "$tmp/report/index.html"
grep -q '接受后' "$tmp/report/index.html"
"$tool" "$doc" "$doc" --json > "$tmp/default"
"$tool" "$doc" "$doc" --view markup --json | cmp "$tmp/default" -
"$tool" revisions "$tmp/original.docx" --stat
"$tool" "$doc" "$tmp/final.docx" --view original --before-view final --stat
rc=0
"$tool" "$doc" "$doc" --view bad 2>/dev/null || rc=$?
test "$rc" = 2
sha256sum -c "$tmp/hash"

# Word 16.0 RejectAll, with both a paragraph style revision and one
# independently tracked run. Neighbouring runs have no format revision.
cat > "$tmp/word/styles.xml" <<XML
<w:styles xmlns:w="$w">
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heavy"><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Heavy"/></w:style>
<w:style w:type="paragraph" w:styleId="Italic"><w:basedOn w:val="Normal"/><w:rPr><w:i/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Same"><w:basedOn w:val="Heavy"/><w:rPr><w:b/></w:rPr></w:style>
</w:styles>
XML
for name in prior revised current wrong; do
  {
    echo "<w:document xmlns:w=\"$w\"><w:body>"
    toggle_case() {
      local old=$1 new=$2 before=$3 after=$4 style prop
      if [[ $old != - ]]; then old="<w:pStyle w:val=\"$old\"/>"; else old=''; fi
      if [[ $new != - ]]; then new="<w:pStyle w:val=\"$new\"/>"; else new=''; fi
      case $name in
        prior) style=$old; prop=$after ;;
        wrong) style=$old; prop=$before ;;
        current) style=$new; prop='<w:color w:val="225578"/>' ;;
        revised)
          style="$new<w:pPrChange $rev><w:pPr>$old</w:pPr></w:pPrChange>"
          prop="<w:color w:val=\"225578\"/><w:rPrChange $rev><w:rPr>$before</w:rPr></w:rPrChange>" ;;
      esac
      echo "<w:p><w:pPr>$style</w:pPr><w:r><w:rPr>$prop</w:rPr><w:t>Word</w:t></w:r><w:r><w:t> control</w:t></w:r></w:p>"
    }
    toggle_case Child - '' '<w:b w:val="0"/>'
    toggle_case - Heavy '' '<w:b/>'
    toggle_case Heavy Italic '' '<w:b w:val="0"/><w:i/>'
    toggle_case Italic - '' '<w:i w:val="0"/>'
    toggle_case Heavy - '<w:b w:val="0"/>' ''
    toggle_case - Heavy '<w:b/>' ''
    toggle_case Child Heavy '<w:b w:val="0"/>' '<w:b w:val="0"/>'
    toggle_case Same - '' ''
    toggle_case Unknown Heavy '' ''
    echo '</w:body></w:document>'
  } > "$tmp/word/document.xml"
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml word/styles.xml)
done
"$tool" "$tmp/prior.docx" "$tmp/revised.docx" --after-view original --stat
"$tool" "$tmp/current.docx" "$tmp/revised.docx" --after-view final --stat
rc=0
"$tool" "$tmp/wrong.docx" "$tmp/revised.docx" --after-view original --json > "$tmp/toggles" || rc=$?
test "$rc" = 1
jq -e '.summary.total==6 and .summary.format==6 and
    any(.changes[].styleChanges[]; .source=="生效字符格式" and .property=="加粗 [0,4)") and
    any(.changes[].styleChanges[]; .source=="生效字符格式" and .property=="斜体 [0,4)")' "$tmp/toggles"

# The old style snapshot expands defaults and base properties. The actual
# override (italic) and a bookmark spanning removed text must still survive.
for name in expected compare changed; do
  props='<w:i/>'
  range='<w:bookmarkEnd w:id="2"/>'
  point='<w:bookmarkStart w:id="3" w:name="point"/><w:bookmarkEnd w:id="3"/>'
  case $name in
    compare)
      props='<w:sz w:val="30"/><w:rPrChange w:author="Reviewer" w:id="1"><w:rPr><w:rFonts w:eastAsia="SimSun"/><w:i/><w:sz w:val="24"/></w:rPr></w:rPrChange>'
      range='<w:bookmarkStart w:id="4" w:name="inserted"/><w:ins w:id="5" w:author="Reviewer"><w:r><w:t>extra</w:t></w:r><w:bookmarkEnd w:id="2"/></w:ins><w:bookmarkEnd w:id="4"/>'
      ;;
    changed) props='<w:i/><w:sz w:val="26"/>'; point='' ;;
  esac
  cat > "$tmp/word/styles.xml" <<XML
<w:styles xmlns:w="$w">
<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:styleId="Base"><w:rPr><w:rFonts w:eastAsia="SimSun"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Body"><w:basedOn w:val="Base"/><w:rPr>$props</w:rPr></w:style>
</w:styles>
XML
  cat > "$tmp/word/document.xml" <<XML
<w:document xmlns:w="$w"><w:body><w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr>
$point<w:bookmarkStart w:id="2" w:name="partial"/><w:r><w:t>kept</w:t></w:r>$range<w:r><w:t>tail</w:t></w:r></w:p></w:body></w:document>
XML
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml word/styles.xml)
done
"$tool" "$tmp/expected.docx" "$tmp/compare.docx" --after-view original --stat
rc=0
"$tool" "$tmp/changed.docx" "$tmp/compare.docx" --after-view original --json > "$tmp/negative" || rc=$?
test "$rc" = 1
jq -e '.summary.format==1 and .summary.structure==1 and .summary.total==2' "$tmp/negative"

# A bookmark ending just after the first half of a split display equation
# must stay after its start when the paragraph mark is rejected.
for name in joined split; do
  split=''
  if [[ $name == split ]]; then
    mark="<w:pPr><w:rPr><w:ins $rev/></w:rPr></w:pPr>"
    split='</m:oMath></m:oMathPara><w:bookmarkEnd w:id="7"/></w:p><w:p><m:oMathPara><m:oMath>'
  else
    mark=''
    split='<w:bookmarkEnd w:id="7"/>'
  fi
  cat > "$tmp/word/document.xml" <<XML
<w:document xmlns:w="$w" xmlns:m="$m"><w:body><w:p>$mark<m:oMathPara><m:oMath>
<w:bookmarkStart w:id="7" w:name="term"/><m:r><m:t>x</m:t></m:r>$split<m:r><m:t>y</m:t></m:r>
</m:oMath></m:oMathPara></w:p></w:body></w:document>
XML
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml word/styles.xml)
done
"$tool" "$tmp/joined.docx" "$tmp/split.docx" --after-view original --json > "$tmp/math"
jq -e '.summary.total==0 and all(.warnings[]?; contains("未闭合")|not)' "$tmp/math"

# Two grid columns entirely covered by the same cell may be one column
# after saving. A real boundary in another row or a changed width must survive.
for name in simple divided wider boundary gap; do
  grid='<w:gridCol w:w="300"/>'; span=''; offset=''
  if [[ $name != simple ]]; then
    grid='<w:gridCol w:w="100"/><w:gridCol w:w="200"/>'
    span='<w:gridSpan w:val="2"/>'
  fi
  if [[ $name == wider ]]; then grid=${grid/200/250}; fi
  if [[ $name == gap ]]; then offset='<w:gridAfter w:val="1"/>'; fi
  {
    echo "<w:document xmlns:w=\"$w\"><w:body><w:tbl><w:tblGrid>$grid<w:gridCol w:w=\"500\"/></w:tblGrid>"
    for row in 1 2; do
      if [[ $name == boundary && $row == 2 ]]; then span=''; offset='<w:gridBefore w:val="1"/>'; fi
      echo "<w:tr><w:trPr><w:tblHeader/>$offset</w:trPr><w:tc><w:tcPr><w:tcW w:type=\"auto\" w:w=\"0\"/>$span</w:tcPr>"
      echo '<w:p><w:r><w:t>Label</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr>'
    done
    echo '</w:tbl></w:body></w:document>'
  } > "$tmp/word/document.xml"
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml)
done
"$tool" "$tmp/simple.docx" "$tmp/divided.docx" --after-view original --stat
"$tool" "$tmp/divided.docx" "$tmp/simple.docx" --after-view final --stat
for name in divided wider boundary gap; do
  extra=(--view final)
  if [[ $name == divided ]]; then extra=(); fi
  rc=0
  "$tool" "$tmp/simple.docx" "$tmp/$name.docx" "${extra[@]}" --json --out "$tmp/report" > "$tmp/layout" || rc=$?
  test "$rc" = 1
  jq -e '.summary.layout>0 and .summary.layout==.summary.total' "$tmp/layout"
  case $name in
    wider) jq -e 'any(.changes[].styleChanges[]?; .before=="300 / 500" and .after=="350 / 500")' "$tmp/layout"
           grep -q '网格列宽' "$tmp/report/index.html" ;;
    boundary) jq -e 'any(.changes[].styleChanges[]?; .property=="跨列数")' "$tmp/layout" ;;
    gap) jq -e 'any(.changes[].styleChanges[]?; .property=="行尾空列")' "$tmp/layout" ;;
  esac
done

# During rejection Word can drop a common trailing grid offset together
# with the same inserted column in every row. Widths of kept cells still
# need to add up, including the cells after the skipped column.
for name in compacted offset explicit irregular authored resized; do
  {
    echo "<w:document xmlns:w=\"$w\"><w:body><w:tbl><w:tblPr><w:tblW w:type=\"auto\" w:w=\"0\"/></w:tblPr>"
    grid='<w:gridCol w:w="100"/><w:gridCol w:w="200"/><w:gridCol w:w="150"/><w:gridCol w:w="250"/><w:gridCol w:w="500"/><w:gridCol w:w="80"/>'
    if [[ $name == resized ]]; then grid=${grid/100/120}; fi
    if [[ $name == compacted ]]; then
      echo '<w:tblGrid><w:gridCol w:w="300"/><w:gridCol w:w="500"/></w:tblGrid>'
    else
      echo "<w:tblGrid><w:gridCol w:w=\"300\"/><w:gridCol w:w=\"400\"/><w:gridCol w:w=\"500\"/><w:tblGridChange $rev><w:tblGrid>$grid</w:tblGrid></w:tblGridChange></w:tblGrid>"
    fi
    for row in 1 2; do
      echo '<w:tr>'
      if [[ $name != compacted ]]; then
        gap='<w:gridAfter w:val="1"/>'
        if [[ $name == explicit ]]; then gap+='<w:wAfter w:type="dxa" w:w="80"/>'; fi
        if [[ $name != authored ]]; then gap="<w:trPrChange $rev><w:trPr>$gap</w:trPr></w:trPrChange>"; fi
        echo "<w:trPr>$gap</w:trPr>"
      fi
      for col in A B C; do
        if [[ $name == compacted && $col == B ]]; then continue; fi
        width='<w:tcW w:type="auto" w:w="0"/>'; edit=''
        if [[ $name != compacted && $col != C ]]; then
          if [[ $col == B && ( $name != irregular || $row == 1 ) ]]; then edit="<w:cellIns $rev/>"; fi
          edit+="<w:tcPrChange $rev><w:tcPr>$width<w:gridSpan w:val=\"2\"/></w:tcPr></w:tcPrChange>"
        fi
        echo "<w:tc><w:tcPr>$width$edit</w:tcPr><w:p><w:r><w:t>$col$row</w:t></w:r></w:p></w:tc>"
      done
      echo '</w:tr>'
    done
    echo '</w:tbl></w:body></w:document>'
  } > "$tmp/word/document.xml"
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml)
done
"$tool" "$tmp/compacted.docx" "$tmp/offset.docx" --after-view original --stat
for name in explicit irregular authored resized; do
  rc=0
  "$tool" "$tmp/compacted.docx" "$tmp/$name.docx" --after-view original --json > "$tmp/check" || rc=$?
  test "$rc" = 1
  if [[ $name == resized ]]; then
    jq -e '.summary.total==1 and any(.changes[].styleChanges[]?; .after=="320 / 500")' "$tmp/check"
  else
    jq -e 'any(.changes[].styleChanges[]?; .property=="行尾空列")' "$tmp/check"
  fi
done

# A retained row condition and restored header flag may occur in a different
# order after projecting a trPrChange. Removing the flag must still be visible.
for name in header tracking noheader; do
  props='<w:cnfStyle w:val="100000000000"/>'
  if [[ $name == header ]]; then props+='<w:tblHeader/>'; fi
  if [[ $name == tracking ]]; then props+='<w:trPrChange w:id="1" w:author="A"><w:trPr><w:tblHeader/></w:trPr></w:trPrChange>'; fi
  echo "<w:document xmlns:w=\"$w\"><w:body><w:tbl><w:tr><w:trPr>$props</w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:body></w:document>" > "$tmp/word/document.xml"
  cp examples/before.docx "$tmp/$name.docx"
  (cd "$tmp"; zip -q "$name.docx" word/document.xml)
done
"$tool" "$tmp/header.docx" "$tmp/tracking.docx" --after-view original --stat
rc=0
"$tool" "$tmp/noheader.docx" "$tmp/tracking.docx" --after-view original --json > "$tmp/layout" || rc=$?
test "$rc" = 1
jq -e 'any(.changes[].styleChanges[]?; .property=="重复表头" and .after=="开启")' "$tmp/layout"
