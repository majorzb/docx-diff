using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocRefract.Core.Extraction;

internal sealed partial class DocxDocumentExtractor
{
    // Keep authored widths distinct from the grid Word writes after layout.
    private static Dictionary<string,string>? LayoutFields(OpenXmlElement? props, W.TableGrid? grid=null)
    {
        Dictionary<string,string>? result=null;
        if (grid!=null)
        {
            var widths=grid.Elements<W.GridColumn>().Select(c=>Attr(c,"w") is {Length:>0} w ? w : "?");
            (result??=new())["网格列宽（twip）"]=string.Join(" / ",widths);
        }
        if (props==null) return result;
        foreach (var item in props.Elements())
        {
            string? label=item.LocalName switch
            {
                "tblW"=>"表格首选宽度", "tcW"=>"单元格首选宽度", "tblLayout"=>"布局方式",
                "gridSpan"=>"跨列数", "gridBefore"=>"行首空列", "gridAfter"=>"行尾空列",
                "wBefore"=>"行首留空宽度", "wAfter"=>"行尾留空宽度",
                "cnfStyle"=>"条件样式", "tblHeader"=>"重复表头", "vAlign"=>"垂直对齐", "jc"=>"对齐",
                "vMerge"=>"纵向合并", "hMerge"=>"横向合并", "trHeight"=>"行高", _=>null
            };
            if (label==null) continue;
            string value=Attr(item,"val");
            if (item.LocalName=="tblHeader" && value=="") value="开启";
            if (item.LocalName=="tblLayout") value=Attr(item,"type");
            else if (Attr(item,"w") is {Length:>0} width)
                value=width+" "+(Attr(item,"type") switch { "dxa"=>"twip", "pct"=>"× 0.02%", var type=>type });
            else if (item.LocalName=="trHeight") value+=" twip "+Attr(item,"hRule");
            else if (value=="" && item.LocalName is "vMerge" or "hMerge") value="continue";
            (result??=new())[label]=value.Trim();
        }
        return result;
    }

    // Word can superimpose the old and new column boundaries in a revised
    // grid. Coalesce only internal lines crossed by a cell in EVERY surviving
    // row. Keep all exterior gaps, partial rows and explicit width constraints.
    private static void CompactRevisionGrid(W.Table table)
    {
        if (table.TableGrid is not {} grid || grid.Elements().Any(e => e is not W.GridColumn)
            || table.Elements().Any(e => e is not (W.TableProperties or W.TableGrid or W.TableRow))) return;
        var cols = grid.Elements<W.GridColumn>().ToArray();
        if (cols.Length < 2) return;
        var widths = new int[cols.Length];
        for (int i=0; i<cols.Length; ++i)
            if (cols[i].HasChildren || cols[i].GetAttributes().Count != 1 ||
                !int.TryParse(Attr(cols[i],"w"), out widths[i]) || widths[i] <= 0) return;

        var remove = new bool[cols.Length];
        var spans = new List<(W.GridSpan Span,int Start,int End)>();
        bool first = true;
        int start = 0, end = 0;
        foreach (var row in table.Elements<W.TableRow>())
        {
            if (row.Elements().Any(e => e is not (W.TableRowProperties or W.TableCell or W.TablePropertyExceptions))) return;
            int offset = 0, tail = 0;
            if (row.TableRowProperties?.GetFirstChild<W.GridBefore>() is {} before &&
                (!int.TryParse(Attr(before,"val"),out offset) || offset<0)) return;
            if (row.TableRowProperties?.GetFirstChild<W.GridAfter>() is {} after &&
                (!int.TryParse(Attr(after,"val"),out tail) || tail<0)) return;
            if (first) start = offset;
            if (offset != start || offset >= cols.Length) return;
            foreach (var cell in row.Elements<W.TableCell>())
            {
                int count = 1;
                if (cell.TableCellProperties?.GetFirstChild<W.GridSpan>() is {} span)
                {
                    if (!int.TryParse(Attr(span,"val"),out count) || count<1 || count>cols.Length-offset
                        || span.GetAttributes().Count!=1 || span.HasChildren) return;
                    if (count>1) spans.Add((span,offset,offset+count));
                }
                if (offset>=cols.Length) return;
                remove[offset]=false;
                if (first) Array.Fill(remove,true,offset+1,count-1);
                offset+=count;
            }
            if (first) end=offset;
            if (offset!=end || tail>cols.Length-end) return;
            first=false;
        }
        if (!remove.Contains(true)) return;

        int[] positions=new int[cols.Length+1];
        var merged=new long[cols.Length];
        for (int i=0;i<cols.Length;i++)
        {
            positions[i+1]=positions[i]+(remove[i]?0:1);
            if ((merged[positions[i+1]-1]+=widths[i])>int.MaxValue) return;
        }
        foreach (var (span,left,right) in spans)
        {
            int size=positions[right]-positions[left];
            if (size==1)
            {
                var props=span.Parent!;
                span.Remove();
                if (!props.HasChildren) props.Remove();
            }
            else span.Val=size;
        }
        for (int i=0;i<cols.Length;i++)
            if (remove[i]) cols[i].Remove();
            else if (merged[positions[i]]!=widths[i])
                cols[i].Width=merged[positions[i]].ToString(System.Globalization.CultureInfo.InvariantCulture);
    }
}
