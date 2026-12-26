using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;
using M = DocumentFormat.OpenXml.Math;

namespace DocRefract.Core.Extraction;

internal sealed partial class DocxDocumentExtractor
{
    // Only the in-memory DOM of a read-only package changes. Project before
    // extracting styles, bookmarks, citations or calculating any node offsets.
    private static int ProjectRevisions(MainDocumentPart main, RevisionView view, ISet<string> warnings)
    {
        int count = 0;
        bool original = view == RevisionView.Original;
        var ranges = new RevisionRanges();
        var restored = new HashSet<OpenXmlElement>();
        ObjectIndex? paragraphStyles = null;
        Project(main.Document);
        if (main.Document?.Body is {} body) ranges.Complete(main, body);
        Project(main.StyleDefinitionsPart?.Styles);
        Project(main.NumberingDefinitionsPart?.Numbering);
        Project(main.FootnotesPart?.Footnotes);
        Project(main.EndnotesPart?.Endnotes);
        Project(main.WordprocessingCommentsPart?.Comments);
        foreach (var part in main.HeaderParts) Project(part.Header);
        foreach (var part in main.FooterParts) Project(part.Footer);
        if (original && restored.Count != 0) SimplifyRestoredFormatting(main, restored);

        return count;

        void Project(OpenXmlElement? root)
        {
            if (root == null) return;
            const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var joins = new List<W.Paragraph>();
            var remove = new HashSet<OpenXmlElement>();
            var moves = new HashSet<string>();
            var links = new List<OpenXmlElement>();
            var ends = new List<OpenXmlElement>();
            var mathRuns = new HashSet<M.OfficeMath>();
            var tables = new HashSet<W.Table>();
            var restoredGrids = new HashSet<W.Table>();
            var restoredTails = new HashSet<W.GridAfter>();
            var marks = new List<OpenXmlElement>();
            string range = original ? "moveToRange" : "moveFromRange";
            foreach (var e in EnumerateDescendantsBounded(root))
            {
                if (root is W.Document) ranges.Observe(e);
                // Display equations can lie inside a move range without a move wrapper.
                if (e is M.Paragraph && moves.Count != 0) remove.Add(e);
                if (e.NamespaceUri != word) continue;
                if (e.LocalName == "hyperlink" && e is not W.Hyperlink) links.Add(e);
                if (e.LocalName == range + "Start") moves.Add(Attr(e,"id"));
                if (e.LocalName == range + "End" && moves.Remove(Attr(e,"id")) && moves.Count == 0)
                    ends.Add(e);
                if (e.LocalName is "ins" or "del" or "moveFrom" or "moveTo" or "delText" or "delInstrText"
                    or "pPrChange" or "rPrChange" or "tblPrChange" or "trPrChange" or "tcPrChange"
                    or "tblGridChange" or "tblPrExChange" or "sectPrChange" or "numberingChange"
                    or "cellIns" or "cellDel" or "cellMerge" or "moveFromRangeStart" or "moveFromRangeEnd"
                    or "moveToRangeStart" or "moveToRangeEnd") marks.Add(e);
            }

            // A range may end inside its wrapper. Siblings after the end belong
            // to the next edit, even when it moves in the opposite direction.
            foreach (var end in ends)
            {
                if (end.Parent is not { } wrapper || wrapper.LocalName != (original ? "moveTo" : "moveFrom")) continue;
                while (wrapper.LastChild is { } tail && tail != end)
                {
                    tail.Remove();
                    wrapper.InsertAfterSelf(tail);
                }
            }

            // Resolve nested changes before unwrapping the outer run or property set.
            for (int i = marks.Count - 1; i >= 0; --i)
            {
                var mark = marks[i];
                if (mark.Parent is not { } parent) continue;
                string kind = mark.LocalName;
                if (kind is not ("delText" or "delInstrText" or "moveFromRangeStart" or "moveFromRangeEnd"
                    or "moveToRangeStart" or "moveToRangeEnd")) count++;
                bool drop = original == (kind is "ins" or "moveTo" or "cellIns");
                switch (kind)
                {
                    case "delText" or "delInstrText":
                        if (original)
                        {
                            OpenXmlLeafTextElement text = kind == "delText"
                                ? new W.Text(mark.InnerText) : new W.FieldCode(mark.InnerText);
                            text.SetAttributes(mark.GetAttributes());
                            mark.InsertBeforeSelf(text);
                        }
                        break;
                    case "ins" or "del" or "moveFrom" or "moveTo":
                        if (parent is W.ParagraphMarkRunProperties && parent.Parent?.Parent is W.Paragraph p)
                        {
                            if (drop) joins.Add(p);
                        }
                        else if (parent is W.TableRowProperties && parent.Parent is W.TableRow row)
                        {
                            if (drop)
                            {
                                remove.Add(row);
                                if (row.Parent is W.Table table) tables.Add(table);
                            }
                        }
                        // A revision in m:ctrlPr applies to the entire math construct.
                        else if (drop && parent.LocalName == "ctrlPr" && parent.Parent?.Parent is { } math)
                            remove.Add(math);
                        else if (drop)
                        {
                            // A range may start or end inside discarded text.
                            PreserveBookmarkBoundaries(mark);
                        }
                        else
                        {
                            while (mark.FirstChild is { } child)
                            {
                                child.Remove();
                                // The SDK treats m:t nested in w:ins/w:del as unknown.
                                if (parent is M.Run && child.LocalName == "t" && child is not M.Text)
                                    mark.InsertBeforeSelf(new M.Text(child.InnerText));
                                else mark.InsertBeforeSelf(child);
                            }
                        }
                        break;
                    case "cellIns" or "cellDel":
                        if (drop && parent.Parent is W.TableCell cell) remove.Add(cell);
                        break;
                    case "cellMerge":
                        var merge = Attr(mark, original ? "vMergeOrig" : "vMerge");
                        parent.RemoveAllChildren<W.VerticalMerge>();
                        if (merge is "cont" or "rest" or "continue" or "restart")
                            parent.AppendChild(new W.VerticalMerge { Val = merge is "cont" or "continue"
                                ? W.MergedCellValues.Continue : W.MergedCellValues.Restart });
                        break;
                    case "numberingChange":
                        if (original) warnings.Add("编号修订的原始标签可能无法完整恢复，请在 Word 中核对。");
                        break;
                    case "pPrChange" or "rPrChange" or "tblPrChange" or "trPrChange" or "tcPrChange"
                        or "tblGridChange" or "tblPrExChange" or "sectPrChange":
                        if (original)
                        {
                            // A removed paragraph mark can carry the same direct colour as
                            // its runs. Word resets those runs to automatic on joining.
                            bool resetColor = parent is W.RunProperties && parent.Parent?.Parent is W.Paragraph source &&
                                source.ParagraphProperties?.ParagraphMarkRunProperties is {} endProps &&
                                endProps.Elements<W.Inserted>().Any() && parent.GetFirstChild<W.Color>() is {} color &&
                                Attr(color,"val") == Attr(endProps.GetFirstChild<W.Color>(),"val") &&
                                mark.FirstChild is { HasChildren:false };
                            // Runs are visited before this paragraph's pPrChange.
                            // Keep both style IDs available until its rPr is restored.
                            bool trackedRun = parent is W.RunProperties { RunStyle: null } &&
                                mark.FirstChild is { LocalName: "rPr" };
                            RestoreProperties(parent, mark, warnings);
                            if (trackedRun && parent is W.RunProperties { RunStyle: null } run &&
                                run.Parent?.Parent is W.Paragraph { Parent: W.Body, ParagraphProperties: {} current } &&
                                current.GetFirstChild<W.ParagraphPropertiesChange>()?.FirstChild is { LocalName: "pPr" } prior)
                            {
                                string oldId = Attr(prior.GetFirstChild<W.ParagraphStyleId>(), "val");
                                string newId = Attr(current.ParagraphStyleId, "val");
                                if (oldId != newId)
                                    (paragraphStyles ??= new ObjectIndex(main)).RestoreRunToggles(run, oldId, newId);
                            }
                            if (resetColor) parent.AppendChild(new W.Color { Val = "auto" });
                            if (parent.Parent is W.Style) restored.Add(parent);
                            if (parent is W.TableGrid && parent.Parent is W.Table ownerTable &&
                                mark.FirstChild?.LocalName == "tblGrid") restoredGrids.Add(ownerTable);
                            if (parent is W.TableRowProperties tr && mark.FirstChild?.LocalName == "trPr" &&
                                tr.GetFirstChild<W.GridAfter>() is {} tail)
                                restoredTails.Add(tail);
                        }
                        break;
                }
                if (parent.Ancestors<M.OfficeMath>().FirstOrDefault() is {} equation)
                    mathRuns.Add(equation);
                mark.Remove();
                if (!parent.HasChildren && (parent is M.Run or W.TableRowProperties || parent.Parent is W.Style))
                    remove.Add(parent);
            }
            // Retain the old grid coordinates until all cell deletions are known.
            foreach (var table in restoredGrids) TrimRestoredGrid(table, restoredTails, remove);
            // Unknown children of move wrappers need their normal paragraph types again.
            foreach (var link in links)
                if (link.Parent is W.Paragraph p) p.ReplaceChild(new W.Hyperlink(link.OuterXml), link);
            foreach (var element in remove)
                if (element.Parent != null)
                {
                    PreserveBookmarkBoundaries(element);
                    element.Remove();
                }
            foreach (var table in tables)
                if (table.Parent != null && !table.Elements<W.TableRow>().Any())
                {
                    PreserveBookmarkBoundaries(table);
                    table.Remove();
                }
            foreach (var math in mathRuns)
                if (math.Parent is { } owner && !math.HasChildren)
                {
                    math.Remove();
                    if (owner is M.Paragraph && owner.Parent != null && !owner.Elements<M.OfficeMath>().Any())
                        owner.Remove();
                }
            foreach (var paragraph in joins) JoinParagraph(paragraph, warnings);
        }
    }

    // Work backwards. The surviving paragraph mark owns the resulting paragraph style.
    private static void JoinParagraph(W.Paragraph p, ISet<string> warnings)
    {
        if (p.Parent == null) return;
        if (p.NextSibling<W.Paragraph>() is not { } next ||
            p.ElementsAfter().TakeWhile(e => e != next).Any(e => e is W.Table))
        {
            if (p.Elements().All(e => e is W.ParagraphProperties or W.BookmarkStart or W.BookmarkEnd))
            {
                foreach (var bookmark in p.Elements().Where(e => e is not W.ParagraphProperties).ToArray())
                {
                    bookmark.Remove();
                    p.InsertBeforeSelf(bookmark);
                }
                p.Remove();
            }
            else warnings.Add("段落修订跨越结构边界，请在 Word 中核对。");
            return;
        }
        var boundaries = p.ElementsAfter().TakeWhile(e => e != next)
            .Where(e => e is W.BookmarkStart or W.BookmarkEnd).ToArray();
        // An edit can split one display equation across a paragraph mark.
        var last = p.Elements().LastOrDefault(e => e is not (W.BookmarkStart or W.BookmarkEnd));
        var left = last as M.OfficeMath ?? (last as M.Paragraph)?.GetFirstChild<M.OfficeMath>();
        var display = next.Elements().FirstOrDefault(e => e is not
            (W.ParagraphProperties or W.BookmarkStart or W.BookmarkEnd)) as M.Paragraph;
        if (left != null && display?.GetFirstChild<M.OfficeMath>() is { } right)
        {
            foreach (var boundary in last!.ElementsAfter().Concat(boundaries).Concat(next.Elements().TakeWhile(e => e != display)
                .Where(e => e is W.BookmarkStart or W.BookmarkEnd)).ToArray())
            {
                boundary.Remove();
                left.AppendChild(boundary);
            }
            while (left.LastChild is { } term)
            {
                term.Remove();
                right.PrependChild(term);
            }
            left.Remove();
            if (last is M.Paragraph para && !para.Elements<M.OfficeMath>().Any()) para.Remove();
        }
        foreach (var boundary in boundaries.Where(b => b.Parent == p.Parent))
        {
            boundary.Remove();
            p.AppendChild(boundary);
        }
        var first = next.Elements().FirstOrDefault(e => e is not W.ParagraphProperties);
        foreach (var child in p.Elements().Where(e => e is not W.ParagraphProperties).ToArray())
        {
            child.Remove();
            if (first == null) next.AppendChild(child);
            else first.InsertBeforeSelf(child);
        }
        p.Remove();
    }

    private static void RestoreProperties(OpenXmlElement parent, OpenXmlElement mark, ISet<string> warnings)
    {
        if (mark.FirstChild is not { } previous || previous.LocalName != parent.LocalName)
        {
            warnings.Add($"缺少 {mark.LocalName} 的原始属性，无法完整恢复。");
            return;
        }
        // pPrChange does not include the paragraph mark's own run/section properties.
        foreach (var child in parent.Elements().ToArray())
        {
            // Section changes may only contain the changed settings. Conditional table
            // flags and complex-script sizes can be independent of the changed attributes.
            if (parent.Parent is W.Style && child.LocalName == "szCs" &&
                previous.Elements().Any(e => e.LocalName == "sz") && !previous.Elements().Any(e => e.LocalName == "szCs")) continue;
            if (parent is W.SectionProperties && !previous.Elements().Any(e => e.LocalName == child.LocalName)) continue;
            if (child.LocalName == "cnfStyle" && !previous.Elements().Any(e => e.LocalName == "cnfStyle")) continue;
            if (child == mark || child.LocalName is "cellIns" or "cellDel" or "ins" or "del" || (parent is W.ParagraphProperties &&
                child is W.ParagraphMarkRunProperties or W.SectionProperties)) continue;
            child.Remove();
        }
        while (previous.LastChild is { } child)
        {
            child.Remove();
            parent.PrependChild(child);
        }
        // A retained conditional row flag precedes the restored header and
        // alignment properties. Keep grid offsets ahead of it, as Word does.
        if (parent is W.TableRowProperties && parent.Elements().FirstOrDefault(e=>e.LocalName=="cnfStyle") is {} flags)
        {
            flags.Remove();
            var first=parent.Elements().FirstOrDefault(e=>e.LocalName is not ("gridBefore" or "gridAfter" or "wBefore" or "wAfter"));
            if (first==null) parent.AppendChild(flags);
            else first.InsertBeforeSelf(flags);
        }
    }
}
