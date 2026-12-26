using DocRefract.Core;
using DocRefract.Core.Model;

// Compare snapshots directly, independently of paragraph alignment or HTML grouping.
// Only emit counts. Neither manuscript text nor the Word files belong in public tests.
if (args.Length != 1) return 2;
var engine = new ComparisonService();
int count = 0, failed = 0;
Console.WriteLine("case\tview\tparagraphs\ttextEqual\tanchorsEqual\tequationsEqual\tchanges\tcontent\tformat\tstructure\tlayout\tmedia\tvisual\tbookmarksEqual\tunclosedBookmark");
foreach (var dir in Directory.EnumerateDirectories(args[0]).Order())
{
    string input = Path.Combine(dir, "compare.docx");
    if (!File.Exists(input)) continue;
    foreach (var (file,view) in new[]{("accepted.docx",RevisionView.Final),("rejected.docx",RevisionView.Original)})
    {
        var expected = Path.Combine(dir, file);
        if (!File.Exists(expected)) continue;
        var result = engine.Compare(expected, input, new ComparisonOptions { AfterView = view });
        static DocumentNode[] Body(DocumentSnapshot snap) => snap.Nodes
            .Where(n => n.Kind is NodeKind.Paragraph or NodeKind.TableCell).ToArray();
        var a = Body(result.Before);
        var b = Body(result.After);
        bool text = a.Select(n=>n.Text).SequenceEqual(b.Select(n=>n.Text));
        bool anchors = a.Select(n=>n.Anchor).SequenceEqual(b.Select(n=>n.Anchor));
        bool equations = a.Length == b.Length && a.Zip(b).All(pair =>
            (pair.First.Info?.Equations ?? []).SequenceEqual(pair.Second.Info?.Equations ?? []));
        bool unclosed = result.After.Warnings.Any(w => w.Contains("未闭合的书签"));
        bool bookmarks = result.Before.Bookmarks.OrderBy(x=>x.Name,StringComparer.Ordinal)
            .SequenceEqual(result.After.Bookmarks.OrderBy(x=>x.Name,StringComparer.Ordinal));
        var s = result.Report.Summary;
        Console.WriteLine(string.Join("\t", Path.GetFileName(dir), view, a.Length, text, anchors, equations,
            s.Total, s.Content, s.Format, s.Structure, s.Layout, s.Media, s.Visual, bookmarks, unclosed));
        count++;
        if (!text || !anchors || !equations || !bookmarks || unclosed || s.Total != s.Layout) failed++;
    }
}
Console.Error.WriteLine($"Word comparisons: {count}, non-layout verification failures: {failed}");
return count == 0 ? 2 : failed == 0 ? 0 : 1;
