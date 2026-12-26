using DocRefract.Core.Model;
using DocRefract.Core.Diff;
using DocRefract.Core.Extraction;

namespace DocRefract.Core;

public sealed class ComparisonService : IComparisonService
{
    public DocumentSnapshot Inspect(string path, RevisionView view = RevisionView.Markup) => DocumentExtractorFactory.ForPath(path).Extractor.Extract(path, view);
    public ComparisonResult Compare(
        string beforePath,
        string afterPath,
        ComparisonOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(beforePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(afterPath);

        var beforeSelection = DocumentExtractorFactory.ForPath(beforePath);
        var afterSelection = DocumentExtractorFactory.ForPath(afterPath);
        DocumentExtractorFactory.EnsureSameKind(beforeSelection.Kind, afterSelection.Kind);

        var effectiveOptions = options ?? new ComparisonOptions();
        bool project = effectiveOptions.BeforeView != RevisionView.Markup || effectiveOptions.AfterView != RevisionView.Markup;
        var before = beforeSelection.Extractor.Extract(beforePath, effectiveOptions.BeforeView, project);
        var after = afterSelection.Extractor.Extract(afterPath, effectiveOptions.AfterView, project);
        if (project)
        {
            NormalizeLinks(before);
            NormalizeLinks(after);
        }
        var report = new DiffEngine().Compare(
            before,
            after,
            Path.GetFileName(beforePath),
            Path.GetFileName(afterPath));

        report = report with
        {
            Before = report.Before with { View = effectiveOptions.BeforeView },
            After = report.After with { View = effectiveOptions.AfterView },
        };
        var policyFailed = report.Changes.Any(
            change => effectiveOptions.FailOn.Contains(change.Category));

        return new ComparisonResult
        {
            Report = report,
            Before = before, After = after,
            PolicyFailed = policyFailed,
        };
    }

    // Saving a Word comparison can turn a HYPERLINK field into a native link.
    // Normalize both representations, but retain fields with other switches.
    private static void NormalizeLinks(DocumentSnapshot snapshot)
    {
        foreach (var node in snapshot.Nodes)
        {
            if (node.Info is not { } info) continue;
            bool converted = false;
            for (int i = 0; i < info.References.Count; i++)
            {
                var link = info.References[i];
                if (link.Source != "HYPERLINK") continue;
                var match = System.Text.RegularExpressions.Regex.Match(link.Key,
                    """^(\\l\s+)?"([^"]+)"(?:\s+\\h)?$""");
                if (!match.Success) continue;
                converted = true;
                info.References[i] = link with { Key = (match.Groups[1].Success ? "#" : "") + match.Groups[2].Value };
            }
            // Field references and native hyperlinks are extracted in separate passes.
            // Recover reading order only when every label has one unambiguous location.
            if (!converted || info.References.Count < 2 ||
                info.References.Any(r => r.Source != "HYPERLINK")) continue;
            int Position(Citation r) => node.Text.IndexOf(r.Display, StringComparison.Ordinal);
            if (info.References.All(r => r.Display.Length > 0 && Position(r) >= 0 &&
                Position(r) == node.Text.LastIndexOf(r.Display, StringComparison.Ordinal)))
                info.References.Sort((a,b) => Position(a).CompareTo(Position(b)));
        }
    }
}
