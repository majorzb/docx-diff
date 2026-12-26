using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocRefract.Core.Extraction;

internal sealed partial class DocxDocumentExtractor
{
    // Word Compare creates a one-paragraph header/footer even when neither
    // side has content. In multiple sections a blank part can break inheritance.
    private static bool IsPlaceholder(MainDocumentPart main, OpenXmlElement? part, string kind)
    {
        if (part?.ChildElements.Count != 1 || part.FirstChild is not W.Paragraph p ||
            p.ChildElements.Count != 1 || p.FirstChild is not W.ParagraphProperties props ||
            props.ChildElements.Count != 1 || props.FirstChild is not W.ParagraphStyleId id ||
            main.Document?.Body?.Descendants<W.SectionProperties>().Take(2).Count() != 1) return false;
        var style = main.StyleDefinitionsPart?.Styles?.Elements<W.Style>()
            .FirstOrDefault(s => s.StyleId?.Value == id.Val?.Value);
        return style?.StyleName?.Val?.Value == kind &&
            !style.Descendants().Any(e => e.LocalName is "pBdr" or "shd" or "numPr");
    }

    private static void PreserveBookmarkBoundaries(OpenXmlElement removed)
    {
        foreach (var marker in removed.Descendants().Where(e => e is W.BookmarkStart or W.BookmarkEnd).ToArray())
        {
            marker.Remove();
            removed.InsertBeforeSelf(marker);
        }
    }

    // A range with no surviving content must not become a point bookmark
    // targeting an unrelated paragraph. Preserve genuine zero-length bookmarks.
    private sealed class RevisionRanges
    {
        private readonly Dictionary<string,int> starts = new();
        private readonly HashSet<string> nonempty = new();
        private readonly HashSet<string> comments = new();
        private int position;

        private static bool Content(OpenXmlElement e) => e.LocalName is
            "t" or "delText" or "drawing" or "object" or "pict" or "tab" or "br" or "sym" or "fldChar";

        public void Observe(OpenXmlElement e)
        {
            if (Content(e) && e.Parent is not W.Tabs) position++;
            if (e is W.BookmarkStart) starts[Attr(e,"id")] = position;
            if (e is W.BookmarkEnd && starts.Remove(Attr(e,"id"),out int start) && start < position)
                nonempty.Add(Attr(e,"id"));
            if (e is W.CommentReference) comments.Add(Attr(e,"id"));
        }

        public void Complete(MainDocumentPart main, W.Body body)
        {
            var pending = new Dictionary<string,(OpenXmlElement Element,int Position)>();
            var discard = new List<OpenXmlElement>();
            position = 0;
            foreach (var e in EnumerateDescendantsBounded(body))
            {
                if (Content(e) && e.Parent is not W.Tabs) position++;
                if (e is W.CommentReference) comments.Remove(Attr(e,"id"));
                if (e is W.BookmarkStart) pending[Attr(e,"id")] = (e,position);
                if (e is W.BookmarkEnd && pending.Remove(Attr(e,"id"),out var item) &&
                    item.Position == position && nonempty.Contains(Attr(e,"id")))
                {
                    discard.Add(item.Element);
                    discard.Add(e);
                }
            }
            foreach (var e in discard) e.Remove();
            if (comments.Count > 0 && main.WordprocessingCommentsPart?.Comments is {} list)
                foreach (var comment in list.Elements<W.Comment>().Where(c => comments.Contains(Attr(c,"id"))).ToArray())
                    comment.Remove();
        }
    }
}
