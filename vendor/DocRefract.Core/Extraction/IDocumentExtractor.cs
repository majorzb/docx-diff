using DocRefract.Core.Model;

namespace DocRefract.Core.Extraction;

internal interface IDocumentExtractor
{
    DocumentSnapshot Extract(string path, RevisionView view = RevisionView.Markup, bool revisionComparison = false, bool captureAppearance = false);
}
