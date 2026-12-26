using DocRefract.Core;
using DocRefract.Core.Model;

namespace DocxDiff.Verification;

// "Accepted" describes the saved result. It is not a history of Word actions.
internal enum Outcome { Accepted, Rejected, Partial, Rewritten, Uncertain, Extra }
internal enum Aspect { Text, Format, Layout, Structure, Object, Media }
internal sealed record Draft(string Name, string Sha256, RevisionView View, int RevisionMarkCount);
internal sealed record Evidence(string Value, int? Start=null, int? Length=null, string? Context=null, int? ContextStart=null, string? Source=null);
internal sealed record Finding(string Property, Outcome Status, Evidence? Base, Evidence? Suggestion,
    Evidence? Result, string? Reason=null);
internal sealed record ReviewItem(string Id, Aspect Category, Outcome Status, string? BaseAnchor,
    string? SuggestionAnchor, string? ResultAnchor, Finding[] Parts, Risk[] Risks);
internal sealed record PendingChange(string? OriginalAnchor, string? FinalAnchor, ChangeCategory Category,
    ChangeOperation Operation, string? OriginalText, string? FinalText);
internal sealed record VerificationSummary(int Total, int Accepted, int Rejected, int Partial,
    int Rewritten, int Uncertain, int Extra, int WithRisks)
{
    public static VerificationSummary From(List<ReviewItem> items)
    {
        int Count(Outcome outcome)=>items.Count(i=>i.Status==outcome);
        return new(items.Count,Count(Outcome.Accepted),Count(Outcome.Rejected),Count(Outcome.Partial),
            Count(Outcome.Rewritten),Count(Outcome.Uncertain),Count(Outcome.Extra),items.Count(i=>i.Risks.Length>0));
    }
}

internal sealed record VerificationReport(string SchemaVersion, string ToolVersion, Draft Base, Draft Suggestion,
    Draft Result, VerificationSummary Summary, List<ReviewItem> Items, PendingChange[] Pending, string[] Warnings)
{
    public bool NeedsReview=>Summary.Total!=Summary.Accepted || Summary.WithRisks>0 || Result.RevisionMarkCount>0;
}
