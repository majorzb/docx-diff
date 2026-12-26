using DocRefract.Core.Model;

namespace DocRefract.Core;

public enum RevisionView { Markup, Original, Final }

public sealed record ComparisonOptions
{
    public RevisionView BeforeView { get; init; }
    public RevisionView AfterView { get; init; }

    public IReadOnlySet<ChangeCategory> FailOn { get; init; } =
        new HashSet<ChangeCategory>(Enum.GetValues<ChangeCategory>());
}
