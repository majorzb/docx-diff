namespace DocRefract.Core.Model;

public sealed record SourceDescriptor
{
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingDefault)]
    public RevisionView View { get; init; }

    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public int? RevisionMarkCount { get; init; }

    public required string Name { get; init; }

    public required DocumentKind Kind { get; init; }

    public required string Sha256 { get; init; }
}
