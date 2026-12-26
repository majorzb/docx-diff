namespace DocRefract.Core.Model;

public sealed record FormatRange(int Start, int Length, string Text, string Style)
{
    [System.Text.Json.Serialization.JsonIgnore]
    public string ComparisonStyle { get; init; } = Style;
}
public sealed record Citation(string Source, string Key, string Display)
{
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public string? Computed { get; init; }
}
public sealed record ChartInfo(string Type, string Data, string DefinitionHash, string? WorkbookHash, string? ExternalTarget);
public sealed record Revision(string Kind, string Author, string Date, string Text);
public sealed record CommentInfo(string Id, string Author, string Date, string Quote, string? ParentId);

public sealed record WordInfo
{
    internal CommentInfo? ComparisonComment { get; set; }
    internal Dictionary<string,string>? EffectiveParagraph { get; set; }
    internal Dictionary<string,string>? TableProperties { get; init; }
    internal List<(string Style,string Text)>? CitationRuns { get; set; }
    internal Dictionary<string,Dictionary<string,string>> Sources { get; } = new();
    public List<FormatRange> Formatting { get; } = [];
    public List<string> Equations { get; } = [];
    public List<Citation> Citations { get; } = [];
    public List<Citation> References { get; } = [];
    public List<ChartInfo> Charts { get; } = [];
    public string? Numbering { get; set; }
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public string? NumberLabel { get; set; }
    public string? CellMerge { get; set; }
    public List<Revision> Revisions { get; } = [];
    public CommentInfo? Comment { get; set; }
    public string? Table { get; set; }
    public string? StyleDescription { get; set; }

    internal bool SameMarkup(WordInfo? other) =>
        Equations.SequenceEqual(other?.Equations ?? []) &&
        Citations.SequenceEqual(other?.Citations ?? []) &&
        References.SequenceEqual(other?.References ?? []) &&
        Charts.SequenceEqual(other?.Charts ?? []) &&
        Numbering == other?.Numbering && NumberLabel == other?.NumberLabel &&
        Revisions.SequenceEqual(other?.Revisions ?? []) &&
        (ComparisonComment ?? Comment) == (other?.ComparisonComment ?? other?.Comment) && Table == other?.Table;
}

// Resolved for review only. Keep the pairwise JSON and authored ranges intact.
public sealed record AppearanceRange(int Start,int End,CharacterLook Look);
public sealed record CharacterValue(string Value,string Source);
public sealed record CharacterLook(CharacterValue Italic,CharacterValue Bold,CharacterValue Vertical)
{
    public static readonly CharacterLook Default=new(new("关闭","默认"),new("关闭","默认"),new("基线","默认"));
    public static readonly CharacterLook Unknown=new(new("未知","样式未解析"),new("未知","样式未解析"),new("未知","样式未解析"));
}
