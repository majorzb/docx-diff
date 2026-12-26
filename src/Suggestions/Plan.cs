using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace DocxDiff.Suggestions;

internal sealed record ProtectedRange(int Paragraph, int Start, string Original);
internal sealed record Protection(string SchemaVersion, string BaseSha256, ProtectedRange[] ProtectedRanges);
internal sealed record Proposal(string Id, int Paragraph, int Start, string Original, string Replacement, string Reason);
internal sealed record Proposals(string SchemaVersion, string BaseSha256, string Author, ProtectedRange[] ProtectedRanges, Proposal[] Suggestions);

internal sealed record PreviewItem(Proposal Edit, string? Block, string? Risk, string Context)
{
    public bool Eligible => Block == null;
}

internal sealed class Plan
{
    private static readonly JsonSerializerOptions Strict = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase, MaxDepth = 12, AllowDuplicateProperties = false,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        RespectNullableAnnotations = true, RespectRequiredConstructorParameters = true
    };
    public const string Schema = "docx-diff.suggestions/1";
    public const string ProtectionSchema = "docx-diff.protection/1";
    public string InputHash { get; }
    public string? ProtectionHash { get; }
    public string Author { get; }
    public PreviewItem[] Items { get; }
    private readonly EditableDraft draft;
    private readonly ProtectedRange[] protectedRanges;
    public int ProtectedCount => protectedRanges.Length;

    private static T Parse<T>(string path, out string hash)
    {
        if (!path.EndsWith(".json", StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("需要 JSON 文件。");
        var data = EditableDraft.ReadFile(path, 2 * 1024 * 1024);
        hash = EditableDraft.Digest(data);
        int skip = data.AsSpan().StartsWith(System.Text.Encoding.UTF8.Preamble) ? 3 : 0;
        return JsonSerializer.Deserialize<T>(data.AsSpan(skip), Strict) ?? throw new InvalidDataException("建议文件为空。");
    }

    private static bool ValidText(string text, int limit, bool allowEmpty = false)
    {
        if (text.Length > limit || !allowEmpty && string.IsNullOrWhiteSpace(text)) return false;
        XmlConvert.VerifyXmlChars(text);
        return !text.Any(c => char.IsControl(c) || c is '\u2028' or '\u2029' or >= '\u202a' and <= '\u202e' or
            >= '\u2066' and <= '\u2069');
    }

    public Plan(EditableDraft source, string input, string? protection)
    {
        draft = source;
        var file = Parse<Proposals>(input, out string hash);
        InputHash = hash;
        if (file.SchemaVersion != Schema || file.BaseSha256 != draft.Hash)
            throw new InvalidDataException("建议格式或基准稿 SHA-256 不符。请使用生成建议时的原始文件。");
        if (!ValidText(file.Author, 128)) throw new InvalidDataException("请注明建议者。");
        Author = file.Author;
        protectedRanges = file.ProtectedRanges;
        if (protection != null)
        {
            var rules = Parse<Protection>(protection, out string protectionHash);
            ProtectionHash = protectionHash;
            if (rules.SchemaVersion != ProtectionSchema || rules.BaseSha256 != draft.Hash)
                throw new InvalidDataException("独立保护清单与当前基准稿不匹配。");
            protectedRanges = [..protectedRanges, ..rules.ProtectedRanges];
        }
        if (protectedRanges.Length > 2000 || protectedRanges.Any(p => p == null || !ValidText(p.Original, 4000) ||
            !draft.Lines.TryGetValue(p.Paragraph, out var line) || !line.Contains(p.Start, p.Original)))
            throw new InvalidDataException("无法精确核实保护范围，已停止处理整份建议。");
        var edits = file.Suggestions;
        if (edits.Length is 0 or > 300 || edits.Any(e => e == null || !Regex.IsMatch(e.Id, @"\A[a-zA-Z0-9][a-zA-Z0-9_.-]{0,47}\z")
            || !ValidText(e.Original, 4000) || !ValidText(e.Replacement, 4000, true) || !ValidText(e.Reason, 1000)
            || e.Paragraph < 1 || e.Start < 0 || e.Start > 50000) || edits.Select(e => e.Id).Distinct().Count() != edits.Length)
            throw new InvalidDataException("需要 1 至 300 条有唯一编号、有效位置、原文、建议和理由的单段文字建议。");
        Items = edits.Select(e => Check(e, edits)).ToArray();
    }

    private PreviewItem Check(Proposal edit, Proposal[] edits)
    {
        if (!draft.Lines.TryGetValue(edit.Paragraph, out var line))
            return new(edit, "段落不存在或含有受保护的结构。", null, "");
        if (!line.Contains(edit.Start, edit.Original))
            return new(edit, "位置与原文不符，或截断了一个字符。", null, "");
        int end = edit.Start + edit.Original.Length;
        int left = Math.Max(edit.Start - 64, 0), right = Math.Min(end + 64, line.Text.Length);
        if (char.IsLowSurrogate(line.Text[left])) left--;
        if (right < line.Text.Length && char.IsLowSurrogate(line.Text[right])) right++;
        string context = (left > 0 ? "…" : "") + line.Text[left..right] + (right < line.Text.Length ? "…" : "");
        bool Intersects(int paragraph, int start, string text) =>
            paragraph == edit.Paragraph && start < end && edit.Start < start + text.Length;
        string? block = null;
        if (edit.Original == edit.Replacement) block = "内容没有变化。";
        else if (protectedRanges.Any(r => Intersects(r.Paragraph, r.Start, r.Original))) block = "涉及明确保护的原文。";
        else if (edits.Any(e => e.Id != edit.Id && Intersects(e.Paragraph, e.Start, e.Original))) block = "与其他建议的范围重叠。";
        else if (line.Target(edit.Start, edit.Original.Length) is not { } cell) block = "跨越多个文字片段，需手工处理格式。";
        else if (cell.Sensitive) block = "涉及上标或下标，需手工处理。";
        string? risk = edit.Original.Any(char.IsDigit) || edit.Replacement.Any(char.IsDigit)
            ? "含数值，请核对单位、精度与含义。" : edit.Replacement.Length == 0 ? "将删除这段原文。" : null;
        return new(edit, block, risk, context);
    }

    public void Apply(string[] selection)
    {
        var selected = selection.ToHashSet(StringComparer.Ordinal);
        var choices = Items.Where(i => selected.Contains(i.Edit.Id)).ToArray();
        if (selected.Count == 0 || selected.Count != selection.Length || choices.Length != selected.Count ||
            choices.Any(c => !c.Eligible))
            throw new InvalidDataException("请明确选择可用且不重复的建议编号。未写入任何建议。");
        foreach (var group in choices.GroupBy(c => c.Edit.Paragraph))
        {
            var line = draft.Lines[group.Key];
            string wanted = line.Text;
            foreach (var entry in group.OrderByDescending(c => c.Edit.Start))
            {
                var e = entry.Edit;
                var cell = line.Target(e.Start, e.Original.Length)!;
                int pos = e.Start - cell.Start;
                string text = cell.Node.Value;
                if (text.Substring(pos, e.Original.Length) != e.Original)
                    throw new InvalidDataException("原文已变化，未写入建议。");
                cell.Node.Value = text.Remove(pos, e.Original.Length).Insert(pos, e.Replacement);
                if (cell.Node.Value.StartsWith(' ') || cell.Node.Value.EndsWith(' '))
                    cell.Node.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                wanted = wanted.Remove(e.Start, e.Original.Length).Insert(e.Start, e.Replacement);
            }
            if (string.Concat(line.Cells.Select(c => c.Node.Value)) != wanted)
                throw new InvalidDataException("建议结果与段落预览不一致。");
            foreach (var guard in protectedRanges.Where(r => r.Paragraph == group.Key))
            {
                int newStart = guard.Start + group.Where(c => c.Edit.Start < guard.Start)
                    .Sum(c => c.Edit.Replacement.Length - c.Edit.Original.Length);
                if (!wanted.AsSpan(newStart, guard.Original.Length).SequenceEqual(guard.Original))
                    throw new InvalidDataException("写入后保护内容无法核实。");
            }
        }
    }
}
