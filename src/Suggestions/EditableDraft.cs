using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using System.Xml.Linq;

namespace DocxDiff.Suggestions;

internal sealed record TextCell(XElement Node, int Start, int Length, bool Sensitive);
internal sealed record Line(int Paragraph, string Text, TextCell[] Cells)
{
    public bool Contains(int start, string original)
    {
        if (start < 0 || start > Text.Length - original.Length ||
            !Text.AsSpan(start, original.Length).SequenceEqual(original)) return false;
        // UTF-16 positions must also be text element boundaries. A replacement
        // cannot cut an emoji in two or leave its combining mark behind.
        var positions = StringInfo.ParseCombiningCharacters(Text);
        return Array.BinarySearch(positions, start) >= 0 && (start + original.Length == Text.Length ||
            Array.BinarySearch(positions, start + original.Length) >= 0);
    }

    public TextCell? Target(int start, int length) =>
        Cells.FirstOrDefault(c => c.Start <= start && start + length <= c.Start + c.Length);
}

// Modifications are confined to existing w:t nodes. Unsupported paragraphs
// keep their original XML and their place in the paragraph numbering.
internal sealed class EditableDraft
{
    internal const int MaxBytes = 128 * 1024 * 1024;
    private const string MainPart = "word/document.xml";
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private readonly XDocument xml;
    private readonly byte[] package;
    public string Hash { get; }
    public int Count { get; }
    public Dictionary<int,Line> Lines { get; } = [];

    internal static byte[] ReadFile(string path, int limit)
    {
        using var file = Open(path);
        if (file.Length is 0 || file.Length > limit)
            throw new InvalidDataException($"文件为空或超过 {limit / 1048576} MiB。");
        byte[] bytes = new byte[(int)file.Length];
        file.ReadExactly(bytes);
        if (file.ReadByte() >= 0) throw new IOException("文件在读取时发生变化。");
        return bytes;
    }

    private static FileStream Open(string path) =>
        File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    internal static string Digest(byte[] bytes) => Convert.ToHexStringLower(SHA256.HashData(bytes));

    internal static string FileDigest(string path)
    {
        using var input = Open(path);
        if (input.Length > MaxBytes) throw new InvalidDataException("文件大于 128 MiB。");
        return Convert.ToHexStringLower(SHA256.HashData(input));
    }

    private static XDocument ReadXml(ZipArchiveEntry part)
    {
        if (part.Length > 48 * 1024 * 1024) throw new InvalidDataException("XML 部件过大。");
        var options = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null, MaxCharactersInDocument = 48 * 1024 * 1024 };
        using var stream = part.Open();
        using var reader = XmlReader.Create(stream, options);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    internal EditableDraft(string path)
    {
        if (!path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("请选择 DOCX 基准稿。");
        package = ReadFile(path, MaxBytes);
        Hash = Digest(package);
        using var zip = new ZipArchive(new MemoryStream(package, false), ZipArchiveMode.Read);
        if (zip.Entries.Count > 10000 || zip.Entries.Sum(p => p.Length) > 256L * 1024 * 1024 ||
            zip.Entries.Select(p => p.FullName).Distinct(StringComparer.OrdinalIgnoreCase).Count() != zip.Entries.Count ||
            zip.Entries.Any(p => p.FullName.StartsWith('/') || p.FullName.Contains('\\') ||
                p.FullName.Split('/').Contains("..") || p.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase) ||
                p.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException("不支持此文稿的打包方式、宏或数字签名。");
        var types = ReadXml(zip.GetEntry("[Content_Types].xml") ?? throw new InvalidDataException("DOCX 缺少内容类型。"));
        if (!types.Descendants().Any(e => (string?)e.Attribute("PartName") == "/" + MainPart &&
            (string?)e.Attribute("ContentType") == "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"))
            throw new InvalidDataException("需要标准 DOCX 文稿。");
        if (zip.GetEntry("word/settings.xml") is { } settings &&
            ReadXml(settings).Descendants().Any(e =>
                e.Name == W + "writeProtection" ||
                e.Name == W + "documentProtection" && (string?)e.Attribute(W + "enforcement") is not ("0" or "off" or "false") ||
                e.Name == W + "trackRevisions" && (string?)e.Attribute(W + "val") is not ("0" or "off" or "false")))
            throw new InvalidDataException("基准稿开启了文档保护或修订跟踪，请改用已确认的文稿。");
        xml = ReadXml(zip.GetEntry(MainPart) ?? throw new InvalidDataException("缺少 DOCX 正文。"));
        var body = xml.Root?.Element(W + "body") ?? throw new InvalidDataException("不支持此 DOCX 正文格式。");
        if (body.Descendants().Any(e => e.Name.Namespace == W && (e.Name.LocalName is "ins" or "del" or
            "moveFrom" or "moveTo" or "delText" || e.Name.LocalName.EndsWith("Change", StringComparison.Ordinal))))
            throw new InvalidDataException("基准稿正文中存在未决修订，请先核对并确认版本。");
        int fields = 0, bookmarks = 0, comments = 0, permissions = 0;
        foreach (var block in body.Elements())
        {
            if (block.Name == W + "p")
            {
                Count++;
                if (fields == 0 && bookmarks == 0 && comments == 0 && permissions == 0 &&
                    PlainLine(block, Count) is { } line) Lines.Add(Count, line);
            }
            // A protected range may begin before the target paragraph.
            foreach (var element in block.Descendants().Where(e => e.Name.Namespace == W))
            {
                switch (element.Name.LocalName)
                {
                    case "fldChar":
                        fields += (string?)element.Attribute(W + "fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 };
                        break;
                    case "bookmarkStart": bookmarks++; break;
                    case "bookmarkEnd": bookmarks--; break;
                    case "commentRangeStart": comments++; break;
                    case "commentRangeEnd": comments--; break;
                    case "permStart": permissions++; break;
                    case "permEnd": permissions--; break;
                }
            }
        }
    }

    private static Line? PlainLine(XElement paragraph, int number)
    {
        if (paragraph.Elements().Any(e => e.Name != W + "pPr" && e.Name != W + "proofErr" && e.Name != W + "r") ||
            paragraph.Descendants(W + "sectPr").Any()) return null;
        var text = new System.Text.StringBuilder();
        var spans = new List<TextCell>();
        foreach (var run in paragraph.Elements(W + "r"))
        {
            if (run.Elements().Any(e => e.Name != W + "rPr" && e.Name != W + "t") ||
                run.Descendants().Any(e => e.Name.Namespace == W && e.Name.LocalName is "vanish" or "webHidden" or "specVanish"))
                return null;
            bool sensitive = run.Descendants(W + "vertAlign").Any();
            foreach (var t in run.Elements(W + "t"))
            {
                if (t.HasElements || t.Nodes().Any(n => n is not XText) || t.Value.Any(char.IsControl)) return null;
                if (t.Value.Length == 0) continue;
                spans.Add(new TextCell(t, text.Length, t.Value.Length, sensitive));
                text.Append(t.Value);
            }
        }
        return text.Length is 0 or > 50000 ? null : new(number, text.ToString(), spans.ToArray());
    }

    private static string PartHash(ZipArchiveEntry entry)
    {
        using var input = entry.Open();
        return Convert.ToHexStringLower(SHA256.HashData(input));
    }

    // Reopen the generated package before publication. Verify the entire
    // intended XML and the uncompressed bytes of all other parts.
    public void WriteChecked(Stream output)
    {
        output.Write(package);
        output.Position = 0;
        using (var edit = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true))
        {
            var part = edit.GetEntry(MainPart)!;
            using var stream = part.Open();
            stream.SetLength(0);
            xml.Save(stream, SaveOptions.DisableFormatting);
        }
        if (output.Length > MaxBytes) throw new InvalidDataException("生成的副本超过 128 MiB。");
        output.Position = 0;
        using var before = new ZipArchive(new MemoryStream(package, false), ZipArchiveMode.Read);
        using var after = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true);
        if (before.Entries.Count != after.Entries.Count || !XNode.DeepEquals(xml.Root, ReadXml(after.GetEntry(MainPart)!).Root))
            throw new InvalidDataException("副本正文与预览不一致，已停止写入。");
        foreach (var original in before.Entries.Where(e => e.FullName != MainPart))
            if (after.GetEntry(original.FullName) is not { } copy || original.Length != copy.Length ||
                PartHash(original) != PartHash(copy)) throw new InvalidDataException("副本其他部件与原件不一致。");
    }
}
