using System.Security.Cryptography;
using System.Text.Json;
using DocxDiff.Suggestions;

internal static class SuggestOptions
{
    private const string Usage = """
        docx-diff suggest prepare 基准稿.docx [--out 上下文.json]
        docx-diff suggest preview 基准稿.docx 建议.json [--protect 保护清单.json]
        docx-diff suggest apply 基准稿.docx 建议.json --select id1,id2 --out 新副本.docx [--protect 保护清单.json]
        均输出 JSON。prepare 只导出支持的段落，preview 只预览，apply 仅另存明确选择的建议。
        """;

    internal static int Run(string[] args, JsonSerializerOptions serializer)
    {
        if (args is ["suggest", "--help"]) { Console.WriteLine(Usage); return 0; }
        if (args.Length < 3 || args[1] is not ("prepare" or "preview" or "apply")) throw new ArgumentException(Usage);
        bool prepare = args[1] == "prepare", apply = args[1] == "apply";
        int start = prepare ? 3 : 4;
        if (args.Length < start || args[2..start].Any(s => s.StartsWith("--"))) throw new ArgumentException(Usage);
        var options = new Dictionary<string,string>();
        for (int i = start; i < args.Length; i += 2)
        {
            if (i + 1 == args.Length || args[i + 1].StartsWith("--") || string.IsNullOrWhiteSpace(args[i + 1]) ||
                !options.TryAdd(args[i], args[i + 1])) throw new ArgumentException(Usage);
            if (!(args[i] switch
            {
                "--out" => prepare || apply, "--protect" => !prepare, "--select" or "--plan-hash" => apply, _ => false
            })) throw new ArgumentException(Usage);
        }
        string? output = options.GetValueOrDefault("--out");
        if (apply && (output == null || !options.ContainsKey("--select"))) throw new ArgumentException(Usage);
        if (output != null && (!output.EndsWith(prepare ? ".json" : ".docx", StringComparison.OrdinalIgnoreCase) ||
            Directory.Exists(output) || File.Exists(output))) throw new IOException("需要不存在的新文件和正确的扩展名。");
        var draft = new EditableDraft(args[2]);
        if (prepare)
        {
            var context = new
            {
                schemaVersion = "docx-diff.context/1", baseSha256 = draft.Hash, suggestionSchema = Plan.Schema,
                positions = "正文直接段落从 1 开始，段内 start 为从 0 开始的 UTF-16 偏移。每条建议只能改写一个可编辑片段中的已有文字。",
                skipped = draft.Count - draft.Lines.Count,
                paragraphs = draft.Lines.Values.Select(p => new { p.Paragraph, p.Text,
                    editable = p.Cells.Where(c => !c.Sensitive).Select(c => new { c.Start, c.Length }) })
            };
            if (output == null) Console.WriteLine(JsonSerializer.Serialize(context, serializer));
            else
            {
                string digest = Publish(output, stream => JsonSerializer.Serialize(stream, context, serializer), () => {
                    if (EditableDraft.FileDigest(args[2]) != draft.Hash) throw new IOException("基准稿已变化。");
                });
                Console.WriteLine(JsonSerializer.Serialize(new { context.baseSha256, count = draft.Lines.Count,
                    context.skipped, output, sha256 = digest }, serializer));
            }
            return 0;
        }

        string? protection = options.GetValueOrDefault("--protect");
        var plan = new Plan(draft, args[3], protection);
        string planHash = EditableDraft.Digest(System.Text.Encoding.UTF8.GetBytes(
            Plan.Schema + "\n" + draft.Hash + "\n" + plan.InputHash + "\n" + plan.ProtectionHash));
        string? resultSha256 = null;
        string[] applied = [];
        if (apply)
        {
            if (options.TryGetValue("--plan-hash", out string? previewHash) && previewHash != planHash)
                throw new InvalidDataException("预览后输入发生变化，请重新核对建议。");
            applied = options["--select"].Split(',');
            plan.Apply(applied);
            resultSha256 = Publish(output!, draft.WriteChecked, () => {
                if (EditableDraft.FileDigest(args[2]) != draft.Hash || EditableDraft.FileDigest(args[3]) != plan.InputHash ||
                    protection != null && EditableDraft.FileDigest(protection) != plan.ProtectionHash)
                    throw new IOException("处理期间文稿、建议或保护清单已变化。");
            });
        }
        var report = new { schemaVersion = "docx-diff.preview/1", baseSha256 = draft.Hash, planHash,
            plan.Author, plan.ProtectedCount, plan.Items, applied, resultSha256 };
        Console.WriteLine(JsonSerializer.Serialize(report, serializer));
        return 0;
    }

    // No in-place edits. Validate the entire staged output before a no-replace
    // rename in the same directory, and remove only the temporary file we own.
    private static string Publish(string output, Action<Stream> write, Action checkInputs)
    {
        string path = Path.GetFullPath(output);
        string temp = Path.Combine(Path.GetDirectoryName(path)!, ".docx-diff-" + Guid.NewGuid().ToString("N") + ".tmp");
        string digest;
        bool owned = false;
        try
        {
            using (var file = new FileStream(temp, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                owned = true;
                if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(temp, UnixFileMode.UserRead | UnixFileMode.UserWrite);
                write(file);
                file.Flush(true);
                file.Position = 0;
                digest = Convert.ToHexStringLower(SHA256.HashData(file));
            }
            checkInputs();
            File.Move(temp, path, overwrite: false);
            owned = false;
            return digest;
        }
        finally { if (owned) File.Delete(temp); }
    }
}
