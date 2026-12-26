using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;

namespace DocxDiff.WordReview
{
    // Keep all interpretation of offsets, document structure, overlap and
    // protection rules in the shared cross-platform CLI.
    internal sealed class ProposalFile
    {
        internal sealed class Edit
        {
            public string id { get; set; }
            public int paragraph { get; set; }
            public string original { get; set; }
            public string replacement { get; set; }
            public string reason { get; set; }
        }

        internal sealed class Item
        {
            public Edit edit { get; set; }
            public string block { get; set; }
            public string risk { get; set; }
            public string context { get; set; }
            public bool eligible { get; set; }
        }

        internal sealed class Report
        {
            public string schemaVersion { get; set; }
            public string baseSha256 { get; set; }
            public string planHash { get; set; }
            public string resultSha256 { get; set; }
            public string author { get; set; }
            public int protectedCount { get; set; }
            public string[] applied { get; set; }
            public Item[] items { get; set; }
        }

        internal readonly string Source, Input, Protection;
        private readonly string cli;

        internal ProposalFile(string program, string source, string input, string protection)
        {
            cli = program;
            Source = source;
            Input = input;
            Protection = protection;
        }

        private static string PathArg(string path)
        {
            if (String.IsNullOrWhiteSpace(path) || path.IndexOf('"') >= 0 || !Path.IsPathRooted(path) ||
                !new[] { ".docx", ".json" }.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase))
                throw new ArgumentException("请先选择文稿和相应文件。");
            return "\"" + Path.GetFullPath(path) + "\"";
        }

        private static bool Digest(string value) { return Regex.IsMatch(value ?? "", @"\A[0-9a-f]{64}\z"); }

        internal static void Export(string cli, string source, string output)
        {
            Analysis.Invoke(cli, "suggest prepare " + PathArg(source) + " --out " + PathArg(output), CancellationToken.None);
        }

        private Report Read(string action, string options)
        {
            string cmd = "suggest " + action + " " + PathArg(Source) + " " + PathArg(Input) +
                (Protection == null ? "" : " --protect " + PathArg(Protection)) + options;
            string json = Analysis.Invoke(cli, cmd, CancellationToken.None);
            var data = new JavaScriptSerializer { MaxJsonLength = Review.MaxLength }.Deserialize<Report>(json);
            if (data == null || data.schemaVersion != "docx-diff.preview/1" ||
                !Digest(data.baseSha256) || !Digest(data.planHash) || data.items == null || data.items.Length == 0 ||
                data.items.Any(i => i == null || i.edit == null || !Regex.IsMatch(i.edit.id ?? "", @"\A[a-zA-Z0-9][a-zA-Z0-9_.-]{0,47}\z")))
                throw new InvalidDataException("无法识别此建议预览，请核对配套程序版本。");
            return data;
        }

        internal Report Preview() { return Read("preview", ""); }

        internal Round Apply(Report preview, string[] ids, string output, History archive)
        {
            var chosen = preview.items.Where(i => i.eligible && ids.Contains(i.edit.id)).ToArray();
            if (chosen.Length == 0 || chosen.Length != ids.Length || !Digest(preview.planHash))
                throw new InvalidOperationException("请重新选择允许改写的建议。");
            if (archive != null) archive.EnsureExternal(output);
            var saved = Read("apply", " --plan-hash " + preview.planHash + " --select " +
                String.Join(",", ids) + " --out " + PathArg(output));
            if (saved.planHash != preview.planHash || saved.applied == null || !saved.applied.SequenceEqual(ids) ||
                Analysis.FileHash(Source) != preview.baseSha256 || Analysis.FileHash(output) != saved.resultSha256)
                throw new InvalidDataException("生成后文件或选择发生变化。请检查已生成的副本。");
            var record = new Round {
                Project = Path.GetFileNameWithoutExtension(Source), Label = "AI 建议副本", SuggestedBy = preview.author,
                Mode = Mode.Pair.ToString(), Action = "按选择改写 " + chosen.Length + " 处",
                Note = String.Join("\n", chosen.Select(i => "第 " + i.edit.paragraph + " 段  ·  " + i.edit.id + "    " + i.edit.reason)),
                Verification = "已回读正文，核对其他文档部件和保存后的文稿摘要。"
            };
            var paths = new[] { Source, output };
            var roles = new[] { "基准稿", "建议副本" };
            var hashes = new[] { preview.baseSha256, saved.resultSha256 };
            if (archive != null)
            {
                try { return archive.Capture(record, paths, roles, hashes, CancellationToken.None); }
                catch (Exception ex) { throw new IOException("副本已生成，时间线记录失败。请保留副本。" + ex.Message); }
            }
            record.Drafts = paths.Select((p, i) => new StoredDraft { Hash = hashes[i], Role = roles[i], Name = Path.GetFileName(p) }).ToArray();
            return record;
        }
    }
}
