using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;

namespace DocxDiff.WordReview
{
    internal sealed class StoredDraft
    {
        public string Name, Role, Hash;
        public override string ToString() { return Role + "   ·   " + Name; }
    }

    // An event refers to immutable content. Two events can refer to identical
    // bytes while preserving separate dates, people, intentions and results.
    internal sealed class Round
    {
        public int Schema = 1;
        public string Id, Parent, Project, Label, Note, Contributor, Mode, ReportKey;
        public string RevisionAuthor { get; set; }
        public string SuggestedBy { get; set; }
        public string Action { get; set; }
        public string Verification { get; set; }
        public string[] Seen;
        public Dictionary<string, string> Intentions;
        public StoredDraft[] Drafts;
        public long UtcTicks;

        [ScriptIgnore] public string Caption { get { return Project + "  ·  " + Label; } }
        [ScriptIgnore] public string Detail
        {
            get { return new DateTime(UtcTicks, DateTimeKind.Utc).ToLocalTime().ToString("yyyy-MM-dd  HH:mm") +
                "    " + Drafts.Last().Name; }
        }
    }

    internal sealed class History
    {
        private const int EventLimit = 4 * 1024 * 1024;
        private readonly string events, objects;
        internal readonly string Root;
        private static readonly Regex Digest = new Regex(@"\A[0-9a-f]{64}\z");
        private static readonly Regex Key = new Regex(@"\A[0-9a-f]{32}\z");

        public History(string root)
        {
            Root = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar);
            events = Path.Combine(Root, "events");
            objects = Path.Combine(Root, "snapshots");
        }

        private static JavaScriptSerializer Json()
        {
            return new JavaScriptSerializer { MaxJsonLength = EventLimit, RecursionLimit = 12 };
        }

        private static void Check(Round item)
        {
            if (item == null || item.Schema != 1 || !Key.IsMatch(item.Id ?? "") ||
                (!String.IsNullOrEmpty(item.Parent) && !Key.IsMatch(item.Parent)) ||
                item.UtcTicks <= 0 || item.UtcTicks > DateTime.MaxValue.Ticks ||
                String.IsNullOrWhiteSpace(item.Project) || String.IsNullOrWhiteSpace(item.Label) ||
                item.Drafts == null || item.Drafts.Length < 1 || item.Drafts.Length > 3 ||
                item.Drafts.Any(d => d == null || !Digest.IsMatch(d.Hash ?? "") ||
                    String.IsNullOrEmpty(d.Name) || d.Name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                    !d.Name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) ||
                (item.ReportKey != null && !Digest.IsMatch(item.ReportKey)))
                throw new InvalidDataException("版本记录无效。");
        }

        public List<Round> List(out int skipped)
        {
            skipped = 0;
            var result = new List<Round>();
            if (!Directory.Exists(events)) return result;
            foreach (string file in Directory.EnumerateFiles(events, "*.json"))
            {
                try
                {
                    if (new FileInfo(file).Length > EventLimit) throw new InvalidDataException();
                    var record = Json().Deserialize<Round>(File.ReadAllText(file, Encoding.UTF8));
                    Check(record);
                    if (Path.GetFileNameWithoutExtension(file) != record.Id) throw new InvalidDataException();
                    result.Add(record);
                }
                catch (Exception ex)
                {
                    if (!(ex is IOException || ex is InvalidDataException || ex is ArgumentException ||
                        ex is InvalidOperationException || ex is UnauthorizedAccessException ||
                        ex is FormatException || ex is OverflowException)) throw;
                    skipped++;
                }
            }
            return result.OrderByDescending(v => v.UtcTicks).ThenBy(v => v.Id).ToList();
        }

        private static void CheckDocument(string path)
        {
            if (!Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("请选择 DOCX 文件。");
            using (var input = Analysis.ReadShared(path))
            using (var zip = new ZipArchive(input, ZipArchiveMode.Read))
            {
                if (zip.GetEntry("[Content_Types].xml") == null || zip.GetEntry("word/document.xml") == null ||
                    zip.Entries.Any(e => e.FullName.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidDataException("需要不含宏的 DOCX 文稿。");
            }
        }

        // Stage in the target directory. File.Move on .NET Framework does
        // not replace an existing destination, even if another writer wins.
        internal static void CopyNew(string source, string destination, string expected)
        {
            if (String.IsNullOrEmpty(expected) || !Digest.IsMatch(expected)) throw new InvalidDataException("缺少源文件摘要。");
            if (!Path.GetExtension(destination).Equals(".docx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("副本需要使用 .docx 扩展名。");
            if (File.Exists(destination)) throw new IOException("文件已存在，请换一个新文件名。");
            string temp = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(destination)), ".docx-diff-" +
                Guid.NewGuid().ToString("N") + ".docx");
            try
            {
                CheckDocument(source);
                File.Copy(source, temp, false);
                if (Analysis.FileHash(temp) != expected || Analysis.FileHash(source) != expected)
                    throw new InvalidDataException("文件已变化或副本校验失败，请重新选择。");
                File.SetAttributes(temp, FileAttributes.Normal);
                File.Move(temp, destination);
            }
            finally
            {
                if (File.Exists(temp))
                {
                    File.SetAttributes(temp, FileAttributes.Normal);
                    File.Delete(temp);
                }
            }
        }

        private string ObjectPath(string hash)
        {
            if (!Digest.IsMatch(hash ?? "")) throw new InvalidDataException("快照摘要无效。");
            return Path.Combine(objects, hash + ".docx");
        }

        public string Resolve(StoredDraft draft)
        {
            string path = ObjectPath(draft.Hash);
            if (!File.Exists(path) || Analysis.FileHash(path) != draft.Hash)
                throw new InvalidDataException("找不到原始快照或内容已变动，已停止使用此版本。");
            return path;
        }

        public void Restore(StoredDraft draft, string destination)
        {
            EnsureExternal(destination);
            CopyNew(Resolve(draft), destination, draft.Hash);
        }

        public void EnsureExternal(string path)
        {
            if (Path.GetFullPath(path).StartsWith(Root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请将工作副本保存在版本库之外。");
        }

        public Round Capture(Round item, string[] paths, string[] roles, string[] expected, CancellationToken cancel)
        {
            if (item.Id != null || paths.Length < 1 || paths.Length > 3 || roles.Length != paths.Length ||
                expected != null && expected.Length != paths.Length) throw new ArgumentException("版本输入无效。");
            cancel.ThrowIfCancellationRequested();
            Directory.CreateDirectory(events);
            Directory.CreateDirectory(objects);
            var drafts = new List<StoredDraft>();
            for (int i = 0; i < paths.Length; i++)
            {
                cancel.ThrowIfCancellationRequested();
                string path = paths[i];
                string hash = Analysis.FileHash(path);
                if (expected != null && hash != expected[i])
                    throw new InvalidDataException("所选版本已变化，请重新分析后再记录。");
                string target = ObjectPath(hash);
                var draft = new StoredDraft { Name = Path.GetFileName(path), Hash = hash, Role = roles[i] };
                if (!File.Exists(target))
                {
                    try { CopyNew(path, target, hash); }
                    catch (IOException) { if (!File.Exists(target)) throw; }
                }
                Resolve(draft);
                drafts.Add(draft);
            }
            for (int i = 0; i < paths.Length; i++)
                if (Analysis.FileHash(paths[i]) != drafts[i].Hash)
                    throw new InvalidDataException("记录期间文稿已变化，未创建版本事件。");
            cancel.ThrowIfCancellationRequested();
            item.Id = Guid.NewGuid().ToString("N");
            item.UtcTicks = DateTime.UtcNow.Ticks;
            item.Drafts = drafts.ToArray();
            Check(item);
            var data = new UTF8Encoding(false).GetBytes(Json().Serialize(item));
            if (data.Length > EventLimit) throw new InvalidDataException("版本记录过大。");
            string file = Path.Combine(events, item.Id + ".json");
            string tmp = file + ".tmp";
            try
            {
                using (var output = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    output.Write(data, 0, data.Length);
                    output.Flush(true);
                }
                File.Move(tmp, file);
                return item;
            }
            finally { if (File.Exists(tmp)) File.Delete(tmp); }
        }
    }
}
