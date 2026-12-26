using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Word = Microsoft.Office.Interop.Word;

namespace DocxDiff.WordReview
{
    internal sealed class NativeItem
    {
        internal int Number, Total, Start, End, LineStart;
        internal string Author, Text, Identity, Message;
        internal bool Insert;
        internal NativeProof Proof;
        internal bool Ready { get { return Proof != null && Message == null; } }
        internal string Kind { get { return Insert ? "插入" : "删除"; } }
        internal NativeItem Skip(string reason) { Message = reason; return this; }
    }

    // This capability can only be created by copying a saved document to an
    // unused path and opening that file in a new, specific Word window.
    internal sealed class WordWork
    {
        internal readonly WordHost.BoundWindow Window;
        internal readonly string FileName;
        private readonly History history;
        private Round current;
        private bool halted;

        private WordWork(Word.Window window, string path, History archive, Round origin)
        {
            Window = new WordHost.BoundWindow(window);
            FileName = path;
            history = archive;
            current = origin;
        }

        internal static WordWork Create(WordHost.BoundWindow owner, string source, string destination, History history)
        {
            string input = owner.SavedPath();
            if (!String.Equals(input, source, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("原窗口已切换，请重新选择工作副本。");
            string path = Path.GetFullPath(destination);
            if (new Uri(input).IsUnc || new Uri(path).IsUnc || Path.GetExtension(path).ToLowerInvariant() != ".docx")
                throw new InvalidOperationException("仅支持保存在 Windows 本地的 DOCX 文件。");
            if (File.Exists(path)) throw new IOException("目标已存在，请为副本换一个新文件名。");
            history.EnsureExternal(path);
            string hash = Analysis.FileHash(input);
            var origin = new Round { Label = "工作副本起点", Project = Path.GetFileNameWithoutExtension(input),
                Action = "新建副本前保留原件" };
            history.Capture(origin, new[] { input }, new[] { "原稿" }, new[] { hash }, CancellationToken.None);
            if (!String.Equals(owner.SavedPath(), input, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("原窗口已变化，未打开工作副本。");
            History.CopyNew(input, path, hash);
            var app = owner.Native.Application;
            Word.Document copy = app.Documents.Open(FileName: path, ReadOnly: false, AddToRecentFiles: false,
                ConfirmConversions: false, Visible: true);
            if (Object.ReferenceEquals(copy, owner.Native.Document) || copy.Windows.Count != 1)
                throw new InvalidOperationException("无法确认新建的工作副本窗口。请手工核对。");
            var view = copy.Windows[1];
            view.Activate();
            return new WordWork(view, path, history, origin);
        }

        // Some editions expose AutoSaveOn through IDispatch only. Missing
        // members indicate an older edition without document AutoSave.
        private static bool AutoSave(Word.Document doc)
        {
            try
            {
                return (bool)doc.GetType().InvokeMember("AutoSaveOn", BindingFlags.GetProperty, null, doc, null);
            }
            catch (MissingMethodException) { return false; }
            catch (COMException ex)
            {
                if ((uint)ex.ErrorCode == 0x80020003 || (uint)ex.ErrorCode == 0x80020006) return false;
                throw;
            }
        }

        private Word.Document Check()
        {
            if (halted) throw new InvalidOperationException("本次工作副本已暂停。请核对文稿，在时间线中恢复副本或重新创建。");
            if (!String.Equals(Window.SavedPath(), FileName, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("副本已另存或切换。请重新创建工作副本。");
            var doc = Window.Native.Document;
            if (doc.Windows.Count != 1 || doc.ReadOnly || doc.ProtectionType != Word.WdProtectionType.wdNoProtection || AutoSave(doc))
                throw new InvalidOperationException("仅支持单窗口、可编辑、无保护并关闭自动保存的本地工作副本。");
            if (Analysis.FileHash(FileName) != current.Drafts.Last().Hash)
                throw new InvalidOperationException("工作副本已在本次操作之外发生变化，请核对后重新创建副本。");
            return doc;
        }

        internal NativeItem Read(int number)
        {
            var doc = Check();
            int count = doc.Revisions.Count;
            var item = new NativeItem { Total = count, Number = Math.Min(Math.Max(number, 1), count) };
            if (count == 0) return item.Skip("正文里没有未处理的原生修订。其他区域请在 Word 中核对。");
            var rev = doc.Revisions[item.Number];
            item.Author = rev.Author;
            item.Insert = rev.Type == Word.WdRevisionType.wdRevisionInsert;
            if (!item.Insert && rev.Type != Word.WdRevisionType.wdRevisionDelete)
                return item.Skip("格式、移动、替换或结构修订请在 Word 中手工处理。");
            var range = rev.Range;
            item.Text = range.Text;
            item.Start = range.Start;
            item.End = range.End;
            if (range.StoryType != Word.WdStoryType.wdMainTextStory || String.IsNullOrWhiteSpace(item.Text) ||
                item.Text.Length > 1000 || item.Text.Any(Char.IsControl) || item.Text.Length != item.End - item.Start ||
                range.Paragraphs.Count != 1)
                return item.Skip("无法确定单段文字范围，请在 Word 中处理。");
            var line = range.Paragraphs[1].Range;
            item.LineStart = line.Start;
            if (line.Tables.Count != 0 || line.Fields.Count != 0 || line.Hyperlinks.Count != 0 ||
                line.Footnotes.Count != 0 || line.Endnotes.Count != 0 || line.ContentControls.Count != 0 ||
                line.Comments.Count != 0 || line.OMaths.Count != 0 || line.InlineShapes.Count != 0 ||
                line.Revisions.Count != 1)
                return item.Skip("本段含关联修订或特殊对象，请在 Word 中处理。");
            var proof = NativeProof.Match(FileName, item.Insert, item.Author, item.Text);
            if (proof == null) return item.Skip("无法在保存稿中唯一核对这条修订，或本段含保护内容。");
            var body = line.Text ?? "";
            if (item.Start != item.LineStart + proof.Prefix.Length || doc.Range(item.Start, item.End).Text != item.Text ||
                body != proof.Outcome(true) + "\r" && body != proof.Outcome(false) + "\r")
                return item.Skip("Word 范围与保存稿不一致，请手工处理。");
            item.Proof = proof;
            item.Identity = Analysis.Fingerprint(String.Join("\n", current.Id, item.Number, count, item.Start, item.End,
                rev.Type, item.Author, item.Text, rev.Date.Ticks, body, doc.TrackRevisions));
            return item;
        }

        private static void Require(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        internal Round Apply(NativeItem shown, bool accept)
        {
            if (shown == null || !shown.Ready) throw new InvalidOperationException("这条修订不能在侧栏处理。");
            var item = Read(shown.Number);
            Require(item.Ready && item.Identity == shown.Identity, "修订已变化，请重新核对。");
            history.Resolve(current.Drafts.Last());
            var doc = Check();
            var revision = doc.Revisions[item.Number];
            var range = revision.Range;
            Require(doc.Revisions.Count == item.Total && range.Start == item.Start && range.End == item.End &&
                range.Text == item.Text && revision.Author == item.Author && revision.Type == (item.Insert ?
                    Word.WdRevisionType.wdRevisionInsert : Word.WdRevisionType.wdRevisionDelete),
                "原生修订已变化，已停止。");
            bool tracked = doc.TrackRevisions;
            string expected = item.Proof.Outcome(accept);
            var outcome = new Round { Parent = current.Id, Project = current.Project,
                Label = (accept ? "接受" : "拒绝") + item.Kind, RevisionAuthor = item.Author,
                Action = (accept ? "接受" : "拒绝") + "第 " + item.Number + " 条" + item.Kind + "修订",
                Note = item.Text };
            // From this point on, any unexpected state ends this session.
            // Never try to undo other user changes or auto-retry a mutation.
            halted = true;
            try
            {
                if (accept) revision.Accept(); else revision.Reject();
                Require(Window.Matches(Window.Native.Application.ActiveWindow) && doc.FullName == FileName &&
                    doc.Revisions.Count == item.Total - 1 && doc.TrackRevisions == tracked &&
                    doc.Range(item.LineStart, item.LineStart + expected.Length + 1).Text == expected + "\r" &&
                    Analysis.FileHash(FileName) == current.Drafts.Last().Hash,
                    "操作后正文或修订数量与预期不符，插件没有继续保存。");
                doc.Save();
                Require(Window.SavedPath() == FileName && doc.Revisions.Count == item.Total - 1 &&
                    doc.TrackRevisions == tracked, "副本保存状态仍未确认。");
                string hash = Analysis.FileHash(FileName);
                Require(hash != current.Drafts.Last().Hash && item.Proof.CheckSaved(FileName, accept),
                    "磁盘副本的段落或其余修订与预期不符。");
                outcome.Verification = "已核对保存的段落和其余修订。正文剩余 " + (item.Total - 1) + " 条。";
                history.Capture(outcome, new[] { FileName }, new[] { "工作副本" }, new[] { hash }, CancellationToken.None);
                current = outcome;
                halted = false;
                return outcome;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("操作可能已改变工作副本，已停止后续处理。请核对 Word 和时间线中的上一版。" +
                    ex.GetBaseException().Message, ex);
            }
        }
    }
}
