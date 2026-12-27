using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using Word = Microsoft.Office.Interop.Word;

namespace DocxDiff.WordReview
{
    public static partial class WordHost
    {
        internal sealed class BoundWindow : IWindow
        {
            private readonly Word.Window window;
            private readonly Word.Document document;
            private readonly int handle;
            private readonly int thread;
            internal Word.Window Native { get { return window; } }

            public BoundWindow(Word.Window owner)
            {
                window = owner;
                document = owner.Document;
                handle = owner.Hwnd;
                thread = Thread.CurrentThread.ManagedThreadId;
            }

            internal bool Matches(Word.Window candidate)
            {
                return Thread.CurrentThread.ManagedThreadId == thread && candidate.Hwnd == handle &&
                    Object.ReferenceEquals(document, candidate.Document) && Object.ReferenceEquals(window, candidate);
            }

            public string SavedPath()
            {
                if (Thread.CurrentThread.ManagedThreadId != thread)
                    throw new InvalidOperationException("请在原 Word 窗口中操作。");
                if (window.Application.ActiveWindow.Hwnd != handle || window.Hwnd != handle ||
                    !Object.ReferenceEquals(document, window.Document))
                    throw new InvalidOperationException("请切回绑定的 Word 窗口。");
                if (!document.Saved || String.IsNullOrEmpty(document.Path))
                    throw new InvalidOperationException("当前文档有未保存的修改，请先另存或保存。");
                string path = document.FullName;
                if (!Path.IsPathRooted(path) || !Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请先把文档保存为本地 DOCX 文件。");
                return Path.GetFullPath(path);
            }

            // A hyperlink's field code occupies Word positions but is normally
            // absent from Range.Text. Project the visible prefix into the main
            // story without changing Word's Find settings or the selection.
            private int Position(Word.Range body, string text, int offset)
            {
                int first = body.Start, limit = body.End;
                int candidate = first + offset;
                for (int attempt = 0; attempt < 12 && candidate >= first && candidate <= limit; attempt++)
                {
                    string prefix = document.Range(first, candidate).Text ?? "";
                    if (prefix.Length == offset)
                        return text.StartsWith(prefix, StringComparison.Ordinal) ? candidate : -1;
                    candidate += offset - prefix.Length;
                }
                return -1;
            }

            public bool Select(Target target)
            {
                string path = SavedPath();
                try
                {
                    var body = document.Content;
                    string text = body.Text;
                    int offset = target.Locate(text);
                    if (offset < 0) return false;
                    int first = Position(body, text, offset + target.Offset);
                    if (first < body.Start || first > body.End - target.Length) return false;
                    var word = document.Range(first, first + target.Length);
                    if (word.StoryType != Word.WdStoryType.wdMainTextStory || word.Paragraphs.Count != 1 ||
                        word.Tables.Count != 0 || word.Fields.Count != 0 || word.Hyperlinks.Count != 0 ||
                        word.OMaths.Count != 0 || word.InlineShapes.Count != 0 ||
                        (bool)word.get_Information(Word.WdInformation.wdInFieldCode) ||
                        (bool)word.get_Information(Word.WdInformation.wdInFieldResult))
                        return false;
                    // Check the containing paragraph again in Word. A field
                    // elsewhere on the same line may shift the selected span.
                    var line = word.Paragraphs[1].Range;
                    if (line.Revisions.Count != 0) return false;
                    string paragraph = line.Text;
                    int local = target.Locate(paragraph);
                    if (local < 0 || (document.Range(line.Start, first).Text ?? "").Length != local + target.Offset ||
                        !target.Matches(paragraph.Substring(local, target.Context.Length), word.Text) ||
                        path != SavedPath()) return false;
                    word.Select();
                    return true;
                }
                catch (COMException) { return false; }
            }
        }
    }
}
