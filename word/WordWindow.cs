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

            public bool Select(Target target)
            {
                // Word positions can diverge from plain text, e.g. fields,
                // hidden runs, table marks and supplementary characters.
                string path = SavedPath();
                try
                {
                    var body = document.Content;
                    int offset = target.Locate(body.Text);
                    if (offset < 0) return false;
                    int start = body.Start + offset;
                    if (start + target.Context.Length > body.End) return false;
                    var excerpt = document.Range(start, start + target.Context.Length);
                    if (excerpt.StoryType != Word.WdStoryType.wdMainTextStory ||
                        excerpt.Tables.Count > 0 || excerpt.Fields.Count > 0 || excerpt.Revisions.Count > 0)
                        return false;
                    int first = start + target.Offset;
                    var word = document.Range(first, first + target.Length);
                    if (!target.Matches(excerpt.Text, word.Text) || path != SavedPath()) return false;
                    word.Select();
                    return true;
                }
                catch (COMException) { return false; }
            }
        }
    }
}
