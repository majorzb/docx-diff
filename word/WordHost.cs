using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using Microsoft.Office.Tools;
using Word = Microsoft.Office.Interop.Word;

namespace DocxDiff.WordReview
{
    // Ribbon entry point. Supply the add-in's own CLI path, never a path from a document.
    public static class WordHost
    {
        public static CustomTaskPane Open(CustomTaskPaneCollection panes, Word.Window window, string executable)
        {
            if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
                throw new InvalidOperationException("请在 Word 界面线程打开审阅侧栏。");
            if (window == null || panes == null) throw new ArgumentNullException();
            if (String.IsNullOrWhiteSpace(executable) || !Path.IsPathRooted(executable))
                throw new ArgumentException("请指定配套分析程序的绝对路径。");
            foreach (CustomTaskPane existing in panes)
            {
                if (!(existing.Control is HostControl) || !Object.ReferenceEquals(existing.Window, window)) continue;
                existing.Visible = true;
                return existing;
            }
            var control = new HostControl(executable, new BoundWindow(window));
            CustomTaskPane pane;
            try { pane = panes.Add(control, "文稿审阅", window); }
            catch { control.Dispose(); throw; }
            pane.Width = 390;
            pane.Visible = true;
            return pane;
        }

        internal sealed class HostControl : UserControl
        {
            internal readonly ReviewPane Pane;
            internal HostControl(string exe, IWindow window)
            {
                Pane = new ReviewPane(exe, window);
                Controls.Add(new ElementHost { Child = Pane.View, Dock = DockStyle.Fill });
            }
            protected override void Dispose(bool disposing)
            {
                if (disposing && Pane != null) Pane.Dispose();
                base.Dispose(disposing);
            }
        }

        internal sealed class BoundWindow : IWindow
        {
            private readonly Word.Window window;
            private readonly Word.Document document;
            private readonly int handle;
            private readonly int thread;

            public BoundWindow(Word.Window owner)
            {
                window = owner;
                document = owner.Document;
                handle = owner.Hwnd;
                thread = Thread.CurrentThread.ManagedThreadId;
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
