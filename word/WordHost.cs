using System;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using Microsoft.Office.Tools;
using Word = Microsoft.Office.Interop.Word;

namespace DocxDiff.WordReview
{
    // Ribbon entry point. Supply the add-in's own CLI path, never a path from a document.
    public static partial class WordHost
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
    }
}
