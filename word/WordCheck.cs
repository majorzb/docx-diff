using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Word = Microsoft.Office.Interop.Word;

namespace DocxDiff.WordReview
{
    // Explicit opt-in only. No document arguments, no add-in registration.
    internal static class WordCheck
    {
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out int process);
        private static int count;

        private static void Check(bool ok, string name)
        {
            if (!ok) throw new InvalidOperationException("Check failed: " + name);
            Console.WriteLine("ok  " + name);
            count++;
        }

        private static bool Blocked(IWindow window)
        {
            try { window.SavedPath(); return false; }
            catch (InvalidOperationException) { return true; }
        }

        private static void Save(Word.Document doc, string path)
        {
            doc.SaveAs2(FileName: path, FileFormat: Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
        }

        private static void Drain(ReviewPane pane)
        {
            var watch = Stopwatch.StartNew();
            while (pane.Busy && watch.Elapsed.TotalSeconds < 60)
            {
                pane.View.Dispatcher.Invoke(DispatcherPriority.Background, new Action(delegate { }));
                Thread.Sleep(10);
            }
            if (pane.Busy) throw new TimeoutException("Word-hosted review did not finish");
        }

        private static void Test(string cli, string dir)
        {
            var before = Process.GetProcessesByName("WINWORD").Select(p => p.Id).ToArray();
            var app = new Word.Application();
            bool own = false;
            Word.Document doc = null;
            try
            {
                var fresh = Process.GetProcessesByName("WINWORD").Where(p => !before.Contains(p.Id)).ToArray();
                Check(fresh.Length == 1 && app.Documents.Count == 0, "isolated empty Word application");
                own = true;
                Console.WriteLine("Word version " + app.Version + ", PID " + fresh[0].Id);
                doc = app.Documents.Add(Visible: true);
                Word.Window first = doc.Windows[1];
                int pid;
                GetWindowThreadProcessId(new IntPtr(first.Hwnd), out pid);
                Check(pid == fresh[0].Id, "test document belongs to new process");
                var bound = new WordHost.BoundWindow(first);
                Check(Blocked(bound), "unsaved new document blocked");
                doc.TrackRevisions = false;
                const string sentence = "The rate was calculated at 298 K.";
                const string repeated = "重复段落。";
                const string end = "结论与讨论。";
                doc.Content.Text = sentence + "\r" + repeated + "\r" + repeated + "\r温度为 4 °C。😀\r" + end;
                string basis = Path.Combine(dir, "基准稿.docx");
                Save(doc, basis);
                Check(bound.SavedPath() == basis, "saved path");
                var target = Target.Paragraph("body/p[0001]", sentence);
                Check(bound.Select(target) && first.Selection.Text == sentence, "paragraph selection and readback");
                Check(!bound.Select(Target.Paragraph("body/p[0002]", repeated)) &&
                    first.Selection.Text == sentence, "duplicate paragraph leaves selection alone");
                Check(bound.Select(Target.Paragraph("body/p[0005]", end)) && first.Selection.Text == end,
                    "Chinese text after emoji");
                Check(doc.Saved, "selection did not edit the file");
                var second = first.NewWindow();
                second.Activate();
                Check(first.Hwnd != second.Hwnd && Blocked(bound), "second window cannot use first pane");
                var other = new WordHost.BoundWindow(second);
                Check(other.SavedPath() == basis && other.Select(target), "second window resolves independently");
                first.Activate();
                Check(Blocked(other) && bound.SavedPath() == basis, "return to first window");
                second.Close();
                string revised = Path.Combine(dir, "修订稿.docx");
                Save(doc, revised);
                Check(bound.SavedPath() == revised && bound.SavedPath() != basis, "Save As changes binding path");
                doc.TrackRevisions = true;
                doc.Range(13, 23).Text = "evaluated";
                Check(Blocked(bound), "pending unsaved edit blocked");
                doc.Save();
                Check(doc.Revisions.Count > 0, "native revision recorded");
                var pending = new Analysis(cli, Mode.Revisions, revised).Run(CancellationToken.None);
                Check(pending.RevisionMarks > 0 && pending.Cards.Any(c => c.Details.Contains("calculated") &&
                    c.Details.Contains("evaluated")) && pending.Cards.All(c => c.Target == null),
                    "CLI reads open revised document, navigation suppressed");
                string final = Path.Combine(dir, "结果稿.docx");
                Save(doc, final);
                doc.Revisions.AcceptAll();
                doc.Save();
                var verify = new Analysis(cli, Mode.Verify, basis, revised, final).Run(CancellationToken.None);
                var item = verify.Cards.FirstOrDefault(c => c.Target != null && c.Details.Contains("evaluated"));
                Check(verify.RevisionMarks == 0 && item != null && item.Title.Contains("已采纳"),
                    "verify actual Word acceptance");
                Check(bound.Select(item.Target) && first.Selection.Text == "evaluated", "select CLI evidence in Word");
                // Drive the same control used by VSTO, without registering or
                // loading an add-in. The selection is in the real Word document.
                using (var control = new WordHost.HostControl(cli, bound) { Width = 380, Height = 750 })
                {
                    control.CreateControl();
                    var pane = control.Pane;
                    pane.SetInputs(Mode.Pair, basis, null, null);
                    pane.Analyze();
                    Drain(pane);
                    var locate = (Button)pane.View.FindName("Locate");
                    Check(locate.IsEnabled && locate.Visibility == Visibility.Visible, "pane loaded a saved pair");
                    doc.Range(0, 3).Select();
                    locate.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    Drain(pane);
                    Check(first.Selection.Text == "evaluated", "pane selects only the changed word");
                    pane.SetInputs(Mode.Verify, basis, revised, null);
                    pane.Analyze();
                    Drain(pane);
                    doc.Range(0, 3).Select();
                    locate.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    Drain(pane);
                    Check(first.Selection.Text == "evaluated", "three-draft pane selection");
                    doc.Range(0, 0).InsertBefore("Test ");
                    pane.ObserveCurrent();
                    Check(!locate.IsEnabled && !((Button)pane.View.FindName("Seen")).IsEnabled, "dirty document invalidates actions");
                    doc.Save();
                    pane.ObserveCurrent();
                    Check(pane.Busy, "save starts a new analysis");
                    Drain(pane);
                    Check(((Button)pane.View.FindName("Seen")).IsEnabled, "resume saved analysis");
                    Save(doc, Path.Combine(dir, "另存稿.docx"));
                    pane.ObserveCurrent();
                    Drain(pane);
                    Check(((TextBlock)pane.View.FindName("Title")).Text.Contains("另存稿.docx"), "refresh Save As with new title");
                }
                Check(doc.Saved, "final selection leaves document saved");
            }
            finally
            {
                try { if (doc != null) ((Word._Document)doc).Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally
                {
                    if (own && app.Documents.Count == 0) ((Word._Application)app).Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                }
            }
        }

        [STAThread]
        private static int Main(string[] args)
        {
            string dir = Path.Combine(Path.GetTempPath(), "docx-diff-word-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                Test(args[0], dir);
                Console.WriteLine("Live Word checks passed: " + count);
                return 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
            finally { Directory.Delete(dir, true); }
        }
    }
}
