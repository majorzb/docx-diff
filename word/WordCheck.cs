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
    internal sealed partial class ReviewPane
    {
        internal static void TestNativePanel(ReviewPane pane, WordWork work, Action<bool, string> check)
        {
            bool permission = false;
            int confirmations = 0;
            var panel = new NativePanel(pane, work, question => {
                confirmations++;
                check(question.Contains(work.FileName), "confirmation identifies this copy");
                return permission;
            });
            var root = panel.Body;
            // Word fills revision authors from the local Office profile.
            // The screenshot is a public test fixture, so use a sample label.
            panel.At<TextBlock>("Author").Text = "修订作者    示例作者";
            root.Measure(new Size(650, 620));
            root.Arrange(new Rect(0, 0, 650, 620));
            root.UpdateLayout();
            check(panel.At<TextBlock>("Kept").Text == "A new result." &&
                panel.At<TextBlock>("Dropped").Text == "A result.", "show both actual outcomes");
            var image = new System.Windows.Media.Imaging.RenderTargetBitmap(650, 620, 96, 96,
                System.Windows.Media.PixelFormats.Pbgra32);
            image.Render(root);
            var png = new System.Windows.Media.Imaging.PngBitmapEncoder();
            png.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(image));
            using (var file = File.Create(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "preview-native.png"))) png.Save(file);
            string hash = Analysis.FileHash(work.FileName);
            var reject = panel.At<Button>("Reject");
            reject.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            check(confirmations == 1 && !panel.Changed && Analysis.FileHash(work.FileName) == hash,
                "cancel does not change the copy");
            permission = true;
            reject.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            check(confirmations == 2 && panel.Changed && work.Window.Native.Document.Paragraphs[1].Range.Text == "A result.\r",
                "reject insertion via the review button " + panel.At<TextBlock>("Status").Text);
            var accept = panel.At<Button>("Accept");
            accept.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            check(confirmations == 3 && work.Window.Native.Document.Paragraphs[2].Range.Text == "Keep word.\r" &&
                !accept.IsEnabled && !reject.IsEnabled, "accept deletion via the button and stop at complex change");
            panel.Host.Close();
        }
    }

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

        private static void Refused(Action action, string name)
        {
            try { action(); }
            catch (InvalidOperationException) { Check(true, name); return; }
            catch (IOException) { Check(true, name); return; }
            throw new InvalidOperationException("Unexpectedly allowed " + name);
        }

        private static void TestWork(Word.Application app, string dir, string cli)
        {
            Word.Document source = null, copy = null;
            try
            {
                source = app.Documents.Add(Visible: true);
                source.TrackRevisions = false;
                source.Content.Text = "A result.\rKeep this word.\rComplex case.\rMore context.";
                source.TrackRevisions = true;
                source.Range(2, 2).Text = "new ";
                var line = source.Paragraphs[2].Range;
                source.Range(line.Start + 5, line.Start + 10).Delete();
                line = source.Paragraphs[3].Range;
                source.Range(line.Start, line.Start + 7).Text = "Changed";
                var input = Path.Combine(dir, "原生修订.docx");
                var output = Path.Combine(dir, "工作副本.docx");
                Save(source, input);
                string original = Analysis.FileHash(input);
                var view = new WordHost.BoundWindow(source.Windows[1]);
                var history = new History(Path.Combine(dir, "history"));
                Refused(() => WordWork.Create(view, input, input, history), "work refuses overwrite");
                var work = WordWork.Create(view, input, output, history);
                copy = work.Window.Native.Document;
                Check(!Object.ReferenceEquals(copy, source) && Analysis.FileHash(output) == original && copy.TrackRevisions,
                    "new copy retains tracked changes");
                var one = work.Read(1);
                Check(one.Ready && one.Insert && one.Text == "new ", "unique insertion identified " + one.Message);
                var changed = work.Read(3);
                Check(!changed.Ready, "coupled replacement blocked");
                Refused(() => work.Apply(changed, true), "complex revision refused");
                source.Activate();
                Refused(() => work.Apply(one, true), "wrong window refused");
                copy.Activate();
                var second = copy.Windows[1].NewWindow();
                copy.Windows[1].Activate();
                Refused(() => work.Apply(one, true), "multiple views refused");
                second.Close();
                work.Window.Native.Activate();
                var accepted = work.Apply(one, true);
                Check(accepted.Verification != null && copy.Saved && copy.Paragraphs[1].Range.Text == "A new result.\r",
                    "accept one insertion, save and verify");
                Refused(() => work.Apply(one, true), "stale action refused");
                var two = work.Read(1);
                Check(two.Ready && !two.Insert && two.Text == "this ", "unique deletion identified " + two.Message);
                var rejected = work.Apply(two, false);
                Check(rejected.Parent == accepted.Id && copy.Saved && copy.Paragraphs[2].Range.Text == "Keep this word.\r",
                    "reject one deletion, save and verify");
                int skipped;
                var events = history.List(out skipped);
                Check(skipped == 0 && events.Count == 3 && events.All(e => File.Exists(history.Resolve(e.Drafts[0]))),
                    "original and two saved outcomes remain available");
                Check(Analysis.FileHash(input) == original && source.Saved && copy.TrackRevisions &&
                    copy.Revisions.Count == source.Revisions.Count - 2, "source unchanged, unrelated revisions retained");
                copy.Range(0, 0).Text = "Edited ";
                Refused(() => work.Read(1), "unsaved manual edit stops session");
                copy.Save();
                Refused(() => work.Read(1), "saved manual edit invalidates session");
                Save(copy, Path.Combine(dir, "副本另存.docx"));
                Refused(() => work.Read(1), "Save As never transfers session");
                ((Word._Document)copy).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                copy = null;
                source.Activate();
                var uiCopy = WordWork.Create(view, input, Path.Combine(dir, "按钮副本.docx"), history);
                copy = uiCopy.Window.Native.Document;
                using (var pane = new ReviewPane(cli, uiCopy.Window, dir))
                {
                    pane.AttachCopy(uiCopy);
                    Drain(pane);
                    Check(((DockPanel)pane.View.FindName("WorkBar")).Visibility == Visibility.Visible, "work banner on the copy");
                    ReviewPane.TestNativePanel(pane, uiCopy, Check);
                    pane.ObserveCurrent();
                    Drain(pane);
                    Check(copy.Saved && copy.Revisions.Count == source.Revisions.Count - 2 && Analysis.FileHash(input) == original,
                        "UI actions saved only the work file");
                }
            }
            finally
            {
                if (copy != null) ((Word._Document)copy).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                if (source != null) ((Word._Document)source).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
            }
        }

        private static void TestSuggestions(Word.Application app, string dir, string cli)
        {
            string basis = Path.Combine(dir, "建议基准.docx");
            string input = Path.Combine(dir, "选择.json");
            string output = Path.Combine(dir, "建议结果.docx");
            Word.Document doc = null, result = null;
            try
            {
                doc = app.Documents.Add(Visible:true);
                doc.TrackRevisions = false;
                doc.Content.Text = "The rate was calculated at 298 K.\rAdditional content.";
                doc.Range(13,23).Italic = -1;
                Save(doc, basis);
                string hash = Analysis.FileHash(basis);
                File.WriteAllText(input, new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(new {
                    schemaVersion = "docx-diff.suggestions/1", baseSha256 = hash, author = "示例助手",
                    protectedRanges = new[] { new { paragraph=1, start=27, original="298 K" } },
                    suggestions = new[] {
                        new { id="word", paragraph=1, start=13, original="calculated", replacement="evaluated", reason="措辞" },
                        new { id="number", paragraph=1, start=27, original="298", replacement="300", reason="数值" }
                    }
                }));
                var proposals = new ProposalFile(cli, basis, input, null);
                var preview = proposals.Preview();
                Check(preview.items[0].eligible && !preview.items[1].eligible, "Word-saved basis and protected number");
                var record = proposals.Apply(preview, new[] { "word" }, output, null);
                result = app.Documents.Open(FileName:output, ReadOnly:true, AddToRecentFiles:false,
                    ConfirmConversions:false, Visible:true, OpenAndRepair:false);
                Check(result.Paragraphs[1].Range.Text == "The rate was evaluated at 298 K.\r" &&
                    result.Range(13,22).Italic == -1, "Word reads suggested wording, italic and original temperature");
                Check(result.Revisions.Count == 0 && Analysis.FileHash(output) == record.Drafts.Last().Hash,
                    "no spurious revisions or changed file on open");
                Check(doc.Saved && Analysis.FileHash(basis) == hash && doc.Range(13,23).Text == "calculated",
                    "open baseline untouched by structured suggestions");
            }
            finally
            {
                if (result != null) ((Word._Document)result).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                if (doc != null) ((Word._Document)doc).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
            }
        }

        private static void TestLinkedText(Word.Application app, string dir)
        {
            const string caption = "See Fig.\u00a01 for the updated rate.";
            const string after = "Text following two references.";
            Word.Document doc = null;
            try
            {
                doc = app.Documents.Add(Visible: true);
                doc.TrackRevisions = false;
                doc.Content.Text = "Source link\r" + caption + "\r" + after;
                doc.Bookmarks.Add("source", doc.Range(0, 6));
                doc.Hyperlinks.Add(doc.Range(16, 22), Address: "", SubAddress: "source");
                doc.Hyperlinks.Add(doc.Range(7, 11), Address: "", SubAddress: "source");
                Save(doc, Path.Combine(dir, "段内链接.docx"));
                var view = doc.Windows[1];
                var bound = new WordHost.BoundWindow(view);
                string line = caption.Replace('\u00a0', ' ');
                var target = Target.Paragraph("body/p[0002]", line, line.IndexOf("updated", StringComparison.Ordinal), 7);
                Check(doc.Content.End > doc.Content.Text.Length && bound.Select(target) &&
                    view.Selection.Text == "updated", "select exact plain text after a hyperlink on the same line");
                Check(!bound.Select(Target.Paragraph("body/p[0002]", line, 5, 2)) &&
                    view.Selection.Text == "updated", "do not select inside a hyperlink result");
                Check(!bound.Select(Target.Paragraph("body/p[0002]", line, 2, 11)) &&
                    view.Selection.Text == "updated", "do not cross a hyperlink");
                Check(bound.Select(Target.Paragraph("body/p[0003]", after)) && view.Selection.Text == after &&
                    doc.Saved, "position after earlier fields preserves the document");
            }
            finally
            {
                if (doc != null) ((Word._Document)doc).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
            }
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
                TestLinkedText(app, dir);
                TestWork(app, dir, cli);
                TestSuggestions(app, dir, cli);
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
