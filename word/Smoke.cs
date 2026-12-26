using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace DocxDiff.WordReview
{
    // Compiled only into Smoke.exe. No Office reference and no visible window.
    internal sealed partial class ReviewPane
    {
        private sealed class FakeWindow : IWindow
        {
            private readonly int thread = Thread.CurrentThread.ManagedThreadId;
            public string Path;
            public string Body;
            public bool Saved = true;
            public int Selections;

            public string SavedPath()
            {
                Assert(thread == Thread.CurrentThread.ManagedThreadId, "COM callback left UI thread");
                if (!Saved) throw new InvalidOperationException("未保存");
                return Path;
            }

            public bool Select(Target target)
            {
                SavedPath();
                if (target.Locate(Body) < 0) return false;
                Selections++;
                return true;
            }
        }

        private static int checks;
        private static void Assert(bool ok, string reason)
        {
            if (!ok) throw new InvalidOperationException(reason);
            checks++;
        }

        private static void Reject<T>(Action action) where T : Exception
        {
            try { action(); }
            catch (T) { checks++; return; }
            throw new InvalidOperationException("Expected " + typeof(T).Name);
        }

        private void Drain()
        {
            var watch = Stopwatch.StartNew();
            while (Busy && watch.Elapsed.TotalSeconds < 40)
            {
                Application.DoEvents();
                Thread.Sleep(10);
            }
            Assert(!Busy, "UI callback timed out");
        }

        private static string Document(string template, string folder, string name, string xml)
        {
            string file = Path.Combine(folder, name + ".docx");
            File.Copy(template, file);
            using (var zip = ZipFile.Open(file, ZipArchiveMode.Update))
            {
                zip.GetEntry("word/document.xml").Delete();
                using (var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open(), new UTF8Encoding(false)))
                    writer.Write("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" +
                        xml + "</w:body></w:document>");
            }
            return file;
        }

        private static string Para(string word, int value, bool italic)
        {
            return "<w:p><w:r>" + (italic ? "<w:rPr><w:i/></w:rPr>" : "") + "<w:t>" + word +
                "</w:t></w:r><w:r><w:t xml:space=\"preserve\"> at " + value + " K.</w:t></w:r></w:p>";
        }

        private static void TestLocation()
        {
            const string p = "body/p[0001]";
            var target = Target.Paragraph(p, "中文😀");
            Assert(target.Locate("第一段\r中文😀\r") == 4, "Unicode paragraph");
            Assert(target.Locate("中文😀\r中文😀\r") == -1, "Repeated paragraph");
            Assert(target.Locate("xx中文😀\r") == -1, "Suffix match");
            Assert(target.Locate("中文😀尾\r") == -1, "Prefix match");
            Assert(Target.Paragraph("header[0001]/p[0001]", "a") == null, "Header navigation");
            Assert(Target.Paragraph("body/t[0001]/r[0001]/c[0001]/p[0001]", "a") == null, "Table navigation");
            Assert(Target.Paragraph(p, "a\a") == null && Target.Paragraph(p, null) == null, "Controls/deletion");
            var part = new ReportData.Evidence { context = "…测量温度为 298 K，实验持续时间为 1 h。…", contextStart = 7, length = 3 };
            var excerpt = Target.Excerpt(p, part);
            Assert(excerpt.Matches(excerpt.Context, "298"), "Excerpt range");
            Assert(!excerpt.Matches(excerpt.Context + "x", "298") && !excerpt.Matches(excerpt.Context, "300"), "Readback");
            part.length = 0;
            Assert(Target.Excerpt(p, part) == null, "Empty span");
        }

        private static void RunSmoke(string cli, string template, string dir)
        {
            TestLocation();
            string basis = Document(template, dir, "稿件 A & B", Para("calculated", 298, true));
            string proposal = Document(template, dir, "改写", Para("evaluated", 300, false));
            string result = Document(template, dir, "结果", Para("evaluated", 298, true) + Para("Control", 4, false));
            string tracked = Document(template, dir, "修订", "<w:p><w:r><w:t>A</w:t></w:r>" +
                "<w:ins w:id=\"1\" w:author=\"Test\"><w:r><w:t xml:space=\"preserve\"> B</w:t></w:r></w:ins></w:p>");
            var cancel = CancellationToken.None;
            var pair = new Analysis(cli, Mode.Pair, basis, proposal);
            var full = pair.Run(cancel);
            Assert(full.Cards.Count == 2 && full.Cards.All(c => c.Risk), "Pair risks");
            Assert(full.Cards.All(c => c.Target != null), "Body navigation");
            Assert(new Analysis(cli, Mode.Pair, result, result).Run(cancel).Cards.Count == 0, "CLI zero exit");
            var revisions = new Analysis(cli, Mode.Revisions, tracked).Run(cancel);
            Assert(revisions.Cards.Count == 1 && revisions.RevisionMarks > 0 && revisions.Cards[0].Target == null, "Revision view");
            Assert(new Analysis(cli, Mode.Verify, basis, proposal, tracked).Run(cancel).Cards.Any(c => c.Pending), "Pending item");
            using (var held = File.Open(proposal, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite))
                Assert(pair.Run(cancel).Key == full.Key, "Open file or unstable progress key");
            pair.CheckSources(full.Hashes, cancel);
            Reject<ArgumentException>(() => new Analysis(cli, Mode.Revisions, template + ".docm"));
            Reject<OperationCanceledException>(() => pair.Run(new CancellationToken(true)));
            Reject<InvalidDataException>(() => Review.Parse("{\"schemaVersion\":\"0\"}", Mode.Verify));
            var corrupt = Path.Combine(dir, "corrupt.docx");
            File.WriteAllText(corrupt, "invalid zip");
            Reject<InvalidDataException>(() => new Analysis(cli, Mode.Pair, basis, corrupt).Run(cancel));
            var left = new SeenStore(dir, full);
            var right = new SeenStore(dir, full);
            var one = full.Cards[0].Id;
            var two = full.Cards[1].Id;
            left.Set(one, true);
            right.Set(two, true);
            Assert(left.Load().SetEquals(new[] { one, two }), "Overlapping windows");
            Assert(left.Set(one, false).SetEquals(new[] { two }), "Undo marker");
            Assert(new SeenStore(dir, revisions).Load().Count == 0, "Cross-report marker");
            Reject<ArgumentException>(() => left.Set("unknown", true));
            Assert(File.ReadAllText(Path.Combine(dir, full.Key + ".txt")).Trim() == two, "Extra persisted data");

            var window = new FakeWindow { Path = result, Body = "evaluated at 298 K.\rControl at 4 K.\r" };
            using (var pane = new ReviewPane(cli, window, dir))
            {
                pane.Size = new Size(390, 780);
                pane.CreateControl();
                pane.SetInputs(Mode.Verify, basis, proposal, null);
                pane.Analyze();
                pane.Drain();
                Assert(pane.report != null && pane.shown.Count == 3, "Triple UI: " + pane.message.Text);
                Assert(pane.heading.Text.Contains("部分采纳") && pane.heading.Text.Contains("第 1 段") &&
                    pane.detail.Text.Contains("298"), "Mixed decisions");
                pane.Act(true);
                pane.Drain();
                Assert(window.Selections == 1, "UI location");
                window.Body += window.Body;
                pane.Act(true);
                pane.Drain();
                Assert(window.Selections == 1, "Repeated text selected");
                pane.Act(false);
                pane.Drain();
                pane.unread.Checked = true;
                Assert(pane.shown.Count == 2, "Unread filter");
                pane.risks.Checked = true;
                Assert(pane.shown.Count == 1 && pane.Selected.Risk, "Risk filter");
                pane.query.Text = "missing";
                Assert(pane.shown.Count == 0 && !pane.seen.Enabled, "Empty results");
                pane.Analyze();
                pane.Drain();
                Assert(pane.marked.Count == 1, "Restore progress");
                window.Saved = false;
                pane.Act(true);
                Assert(pane.report == null && window.Selections == 1, "Unsaved item");
                window.Saved = true;
                pane.Analyze();
                window.Path = proposal;
                pane.Drain();
                Assert(pane.report == null, "Window changed during analysis");
                pane.Analyze();
                pane.Cancel();
                pane.Drain();
                Assert(pane.report == null, "Late cancellation");
            }
            using (var pane = new ReviewPane(cli, null, dir))
            {
                pane.CreateControl();
                if (pane.example.Visible)
                {
                    pane.example.PerformClick();
                    pane.Drain();
                    Assert(pane.shown.Count == 6 && pane.shown.Count(c => c.Risk) == 2, "Packaged example");
                }
                pane.SetInputs(Mode.Verify, basis, proposal, result);
                pane.Analyze();
                pane.Drain();
                Assert(pane.report != null && !pane.locate.Visible, "Standalone preview");
                foreach (int width in new[] { 320, 550 })
                {
                    pane.Size = new Size(width, 770);
                    pane.PerformLayout();
                    Assert(pane.detail.Height > 100 && pane.list.Height > 50 && pane.run.Visible, "Pane layout");
                    using (var image = new Bitmap(width, pane.Height))
                    {
                        pane.DrawToBitmap(image, pane.ClientRectangle);
                        image.Save(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "preview-" + width + ".png"), ImageFormat.Png);
                    }
                }
                File.Copy(basis, proposal, true);
                pane.Act(false);
                pane.Drain();
                Assert(pane.report == null, "Stale marker");
            }
            Reject<InvalidDataException>(() => pair.CheckSources(full.Hashes, cancel));
        }

        [STAThread]
        private static int Main(string[] args)
        {
            string dir = Path.Combine(Path.GetTempPath(), "docx-diff-test-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Control.CheckForIllegalCrossThreadCalls = true;
                RunSmoke(args[0], args[1], dir);
                Console.WriteLine("Windows offline checks passed: " + checks);
                return 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
            finally { Directory.Delete(dir, true); }
        }
    }
}
