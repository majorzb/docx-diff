using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Markup;
using Microsoft.Win32;

namespace DocxDiff.WordReview
{
    internal sealed partial class ReviewPane
    {
        private static string[] Roles(Mode mode)
        {
            return mode == Mode.Pair ? new[] { "基准稿", "当前稿" } :
                mode == Mode.Verify ? new[] { "基准稿", "建议稿", "结果稿" } : new[] { "修订稿" };
        }

        private void Tool(int index, Action action)
        {
            var item = (MenuItem)Find<Button>("Tools").ContextMenu.Items[index];
            item.Visibility = Visibility.Visible;
            item.Click += delegate {
                if (disposed || Busy || replay != null) return;
                try { action(); }
                catch (Exception ex) { Status(ex.GetBaseException().Message); }
            };
        }

        // History has its own read-only reader. Never connect archived text
        // to a live Word window or load today's choices over recorded ones.
        private void LoadReplay()
        {
            if (!report.Hashes.SequenceEqual(replay.Drafts.Select(d => d.Hash)))
                throw new InvalidDataException("版本摘要不符，已停止回看。");
            marked.Clear();
            intents.Clear();
            if (replay.ReportKey == report.Key)
            {
                var valid = new HashSet<string>(report.Cards.Select(c => c.Id));
                marked = new HashSet<string>((replay.Seen ?? new string[0]).Where(valid.Contains));
                if (replay.Intentions != null)
                    foreach (var choice in replay.Intentions)
                        if (valid.Contains(choice.Key) && (choice.Value == "Keep" || choice.Value == "Drop"))
                            intents[choice.Key] = choice.Value == "Keep" ? Intent.Keep : Intent.Drop;
                Status("历史回看  ·  仅显示记录时的进度和意向。");
            }
            else Status(replay.ReportKey == null ? (replay.Action == null ? "历史回看  ·  已核对文稿快照。" :
                "已核对文件摘要  ·  " + replay.Action + "。") :
                "本次报告与记录时不同，已隐藏当时的进度和意向。");
        }

        private void OpenTimeline()
        {
            var timeline = new Timeline(this);
            timeline.Open();
        }

        private static SaveFileDialog NewFile(string title, string name)
        {
            return new SaveFileDialog { Filter = "Word 文档 (*.docx)|*.docx", Title = title,
                DefaultExt = ".docx", FileName = name, RestoreDirectory = true, CheckPathExists = true,
                OverwritePrompt = false, AddExtension = true };
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr handle, uint flags);

        private static Window Dialog(FrameworkElement owner, string title, FrameworkElement content,
            int width, int height, int minWidth = 680, int minHeight = 450)
        {
            var dialog = new Window { Content = content, Title = title + "  ·  docx-diff", ShowInTaskbar = false,
                Width = Math.Min(width, SystemParameters.WorkArea.Width),
                Height = Math.Min(height, SystemParameters.WorkArea.Height),
                MinWidth = Math.Min(minWidth, SystemParameters.WorkArea.Width),
                MinHeight = Math.Min(minHeight, SystemParameters.WorkArea.Height),
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            var managed = Window.GetWindow(owner);
            if (managed != null) dialog.Owner = managed;
            else
            {
                var source = PresentationSource.FromVisual(owner) as HwndSource;
                if (source != null) new WindowInteropHelper(dialog).Owner = GetAncestor(source.Handle, 2);
                else dialog.WindowStartupLocation = WindowStartupLocation.CenterScreen;
            }
            return dialog;
        }

        // A reusable modal surface. The CLI runs off the UI thread. Only the
        // dispatcher handles Word bindings and opening/closing child windows.
        private class Sheet
        {
            internal readonly Grid Body;
            internal readonly Window Host;
            protected readonly ReviewPane Owner;
            protected bool Running;

            protected Sheet(ReviewPane owner, string name, string title, int width, int height, int min = 680)
            {
                Owner = owner;
                using (var resource = typeof(ReviewPane).Assembly.GetManifestResourceStream(name + ".xaml"))
                    Body = (Grid)XamlReader.Load(resource);
                Body.Resources.MergedDictionaries.Add(owner.View.Resources);
                Host = Dialog(owner.View, title, Body, width, height, min);
                Host.Closing += (s,e) => { if (Running) e.Cancel = true; };
            }

            internal T At<T>(string name) where T : FrameworkElement { return (T)Body.FindName(name); }
            protected void Set(string name, string text) { At<TextBlock>(name).Text = text; }
            protected void Visible(string name, bool on) { At<FrameworkElement>(name).Visibility = on ? Visibility.Visible : Visibility.Collapsed; }
            protected void Click(string name, Action run)
            {
                At<Button>(name).Click += delegate {
                    if (Running) return;
                    try { run(); }
                    catch (Exception ex) { Set("Status", ex.GetBaseException().Message); }
                };
            }

            internal bool IsRunning { get { return Running; } }

            protected void Run<T>(string status, Func<T> task, Action<T> done)
            {
                if (Running) return;
                Running = true;
                Body.IsEnabled = false;
                Set("Status", status);
                var dispatcher = Body.Dispatcher;
                Task.Run(task).ContinueWith(t => {
                    var failure = t.Exception;
                    dispatcher.BeginInvoke(new Action(delegate {
                        try
                        {
                            if (failure != null) Set("Status", failure.GetBaseException().Message);
                            else if (!Owner.disposed) done(t.Result);
                        }
                        catch (Exception ex) { Set("Status", ex.Message); }
                        finally { Running = false; Body.IsEnabled = true; }
                    }));
                }, TaskScheduler.Default);
            }

            protected void ShowReport(Round item, string[] files, string title)
            {
                using (var pane = new ReviewPane(Owner.cli, null, Owner.progressRoot))
                {
                    pane.replay = item;
                    pane.SetInputs(files.Length == 3 ? Mode.Verify : files.Length == 2 ? Mode.Pair : Mode.Revisions,
                        files.Length > 1 ? files[0] : null, files.Length == 3 ? files[1] : null, files.Last());
                    var viewer = Dialog(Body, title, pane.View, 1050, 770, 340);
                    viewer.Loaded += delegate { pane.Analyze(); };
                    viewer.ShowDialog();
                }
            }

            internal void Open()
            {
                Owner.inDialog = true;
                try { Host.ShowDialog(); }
                finally { Owner.inDialog = false; }
            }
        }

        private sealed class Timeline : Sheet
        {
            private readonly History history;
            private readonly ListBox rounds;
            private readonly ListBox drafts;
            private List<Round> entries;
            private StoredDraft first;
            private string[] sources;
            private bool archiveReport, currentWindow;
            private int skipped;

            internal Timeline(ReviewPane owner) : base(owner, "Timeline", "版本时间线", 890, 730, 700)
            {
                history = owner.history;
                rounds = At<ListBox>("Rounds");
                drafts = At<ListBox>("Drafts");
                At<TextBlock>("Status").ToolTip = history.Root;
                At<TextBox>("Search").TextChanged += delegate { FilterEntries(); };
                rounds.SelectionChanged += delegate { ShowRound(); };
                drafts.SelectionChanged += delegate { ShowDraft(); };
                Click("Archive", Begin);
                Click("Pick", Pick);
                Click("Cancel", () => Form(false));
                Click("Save", Save);
                Click("Parent", () => Select(Selected.Parent));
                Click("First", () => { first = Draft; ShowDraft(); });
                Click("Restore", Restore);
                Click("Compare", () => ViewRound(new Round { Mode = "Pair", Label = "比较版本",
                    Drafts = new[] { first, Draft } }));
                Click("ReviewRound", () => ViewRound(Selected));
                Reload(null);
            }

            private Round Selected { get { return rounds.SelectedItem as Round; } }
            private StoredDraft Draft { get { return drafts.SelectedItem as StoredDraft; } }
            private string Field(string name) { return At<TextBox>(name).Text.Trim(); }

            private void Reload(string id)
            {
                entries = history.List(out skipped);
                At<TextBox>("Search").Clear();
                FilterEntries();
                if (id != null) Select(id);
                Set("Status", (skipped > 0 ? "有 " + skipped + " 条无效记录未显示。  " : "") +
                    (id == null ? "只在本机保存。回看时会核对原始快照，恢复时会新建文件。" : "已保存本轮及完整文稿。"));
            }

            private void Select(string id)
            {
                At<TextBox>("Search").Clear();
                var record = entries.FirstOrDefault(x => x.Id == id);
                if (record == null) throw new InvalidDataException("找不到关联版本。");
                rounds.SelectedItem = record;
                rounds.ScrollIntoView(record);
            }

            private void FilterEntries()
            {
                string term = Field("Search");
                Visible("Hint", At<TextBox>("Search").Text.Length == 0);
                rounds.ItemsSource = entries.Where(r => (r.Caption + " " + r.Note + " " + r.Contributor + " " +
                    r.RevisionAuthor + " " + r.SuggestedBy + " " + String.Join(" ", r.Drafts.Select(d => d.Name)))
                    .IndexOf(term, StringComparison.CurrentCultureIgnoreCase) >= 0).ToList();
                Set("Count", "版本记录  " + rounds.Items.Count);
                if (rounds.Items.Count > 0) rounds.SelectedIndex = 0;
                ShowRound();
            }

            private void ShowRound()
            {
                var item = Selected;
                Visible("Empty", item == null);
                Visible("Details", item != null);
                if (item == null)
                {
                    Set("EmptyNote", entries.Count == 0 ?
                        "点“记录版本”保存一份文稿或当前审阅的所有稿件。之后可以回看、比较任意两份稿件，或恢复一份可编辑的副本。" :
                        "没有符合条件的版本，请尝试其他关键词。");
                    return;
                }
                Set("Date", new DateTime(item.UtcTicks, DateTimeKind.Utc).ToLocalTime().ToString("yyyy 年 M 月 d 日   HH:mm:ss"));
                Set("Name", item.Caption);
                var info = new List<string>();
                if (!String.IsNullOrEmpty(item.Contributor)) info.Add("提交者    " + item.Contributor);
                if (!String.IsNullOrEmpty(item.RevisionAuthor)) info.Add("修订作者    " + item.RevisionAuthor);
                if (!String.IsNullOrEmpty(item.SuggestedBy)) info.Add("建议者    " + item.SuggestedBy);
                if (item.Seen != null) info.Add("当时已看 " + item.Seen.Length + " 项");
                if (item.Intentions != null && item.Intentions.Count > 0)
                    info.Add("当时意向    " + item.Intentions.Count(p => p.Value == "Keep") + " 项拟采纳    " +
                        item.Intentions.Count(p => p.Value == "Drop") + " 项拟放弃");
                if (!String.IsNullOrEmpty(item.Action)) info.Add("实际操作    " + item.Action);
                if (!String.IsNullOrEmpty(item.Verification)) info.Add("保存后核对    " + item.Verification);
                if (!String.IsNullOrEmpty(item.Note)) info.Add(item.Note);
                Set("Info", String.Join("\n", info));
                Visible("Info", info.Count > 0);
                Visible("Parent", !String.IsNullOrEmpty(item.Parent));
                At<Button>("ReviewRound").Content = item.Drafts.Length > 1 ? "回看本轮" : "查看稿内修订";
                drafts.ItemsSource = item.Drafts;
                drafts.SelectedIndex = item.Drafts.Length - 1;
                At<ScrollViewer>("Details").ScrollToTop();
            }

            private void ShowDraft()
            {
                if (Draft == null) return;
                Set("Fingerprint", "SHA-256    " + Draft.Hash.Substring(0, 16) + "…");
                At<TextBlock>("Fingerprint").ToolTip = Draft.Hash;
                Set("CompareFrom", first == null ? "先设定基准，再从时间线选择另一份稿件。" :
                    "基准    " + first.Name + "  ·  " + first.Hash.Substring(0, 8) + "\n当前    " + Draft.Name);
                At<Button>("Compare").IsEnabled = first != null && first != Draft;
            }

            private void Form(bool show)
            {
                Visible("Browse", !show);
                Visible("Form", show);
                Visible("Archive", !show);
                Set("Status", show ? "命名后点“记录到本机”。相同内容只存一份快照。" : "版本库    " + history.Root);
            }

            private void Begin()
            {
                archiveReport = Owner.report != null && !Owner.stale;
                currentWindow = Owner.window != null;
                if (currentWindow) Owner.window.SavedPath();
                if (archiveReport)
                {
                    Owner.CheckWindow(Owner.analysis);
                    sources = Owner.analysis.Paths.ToArray();
                }
                else if (currentWindow) sources = new[] { Owner.window.SavedPath() };
                else if (Owner.paths[2] != null) sources = new[] { Owner.paths[2] };
                else sources = new string[0];
                At<TextBox>("Contributor").Clear();
                At<TextBox>("Note").Clear();
                var link = At<CheckBox>("Link");
                link.IsChecked = false;
                Visible("Link", Selected != null);
                if (Selected != null) link.Content = "关联上一版    " + Selected.Label;
                Describe();
                Form(true);
            }

            private void Describe()
            {
                Set("Sources", sources.Length == 0 ? "请先选择文稿" : String.Join("\n", sources.Select(Path.GetFileName)) +
                    (archiveReport ? "\n含本轮已看进度和意向" : ""));
                At<Button>("Save").IsEnabled = sources.Length != 0;
                At<TextBox>("Project").Text = sources.Length == 0 ? "" : Path.GetFileNameWithoutExtension(sources[0]);
                At<TextBox>("Label").Text = archiveReport ? Owner.modes[(int)Owner.Current].Content.ToString() : "保存版本";
            }

            private void Pick()
            {
                var picker = new OpenFileDialog { Filter = "Word 文档 (*.docx)|*.docx", CheckFileExists = true };
                if (picker.ShowDialog(Host) != true) return;
                sources = new[] { picker.FileName };
                archiveReport = currentWindow = false;
                Describe();
            }

            private void Save()
            {
                if (sources.Length == 0 || Field("Project").Length == 0 || Field("Label").Length == 0)
                    throw new InvalidOperationException("请选择文稿并填写文稿名称和版本名称。");
                if (currentWindow && !String.Equals(Owner.window.SavedPath(), sources.Last(), StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("当前窗口已切换，请重新选择。");
                var item = new Round { Project = Field("Project"), Label = Field("Label"), Note = Field("Note"),
                    Parent = At<CheckBox>("Link").IsChecked == true && Selected != null ? Selected.Id : null,
                    Contributor = Field("Contributor") };
                string[] hashes = null;
                var roles = new[] { "文稿" };
                if (archiveReport)
                {
                    if (Owner.stale || Owner.report == null || !sources.SequenceEqual(Owner.analysis.Paths))
                        throw new InvalidOperationException("本轮审阅已变化，请刷新后重新记录。");
                    item.ReportKey = Owner.report.Key;
                    item.Mode = Owner.Current.ToString();
                    item.Seen = Owner.marked.OrderBy(s => s).ToArray();
                    item.Intentions = Owner.intents.ToDictionary(p => p.Key, p => p.Value.ToString());
                    hashes = Owner.report.Hashes.ToArray();
                    roles = Roles(Owner.Current);
                }
                Run("正在核对并保存完整文稿…", () => history.Capture(item, sources, roles, hashes, CancellationToken.None),
                    result => { Form(false); Reload(result.Id); });
            }

            private void Restore()
            {
                var draft = Draft;
                var save = NewFile("恢复为新文件", Path.GetFileNameWithoutExtension(draft.Name) + " - 恢复.docx");
                if (save.ShowDialog(Host) != true) return;
                var path = save.FileName;
                Run("正在核对快照…", () => { history.Restore(draft, path); return path; },
                    file => Set("Status", "已恢复副本    " + file));
            }

            private void ViewRound(Round item)
            {
                Run("正在核对快照…", () => item.Drafts.Select(history.Resolve).ToArray(), files => {
                    Set("Status", "已核对版本摘要。回看不改变当前文稿。");
                    ShowReport(item, files, item.Label + "  ·  历史回看");
                });
            }
        }
    }
}
