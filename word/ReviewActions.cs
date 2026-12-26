using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace DocxDiff.WordReview
{
    internal sealed partial class ReviewPane
    {
        private void Status(string text)
        {
            Show("Banner", !String.IsNullOrEmpty(text));
            Show("Cancel", Busy);
            Text("Message", text.Length > 180 ? text.Substring(0, 180) + "…" : text);
            Find<TextBlock>("Message").ToolTip = text;
        }

        private void Failed(Exception error)
        {
            ResetReport();
            Status(error.Message);
        }

        private void Enable(bool enabled)
        {
            foreach (var part in new[] { "Setup", "Workspace", "Top", "WorkBar" })
                Find<FrameworkElement>(part).IsEnabled = enabled;
        }

        // The worker only receives paths or immutable hashes. Always return
        // to this dispatcher before touching Word or any visual element.
        private void Background<T>(string message, Func<CancellationToken, T> worker, Action<T> finish)
        {
            var source = new CancellationTokenSource();
            work = source;
            Enable(false);
            Status(message);
            var dispatcher = View.Dispatcher;
            Task.Run(() => worker(source.Token), source.Token).ContinueWith(task => {
                var error = task.Exception == null ? null : task.Exception.GetBaseException();
                dispatcher.BeginInvoke(DispatcherPriority.Normal, (Action)delegate {
                    work = null;
                    try
                    {
                        if (disposed) return;
                        Enable(true);
                        Status("");
                        if (source.IsCancellationRequested || task.IsCanceled) Status("操作已取消。");
                        else if (error != null) Failed(error);
                        else finish(task.Result);
                    }
                    catch (Exception ex) { Failed(ex); }
                    finally
                    {
                        source.Dispose();
                        if (Finished != null) Finished();
                    }
                });
            }, TaskScheduler.Default);
        }

        private void CheckWindow(Analysis request)
        {
            if (window != null && !String.Equals(window.SavedPath(), request.Paths.Last(), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("当前窗口或文件已切换，请重新分析。");
        }

        // Only poll the visible pane in the active Word window. A timestamp
        // triggers reanalysis but never authorizes an action without hashing.
        internal void ObserveCurrent()
        {
            if (window == null || disposed || Busy || inDialog || report == null) return;
            try
            {
                string path = window.SavedPath();
                if (stale || !String.Equals(path, analysis.Paths.Last(), StringComparison.OrdinalIgnoreCase)
                    || File.GetLastWriteTimeUtc(path) != lastWrite)
                {
                    stale = true;
                    Display(false);
                    Analyze();
                }
            }
            catch (InvalidOperationException error)
            {
                if (stale) return;
                stale = true;
                Status(error.Message + "  当前显示上一次报告，保存后自动更新。");
                Display(false);
            }
            catch (IOException error) { Failed(error); }
            catch (UnauthorizedAccessException error) { Failed(error); }
        }

        internal void Analyze()
        {
            if (Busy) return;
            bool refresh = report != null;
            if (!refresh) ResetReport();
            try
            {
                if (window != null)
                {
                    paths[2] = window.SavedPath();
                    files[2].Content = Path.GetFileName(paths[2]);
                    files[2].ToolTip = paths[2];
                }
                string[] inputs = Current == Mode.Pair ? new[] { paths[0], paths[2] } :
                    Current == Mode.Verify ? paths.ToArray() : new[] { paths[2] };
                var request = new Analysis(cli, Current, inputs);
                var stamp = window == null ? DateTime.MinValue : File.GetLastWriteTimeUtc(paths[2]);
                Background("正在分析已保存的文稿…", request.Run, value => {
                    CheckWindow(request);
                    if (window != null && File.GetLastWriteTimeUtc(request.Paths.Last()) != stamp)
                        throw new InvalidDataException("分析过程中文稿已重新保存，请再次分析。");
                    if (refresh && report.Key != value.Key) ResetReport();
                    stale = false;
                    lastWrite = stamp;
                    analysis = request;
                    report = value;
                    if (replay != null) LoadReplay();
                    else
                    {
                        store = new SeenStore(progressRoot, report);
                        marked = store.Load();
                        intents = store.LoadIntents();
                    }
                    if (replay == null && report.RevisionMarks > 0)
                        Status("当前稿有 " + report.RevisionMarks + " 个修订标记，请在 Word 中核对。");
                    Filter();
                    Layout();
                });
            }
            catch (Exception ex) { Failed(ex); }
        }

        private Intent Choice(Card card)
        {
            Intent result;
            return card != null && intents.TryGetValue(card.Id, out result) ? result : Intent.None;
        }

        private void ChooseIntent(Intent choice)
        {
            Act(false, choice == Choice(Selected) ? Intent.None : choice);
        }

        private void Act(bool navigate, Intent? intent = null)
        {
            if (Busy || stale || report == null || Selected == null || replay != null) return;
            var card = Selected;
            if (navigate && (card.Target == null || window == null)) return;
            try
            {
                var request = analysis;
                var hashes = report.Hashes;
                CheckWindow(request);
                Background("正在核对保存版本…", cancel => { request.CheckSources(hashes, cancel); return request; },
                    checkedRequest => {
                        CheckWindow(checkedRequest);
                        if (navigate)
                        {
                            if (!window.Select(card.Target)) Status("原文不唯一或范围不符，请手工定位。");
                            return;
                        }
                        if (intent.HasValue) intents = store.SetIntent(card.Id, intent.Value);
                        else marked = store.Set(card.Id, !marked.Contains(card.Id));
                        Filter();
                    });
            }
            catch (Exception ex) { Failed(ex); }
        }

        private void UpdateProgress()
        {
            var width = Find<Grid>("Progress").ActualWidth;
            Find<Border>("Fill").Width = report == null || report.Cards.Count == 0 ? 0 :
                width * marked.Count / report.Cards.Count;
        }

        private void Filter()
        {
            if (report == null) return;
            int index = list.SelectedIndex;
            var selected = Selected;
            string term = query.Text.Trim();
            filtering = true;
            try
            {
                shown = report.Cards.Where(c => c.Matches(term, risks.IsChecked == true,
                    unread.IsChecked == true, marked)).ToList();
                list.ItemsSource = shown.Select(c => new IndexRow(c, marked.Contains(c.Id), Choice(c))).ToList();
                int keep = shown.IndexOf(selected);
                if (shown.Count > 0) list.SelectedIndex = keep >= 0 ? keep : Math.Min(Math.Max(index, 0), shown.Count - 1);
                if (Selected != null) list.ScrollIntoView(list.SelectedItem);
            }
            finally { filtering = false; }
            Text("Total", "审阅项  " + shown.Count);
            Text("ProgressText", "已看 " + marked.Count + " / " + report.Cards.Count);
            Text("NoRows", shown.Count > 0 ? "" : report.Cards.Count == 0 ? "没有发现改动" : "没有匹配的审阅项");
            risks.Content = "仅风险  " + report.Cards.Count(c => c.Risk);
            unread.Content = "仅未看  " + (report.Cards.Count - marked.Count);
            UpdateProgress();
            Display();
        }

        private void MoveBy(int step)
        {
            int i = list.SelectedIndex + step;
            if (Busy || i < 0 || i >= shown.Count) return;
            list.SelectedIndex = i;
            list.ScrollIntoView(list.SelectedItem);
            if (narrow && showIndex) SetIndex(false);
        }
    }
}
