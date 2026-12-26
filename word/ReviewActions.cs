using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace DocxDiff.WordReview
{
    internal sealed partial class ReviewPane
    {
        private void Status(string text, bool error = false)
        {
            message.ForeColor = error ? System.Drawing.Color.Maroon : System.Drawing.SystemColors.ControlText;
            message.Text = text.Length > 180 ? text.Substring(0, 180) + "…" : text;
            tips.SetToolTip(message, text);
        }

        private void Failed(Exception error)
        {
            ResetReport();
            Status(error.Message, true);
        }

        // Always marshal completion through this pane's HWND. Background work
        // never retains the Word window or tries to select a COM range.
        private void Background<T>(Func<CancellationToken, T> worker, Action<T> finish)
        {
            var source = new CancellationTokenSource();
            work = source;
            setup.Enabled = review.Enabled = notices.Enabled = example.Enabled = false;
            run.Text = "取消";
            Task.Run(() => worker(source.Token), source.Token).ContinueWith(task => {
                var error = task.Exception == null ? null : task.Exception.GetBaseException();
                try
                {
                    BeginInvoke((Action)delegate {
                        work = null;
                        run.Text = "开始分析";
                        setup.Enabled = notices.Enabled = example.Enabled = true;
                        try
                        {
                            if (source.IsCancellationRequested || task.IsCanceled) Status("操作已取消。");
                            else if (error != null) Failed(error);
                            else finish(task.Result);
                        }
                        catch (Exception ex) { Failed(ex); }
                        finally
                        {
                            source.Dispose();
                            review.Enabled = report != null;
                        }
                    });
                }
                catch (InvalidOperationException) { source.Dispose(); } // Pane/window was closed.
            }, TaskScheduler.Default);
        }

        private void CheckWindow(Analysis request)
        {
            if (window != null && !String.Equals(window.SavedPath(), request.Paths.Last(), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("当前窗口或文件已切换。");
        }

        internal void Analyze()
        {
            if (Busy) return;
            ResetReport();
            try
            {
                if (window != null)
                {
                    paths[2] = window.SavedPath();
                    files[2].Text = files[2].AccessibleName + "　" + Path.GetFileName(paths[2]);
                    tips.SetToolTip(files[2], paths[2]);
                }
                string[] inputs = Current == Mode.Pair ? new[] { paths[0], paths[2] } :
                    Current == Mode.Verify ? paths.ToArray() : new[] { paths[2] };
                var request = new Analysis(cli, Current, inputs);
                Status("正在分析磁盘副本…");
                Background(request.Run, value => {
                    CheckWindow(request);
                    analysis = request;
                    report = value;
                    store = new SeenStore(progressRoot, report);
                    marked = store.Load();
                    notices.Visible = report.Notice.Length > 0;
                    Status(report.RevisionMarks > 0 ? "当前稿还含修订。请查看提示并在 Word 内手工核对。" :
                        report.Notice.Length > 0 ? "分析完成，请查看提取提示。" : "已读取保存版本。修改后请保存并重新分析。");
                    Filter();
                });
            }
            catch (Exception ex) { Failed(ex); }
        }

        private void Act(bool navigate)
        {
            if (Busy || report == null || Selected == null) return;
            var card = Selected;
            if (navigate && (card.Target == null || window == null)) return;
            try
            {
                var request = analysis;
                var hashes = report.Hashes;
                CheckWindow(request);
                Status("正在核对保存版本…");
                Background(cancel => { request.CheckSources(hashes, cancel); return request; }, checkedRequest => {
                    CheckWindow(checkedRequest);
                    if (navigate)
                    {
                        Status(window.Select(card.Target) ? "已定位正文，未改动文件。" : "原文不唯一或范围不符，请手工定位。");
                        return;
                    }
                    bool add = !marked.Contains(card.Id);
                    marked = store.Set(card.Id, add);
                    Status(add ? "已记为看过，未更改采纳结果。" : "已移除这项的已看标记。");
                    Filter();
                });
            }
            catch (Exception ex) { Failed(ex); }
        }

        private void Filter()
        {
            int index = list.SelectedIndex;
            var selected = Selected;
            string term = query.Text.Trim();
            list.BeginUpdate();
            try
            {
                list.Items.Clear();
                shown = report == null ? new List<Card>() : report.Cards.Where(c =>
                    c.Matches(term, risks.Checked, unread.Checked, marked)).ToList();
                foreach (var card in shown)
                    list.Items.Add((marked.Contains(card.Id) ? "✓ " : "   ") + (card.Risk ? "⚠ " : "") +
                        card.Title + "   " + card.Place + (String.IsNullOrEmpty(card.Section) ? "" : "   " + card.Section));
                int keep = shown.IndexOf(selected);
                if (shown.Count > 0) list.SelectedIndex = keep >= 0 ? keep : Math.Min(Math.Max(index, 0), shown.Count - 1);
            }
            finally { list.EndUpdate(); }
            counts.Text = report == null ? "" : String.Format("{0} / {1}　风险 {2}　已看 {3}",
                shown.Count, report.Cards.Count, report.Cards.Count(c => c.Risk), marked.Count);
            Display();
        }

        private void Display()
        {
            var card = Selected;
            previous.Enabled = list.SelectedIndex > 0;
            next.Enabled = card != null && list.SelectedIndex < shown.Count - 1;
            seen.Enabled = card != null;
            seen.Text = card != null && marked.Contains(card.Id) ? "取消已看" : "标记已看";
            locate.Enabled = card != null && card.Target != null && window != null;
            if (card == null)
            {
                heading.Visible = false;
                detail.Text = report == null ? "" : report.Cards.Count == 0 ?
                    "当前视图没有可列出的改动。" : "没有符合筛选条件的项目。";
                return;
            }
            heading.Visible = true;
            heading.BackColor = card.Risk && !SystemInformation.HighContrast ? System.Drawing.Color.SaddleBrown : Accent;
            heading.ForeColor = System.Drawing.SystemColors.HighlightText;
            heading.Text = card.Title + "    " + card.Place + (window != null && card.Target == null ? "  ·  请手工定位" : "");
            tips.SetToolTip(heading, card.Id + "  ·  " + card.Location);
            detail.Text = (String.IsNullOrEmpty(card.Section) ? "" : card.Section + "\r\n\r\n") + card.Details;
            detail.Select(0, 0);
            detail.ScrollToCaret();
        }

        private void MoveBy(int step)
        {
            int i = list.SelectedIndex + step;
            if (!Busy && i >= 0 && i < shown.Count) list.SelectedIndex = i;
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.F8) { MoveBy(1); return true; }
            if (keyData == (Keys.Shift | Keys.F8)) { MoveBy(-1); return true; }
            if (keyData == (Keys.Control | Keys.Enter)) { Act(false); return true; }
            if (keyData == (Keys.Control | Keys.F) && review.Enabled) { query.Focus(); query.SelectAll(); return true; }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }
}
