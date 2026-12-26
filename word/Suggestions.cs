using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;

namespace DocxDiff.WordReview
{
    internal sealed partial class ReviewPane
    {
        private sealed class Suggestions : Sheet
        {
            private readonly ListBox items;
            private readonly string[] files = new string[3];
            private readonly Button[] buttons;
            private readonly HashSet<string> chosen = new HashSet<string>();
            private bool fromWord;
            private ProposalFile plan;
            private ProposalFile.Report report;

            internal Suggestions(ReviewPane owner) : base(owner, "Suggestions", "AI 建议", 990, 735, 790)
            {
                items = At<ListBox>("Items");
                items.SelectionChanged += delegate { ShowItem(); };
                buttons = new[] { At<Button>("Base"), At<Button>("Proposal"), At<Button>("Guard") };
                for (int i = 0; i < buttons.Length; i++)
                {
                    int index = i;
                    buttons[i].Click += delegate { Pick(index); };
                }
                var folder = Path.GetDirectoryName(owner.examples[0]);
                string sample = Path.Combine(folder, "建议.json");
                string guard = Path.Combine(folder, "保护清单.json");
                Visible("Example", owner.window == null && File.Exists(owner.examples[0]) && File.Exists(sample) && File.Exists(guard));
                Click("Example", delegate {
                    fromWord = false;
                    files[0] = owner.examples[0];
                    files[1] = sample;
                    files[2] = guard;
                    Changed();
                    Preview();
                });
                Click("Clear", delegate { files[2] = null; Changed(); });
                Click("Preview", Preview);
                Click("Export", Export);
                Click("Choose", Toggle);
                Click("Apply", Save);
                if (owner.window != null)
                {
                    files[0] = owner.window.SavedPath();
                    fromWord = true;
                }
                else files[0] = owner.paths[0] ?? owner.paths[2];
                Changed();
            }

            private void CheckWindow()
            {
                if (fromWord && !String.Equals(Owner.window.SavedPath(), files[0], StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("当前 Word 文稿已变化，请重新选择基准稿。");
            }

            private void Changed()
            {
                report = null;
                plan = null;
                At<CheckBox>("History").IsChecked = false;
                chosen.Clear();
                items.ItemsSource = null;
                for (int i = 0; i < files.Length; i++)
                {
                    buttons[i].Content = files[i] == null ? "选择文件…" : Path.GetFileName(files[i]);
                    buttons[i].ToolTip = files[i] ?? buttons[i].Tag;
                }
                Visible("Clear", files[2] != null);
                Visible("Intro", true);
                Visible("Review", false);
                Visible("Actions", false);
                At<Button>("Export").IsEnabled = files[0] != null;
                At<Button>("Preview").IsEnabled = files[0] != null && files[1] != null;
                Set("Status", "仅在本机处理。输出会另存为新文件，原稿保持不变。");
            }

            private void Pick(int index)
            {
                if (Running) return;
                var input = new OpenFileDialog { Filter = index == 0 ? "Word 文档 (*.docx)|*.docx" : "JSON 文件 (*.json)|*.json",
                    Title = "选择" + buttons[index].Tag, CheckFileExists = true, RestoreDirectory = true };
                if (input.ShowDialog(Host) != true) return;
                if (index == 0) fromWord = false;
                files[index] = input.FileName;
                Changed();
            }

            private void Export()
            {
                CheckWindow();
                string source = files[0];
                var dest = new SaveFileDialog { Filter = "JSON 文件 (*.json)|*.json", DefaultExt = ".json",
                    RestoreDirectory = true, OverwritePrompt = false, FileName = Path.GetFileNameWithoutExtension(source) + " - 上下文.json",
                    Title = "导出正文上下文到新文件" };
                if (dest.ShowDialog(Host) != true) return;
                string output = dest.FileName;
                if (File.Exists(output)) throw new IOException("文件已存在，请选择新文件名。");
                if (MessageBox.Show(Host, "文件会包含基准稿中可处理的正文、位置和摘要。确认在本机导出？",
                    "导出上下文", MessageBoxButton.OKCancel, MessageBoxImage.Question, MessageBoxResult.Cancel) != MessageBoxResult.OK) return;
                CheckWindow();
                Run("正在读取基准稿…", () => { ProposalFile.Export(Owner.cli, source, output); return output; },
                    file => Set("Status", "已保存上下文，请在分享前检查正文。    " + file));
            }

            private void Preview()
            {
                CheckWindow();
                Changed();
                var candidate = new ProposalFile(Owner.cli, files[0], files[1], files[2]);
                Run("正在核对版本、原文和保护范围…", candidate.Preview, value => {
                    CheckWindow();
                    plan = candidate;
                    report = value;
                    Visible("Intro", false);
                    Visible("Review", true);
                    Visible("Actions", true);
                    int available = value.items.Count(i => i.eligible);
                    Set("Count", "建议  " + value.items.Length + "     可选  " + available + "     已拦截  " + (value.items.Length - available));
                    Set("Author", value.author + "  ·  " + value.protectedCount + " 处保护范围");
                    At<TextBlock>("Author").ToolTip = value.author + "\n" + value.baseSha256;
                    Set("Status", "只处理单个正文片段内的替换。请核对数值、术语和上下文。");
                    Populate(0);
                });
            }

            private void Populate(int selected)
            {
                items.ItemsSource = report.items.Select(i => new {
                    Title = "第 " + i.edit.paragraph + " 段  ·  " + i.edit.id,
                    Summary = i.edit.original + " → " + (i.edit.replacement.Length == 0 ? "删除" : i.edit.replacement),
                    State = !i.eligible ? "已拦截" : chosen.Contains(i.edit.id) ? "✓ 已选" : i.risk != null ? "需核对" : "待选",
                    Color = !i.eligible ? "#A2492D" : chosen.Contains(i.edit.id) ? "#32674E" : "#706D64"
                }).ToList();
                items.SelectedIndex = selected;
                if (items.SelectedItem != null) items.ScrollIntoView(items.SelectedItem);
                RefreshActions();
            }

            private ProposalFile.Item CurrentItem
            {
                get { return report == null || items.SelectedIndex < 0 ? null : report.items[items.SelectedIndex]; }
            }

            private void ShowItem()
            {
                var row = CurrentItem;
                if (row == null) return;
                var edit = row.edit;
                Set("Title", "第 " + edit.paragraph + " 段");
                Set("Context", row.context);
                int offset = row.context.IndexOf(edit.original, StringComparison.Ordinal);
                if (offset >= 0 && row.context.LastIndexOf(edit.original, StringComparison.Ordinal) == offset)
                {
                    var context = At<TextBlock>("Context");
                    context.Inlines.Clear();
                    context.Inlines.Add(row.context.Substring(0, offset));
                    context.Inlines.Add(new System.Windows.Documents.Run(edit.original) { Background = Clay });
                    context.Inlines.Add(row.context.Substring(offset + edit.original.Length));
                }
                Visible("Context", !String.IsNullOrEmpty(row.context));
                Visible("Warning", row.block != null || row.risk != null);
                Set("Notice", row.block ?? row.risk ?? "");
                Set("Original", edit.original);
                Set("Replacement", edit.replacement.Length == 0 ? "删除所示原文" : edit.replacement);
                Set("Reason", edit.reason);
                var choose = At<Button>("Choose");
                choose.IsEnabled = row.eligible;
                choose.Content = !row.eligible ? "已拦截" : chosen.Contains(edit.id) ? "✓  取消选择" : "选入副本";
                At<ScrollViewer>("Page").ScrollToTop();
            }

            private void Toggle()
            {
                var row = CurrentItem;
                if (row == null || !row.eligible) return;
                if (!chosen.Add(row.edit.id)) chosen.Remove(row.edit.id);
                Populate(items.SelectedIndex);
            }

            private void RefreshActions()
            {
                At<Button>("Apply").IsEnabled = chosen.Count > 0;
                Set("Selected", "已选 " + chosen.Count + " 条建议");
            }

            private void Save()
            {
                if (report == null || chosen.Count == 0) return;
                CheckWindow();
                var ids = report.items.Where(i => chosen.Contains(i.edit.id)).Select(i => i.edit.id).ToArray();
                var save = NewFile("另存建议副本", Path.GetFileNameWithoutExtension(plan.Source) + " - 建议副本.docx");
                if (save.ShowDialog(Host) != true) return;
                string output = save.FileName;
                if (File.Exists(output)) throw new IOException("文件已存在，请重新选择。");
                Owner.history.EnsureExternal(output);
                bool archive = At<CheckBox>("History").IsChecked == true;
                string message = "将所选 " + ids.Length + " 条建议写入新副本并复核？\n\n" + output +
                    "\n\n只生成改写后的普通正文，不添加 Word 修订标记。" +
                    (archive ? "\n另在本机版本库保存基准稿、建议副本和本次选择。" : "");
                if (MessageBox.Show(Host, message, "确认生成建议副本", MessageBoxButton.OKCancel,
                    MessageBoxImage.Question, MessageBoxResult.Cancel) != MessageBoxResult.OK) return;
                CheckWindow();
                var library = archive ? Owner.history : null;
                Run("正在另存选定建议并回读核对…", () => plan.Apply(report, ids, output, library),
                    record => {
                        Set("Status", "已生成并核对副本    " + output);
                        ShowReport(record, new[] { plan.Source, output }, "建议副本复核");
                    });
            }
        }
    }
}
