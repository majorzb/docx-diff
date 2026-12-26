using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;

namespace DocxDiff.WordReview
{
    // Compiled only for the Word hosts. No mutation command is exposed
    // through the COM automation interface used by the integration test.
    internal sealed partial class ReviewPane
    {
        private WordWork copy;

        internal void EnableCopies(Action<WordWork> attach)
        {
            Tool(1, delegate {
                var binding = (WordHost.BoundWindow)window;
                string source = binding.SavedPath();
                var save = NewFile("新建工作副本", Path.GetFileNameWithoutExtension(source) + " - 工作副本.docx");
                save.InitialDirectory = Path.GetDirectoryName(source);
                if (save.ShowDialog() != true) return;
                if (File.Exists(save.FileName)) throw new IOException("文件已存在，请重新选择副本名称。");
                string message = "将新建并打开工作副本。\n\n" + save.FileName +
                    "\n\n本机版本库将保留原件和每次确认修订后保存的副本，可能包含批注和已删除的文字。原稿保持不变。";
                if (MessageBox.Show(message, "新建工作副本", MessageBoxButton.OKCancel, MessageBoxImage.Question,
                    MessageBoxResult.Cancel) != MessageBoxResult.OK) return;
                attach(WordWork.Create(binding, source, save.FileName, history));
            });
        }

        internal void AttachCopy(WordWork workCopy)
        {
            var binding = window as WordHost.BoundWindow;
            if (copy != null || binding == null || !binding.Matches(workCopy.Window.Native))
                throw new InvalidOperationException("无法绑定工作副本。");
            copy = workCopy;
            Show("WorkBar", true);
            Text("WorkLabel", "工作副本  ·  " + Path.GetFileName(copy.FileName));
            Find<TextBlock>("WorkLabel").ToolTip = copy.FileName;
            OnClick("Process", ProcessCopy);
            Tool(2, ProcessCopy);
            SetInputs(Mode.Revisions, null, null, null);
            Analyze();
        }

        internal void ObserveCopy()
        {
            if (copy == null || inDialog || Busy || disposed) return;
            var doc = copy.Window.Native.Document;
            bool same = String.Equals(doc.FullName, copy.FileName, StringComparison.OrdinalIgnoreCase);
            Text("WorkLabel", !same ? "已另存，请新建副本" : doc.Saved ?
                "工作副本  ·  " + Path.GetFileName(copy.FileName) : "工作副本  ·  尚未保存");
            Find<Button>("Process").IsEnabled = same && doc.Saved;
        }

        private void ProcessCopy()
        {
            if (Busy || disposed || inDialog || copy == null) return;
            try
            {
                var panel = new NativePanel(this, copy, null);
                panel.Open();
                if (panel.Changed && !disposed) Analyze();
                else ObserveCurrent();
            }
            catch (Exception ex) { Status(ex.Message); }
        }

        private sealed class NativePanel : Sheet
        {
            private readonly WordWork workCopy;
            private readonly Func<string, bool> confirm;
            private NativeItem item;
            internal bool Changed { get; private set; }

            internal NativePanel(ReviewPane owner, WordWork work, Func<string, bool> ask)
                : base(owner, "Native", "工作副本", 650, 620, 490)
            {
                workCopy = work;
                confirm = ask ?? Confirm;
                At<TextBlock>("File").ToolTip = work.FileName;
                Set("File", "工作副本  ·  " + Path.GetFileName(work.FileName));
                Click("Previous", () => ShowItem(item.Number - 1));
                Click("Next", () => ShowItem(item.Number + 1));
                Click("Accept", () => Apply(true));
                Click("Reject", () => Apply(false));
                Click("Done", () => Host.Close());
                Set("Status", "每次只处理一条。确认后会保存工作副本，并核对保存结果。");
                ShowItem(1);
            }

            private bool Confirm(string message)
            {
                return MessageBox.Show(Host, message, "确认保存工作副本", MessageBoxButton.OKCancel,
                    MessageBoxImage.Question, MessageBoxResult.Cancel) == MessageBoxResult.OK;
            }

            private void ShowItem(int index)
            {
                At<Button>("Accept").IsEnabled = At<Button>("Reject").IsEnabled = false;
                item = workCopy.Read(index);
                Set("Position", item.Number + " / " + item.Total);
                At<Button>("Previous").IsEnabled = item.Number > 1;
                At<Button>("Next").IsEnabled = item.Number < item.Total;
                At<Button>("Accept").IsEnabled = At<Button>("Reject").IsEnabled = item.Ready;
                Set("Author", String.IsNullOrEmpty(item.Author) ? "正文修订" : "修订作者    " + item.Author);
                Set("Change", item.Ready ? item.Kind + "    “" + item.Text + "”" :
                    item.Total == 0 ? "本轮正文修订已处理完" : "请在 Word 中核对");
                Set("Explanation", item.Ready ? "最终取舍以本次确认为准。原稿和上一版副本可从版本时间线恢复。" : item.Message);
                Visible("Outcomes", item.Ready);
                if (item.Ready)
                {
                    Set("Kept", item.Proof.Outcome(true));
                    Set("Dropped", item.Proof.Outcome(false));
                }
                At<ScrollViewer>("Page").ScrollToTop();
            }

            private void Apply(bool accept)
            {
                if (item == null || !item.Ready || Running) return;
                string action = (accept ? "接受" : "拒绝") + "这条" + item.Kind + "修订";
                string sample = item.Text.Length > 170 ? item.Text.Substring(0, 170) + "…" : item.Text;
                if (!confirm(action + "并保存工作副本？\n\n“" + sample + "”\n\n" + workCopy.FileName)) return;
                Running = true;
                try
                {
                    At<Button>("Accept").IsEnabled = At<Button>("Reject").IsEnabled = false;
                    var record = workCopy.Apply(item, accept);
                    Changed = true;
                    Set("Status", record.Label + "，已保存。" + record.Verification);
                    ShowItem(item.Number);
                }
                catch (Exception ex)
                {
                    Set("Status", ex.Message);
                    At<Button>("Previous").IsEnabled = At<Button>("Next").IsEnabled = false;
                }
                finally { Running = false; }
            }
        }
    }
}
