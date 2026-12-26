using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace DocxDiff.WordReview
{
    internal sealed partial class ReviewPane : UserControl
    {
        private readonly string cli, progressRoot;
        private readonly IWindow window;
        private readonly string[] paths = new string[3];
        private readonly RadioButton[] modes = new RadioButton[3];
        private Mode Current;
        private readonly Button[] files = { ButtonFor("基准稿"), ButtonFor("建议稿"), ButtonFor("当前稿") };
        private readonly Button run = ButtonFor("开始分析"), seen = ButtonFor("标记已看"), locate = ButtonFor("定位正文");
        private readonly Button previous = ButtonFor("上一项"), next = ButtonFor("下一项");
        private readonly TextBox query = new TextBox { AccessibleName = "搜索内容、章节或位置" };
        private readonly CheckBox risks = new CheckBox { Text = "仅风险", AutoSize = true };
        private readonly CheckBox unread = new CheckBox { Text = "仅未看", AutoSize = true };
        private readonly ListBox list = new ListBox { IntegralHeight = false, AccessibleName = "审阅项", HorizontalScrollbar = true };
        private readonly TextBox detail = new TextBox {
            ReadOnly = true, Multiline = true, BackColor = SystemColors.Window, MaxLength = 0,
            BorderStyle = BorderStyle.None, AccessibleName = "改动详情", ScrollBars = ScrollBars.Vertical
        };
        private readonly Label heading = new Label { AutoSize = true, Padding = new Padding(6, 5, 6, 5), UseMnemonic = false };
        private static readonly Color Accent = SystemInformation.HighContrast ? SystemColors.Highlight : Color.FromArgb(23, 78, 123);
        private static readonly Color Paper = SystemInformation.HighContrast ? SystemColors.Window : Color.FromArgb(244, 247, 250);
        private static readonly Color Border = SystemInformation.HighContrast ? SystemColors.WindowFrame : Color.FromArgb(199, 211, 223);
        private readonly Label counts = new Label { AutoSize = true, UseMnemonic = false };
        private readonly Label message = new Label { AutoSize = true, UseMnemonic = false };
        private readonly Button notices = ButtonFor("提示");
        private readonly Button example = ButtonFor("打开示例");
        private readonly ToolTip tips = new ToolTip();
        private readonly TableLayoutPanel review = Column();
        private readonly TableLayoutPanel setup = Column();
        private Analysis analysis;
        private Review report;
        private SeenStore store;
        private HashSet<string> marked = new HashSet<string>();
        private List<Card> shown = new List<Card>();
        private CancellationTokenSource work;

        private static Button ButtonFor(string label)
        {
            var button = new Button { Text = label, AccessibleName = label, AutoSize = true, UseMnemonic = false,
                FlatStyle = FlatStyle.Flat, BackColor = SystemColors.Window, ForeColor = SystemColors.WindowText,
                MinimumSize = new Size(0, 29), Padding = new Padding(4, 1, 4, 1) };
            button.FlatAppearance.BorderColor = Border;
            return button;
        }

        private static TableLayoutPanel Column()
        {
            var table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Margin = Padding.Empty };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            return table;
        }

        private static void Row(TableLayoutPanel table, Control child, int share = 0)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(share > 0 ? new RowStyle(SizeType.Percent, share) : new RowStyle(SizeType.AutoSize));
            child.Dock = DockStyle.Fill;
            table.Controls.Add(child, 0, row);
        }

        private static FlowLayoutPanel Line(params Control[] controls)
        {
            var line = new FlowLayoutPanel { AutoSize = true, Margin = Padding.Empty };
            line.Controls.AddRange(controls);
            return line;
        }

        public ReviewPane(string executable, IWindow host, string progressDirectory = null)
        {
            cli = executable;
            window = host;
            progressRoot = progressDirectory ?? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "docx-diff", "seen");
            SuspendLayout();
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            AutoScroll = true;
            Padding = new Padding(8);
            BackColor = Paper;
            var page = Column();
            page.MinimumSize = new Size(285, 555);
            Controls.Add(page);
            setup.AutoSize = true;
            var tabs = new TableLayoutPanel { ColumnCount = 3, RowCount = 1, Height = 36, Margin = Padding.Empty };
            string[] titles = { "两稿比较", "单稿修订", "三稿复核" };
            for (int i = 0; i < modes.Length; i++)
            {
                int index = i;
                var tab = modes[i] = new RadioButton { Appearance = Appearance.Button, Text = titles[i],
                    Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, FlatStyle = FlatStyle.Flat,
                    BackColor = SystemColors.Window };
                tab.FlatAppearance.BorderColor = Border;
                tab.FlatAppearance.CheckedBackColor = Accent;
                tab.CheckedChanged += delegate {
                    tab.ForeColor = tab.Checked ? SystemColors.HighlightText : SystemColors.WindowText;
                    tab.FlatAppearance.MouseOverBackColor = tab.Checked ? Accent : Paper;
                    if (tab.Checked) { Current = (Mode)index; ResetReport(); }
                };
                tabs.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / modes.Length));
                tabs.Controls.Add(tab, i, 0);
            }
            Row(setup, tabs);
            for (int i = 0; i < files.Length; i++)
            {
                int index = i;
                var file = files[i];
                file.TextAlign = ContentAlignment.MiddleLeft;
                file.AutoSize = false;
                file.AutoEllipsis = true;
                file.Click += delegate { Choose(index); };
                Row(setup, file);
            }
            Row(page, setup);
            run.BackColor = Accent;
            run.ForeColor = SystemColors.HighlightText;
            run.FlatAppearance.BorderColor = Accent;
            Row(page, Line(run, example, notices));
            string examples = Path.Combine(Path.GetDirectoryName(executable), "examples");
            string basis = Path.Combine(examples, "基准稿.docx"), proposal = Path.Combine(examples, "建议稿.docx"),
                saved = Path.Combine(examples, "结果稿.docx");
            example.Visible = host == null && File.Exists(basis) && File.Exists(proposal) && File.Exists(saved);
            example.Click += delegate {
                SetInputs(Mode.Verify, basis, proposal, saved);
                Analyze();
            };
            Row(page, message);
            Row(page, review, 100);
            var search = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Margin = Padding.Empty };
            search.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            search.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            search.Controls.Add(new Label { Text = "搜索", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0);
            query.Dock = DockStyle.Fill;
            search.Controls.Add(query, 1, 0);
            Row(review, search);
            counts.Margin = new Padding(3, 5, 0, 4);
            Row(review, Line(risks, unread, counts));
            list.BorderStyle = BorderStyle.FixedSingle;
            Row(review, list, 32);
            Row(review, Line(previous, next, seen, locate));
            Row(review, heading);
            var paper = new Panel { BackColor = SystemColors.Window, Padding = new Padding(7, 6, 0, 6) };
            detail.Dock = DockStyle.Fill;
            paper.Controls.Add(detail);
            Row(review, paper, 68);
            risks.CheckedChanged += delegate { Filter(); };
            unread.CheckedChanged += delegate { Filter(); };
            query.TextChanged += delegate { Filter(); };
            list.SelectedIndexChanged += delegate { Display(); };
            previous.Click += delegate { MoveBy(-1); };
            next.Click += delegate { MoveBy(1); };
            seen.Click += delegate { Act(false); };
            locate.Click += delegate { Act(true); };
            run.Click += delegate { if (Busy) Cancel(); else Analyze(); };
            notices.Click += delegate {
                if (report != null) MessageBox.Show(this, report.Notice, "提取与修订提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };
            tips.SetToolTip(seen, "只记录已看进度，不改变 Word 修订或采纳判定。Ctrl+Enter");
            tips.SetToolTip(next, "下一项  F8");
            tips.SetToolTip(previous, "上一项  Shift+F8");
            tips.SetToolTip(query, "可按改动、位置、属性、判定或章节筛选");
            locate.Visible = host != null;
            files[2].Enabled = host == null;
            modes[0].Checked = true;
            ResumeLayout(true);
        }

        private Card Selected { get { return list.SelectedIndex < 0 ? null : shown[list.SelectedIndex]; } }
        public bool Busy { get { return work != null; } }
        public void Cancel() { if (work != null) work.Cancel(); }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { Cancel(); tips.Dispose(); }
            base.Dispose(disposing);
        }

        private void Choose(int index)
        {
            using (var dialog = new OpenFileDialog { Filter = "Word 文档 (*.docx)|*.docx", CheckFileExists = true,
                Multiselect = false, RestoreDirectory = true, Title = "选择" + files[index].AccessibleName })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                paths[index] = dialog.FileName;
                ResetReport();
            }
        }

        internal void SetInputs(Mode type, string baseline, string proposal, string current)
        {
            if (Busy) throw new InvalidOperationException();
            modes[(int)type].Checked = true;
            paths[0] = baseline;
            paths[1] = proposal;
            paths[2] = current;
            ResetReport();
        }

        private void ResetReport()
        {
            report = null;
            analysis = null;
            marked.Clear();
            files[0].Visible = Current != Mode.Revisions;
            files[1].Visible = Current == Mode.Verify;
            files[2].AccessibleName = Current == Mode.Verify ? "结果稿" : Current == Mode.Revisions ? "修订稿" : "当前稿";
            if (window != null) paths[2] = null;
            for (int i = 0; i < files.Length; i++)
            {
                files[i].Text = paths[i] == null ? (i == 2 && window != null ? "当前 Word 窗口 · 已保存的 DOCX" :
                    "选择" + files[i].AccessibleName + "…") : files[i].AccessibleName + "　" + Path.GetFileName(paths[i]);
                tips.SetToolTip(files[i], paths[i] ?? files[i].Text);
            }
            notices.Visible = false;
            review.Enabled = false;
            risks.Checked = unread.Checked = false;
            query.Clear();
            Filter();
            Status(Current == Mode.Revisions ? "对比全部拒绝和全部接受后的变化。" : "按全部接受后视图比较已保存的文件。");
        }
    }
}
