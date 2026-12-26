using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace DocxDiff.WordReview
{
    internal static class Preview
    {
        [STAThread]
        private static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            var exe = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "docx-diff.exe");
            using (var form = new Form { Text = "docx-diff  ·  只读审阅预览", StartPosition = FormStartPosition.CenterScreen,
                MinimumSize = new Size(350, 480), ClientSize = new Size(550, 770), AutoScaleMode = AutoScaleMode.Font })
            using (var pane = new ReviewPane(exe, null) { Dock = DockStyle.Fill })
            using (var closing = new Timer { Interval = 100 })
            {
                form.Controls.Add(pane);
                form.FormClosing += delegate(object sender, FormClosingEventArgs e) {
                    if (!pane.Busy || e.CloseReason != CloseReason.UserClosing) return;
                    e.Cancel = true;
                    pane.Cancel();
                    form.Enabled = false;
                    closing.Start();
                };
                closing.Tick += delegate { if (!pane.Busy) form.Close(); };
                if (args.Length > 0 && args.Length <= 3)
                {
                    pane.SetInputs(args.Length == 1 ? Mode.Revisions : args.Length == 2 ? Mode.Pair : Mode.Verify,
                        args.Length > 1 ? args[0] : null, args.Length == 3 ? args[1] : null, args[args.Length - 1]);
                    form.Shown += delegate { pane.Analyze(); };
                }
                Application.Run(form);
            }
        }
    }
}
