using System;
using System.IO;
using System.Windows;

namespace DocxDiff.WordReview
{
    internal static class Preview
    {
        [STAThread]
        private static void Main(string[] args)
        {
            var app = new Application();
            var exe = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "docx-diff.exe");
            using (var pane = new ReviewPane(exe, null))
            {
                var window = new Window { Title = "docx-diff  ·  文稿审阅", WindowStartupLocation = WindowStartupLocation.CenterScreen,
                    MinWidth = 336, MinHeight = 460, Width = Math.Min(1110, SystemParameters.WorkArea.Width),
                    Height = Math.Min(800, SystemParameters.WorkArea.Height), Content = pane.View };
                bool closing = false;
                window.Closing += delegate(object sender, System.ComponentModel.CancelEventArgs e) {
                    if (!pane.Busy) return;
                    e.Cancel = true;
                    closing = true;
                    pane.Cancel();
                };
                pane.Finished += delegate { if (closing) window.Close(); };
                if (args.Length > 0 && args.Length <= 3)
                {
                    pane.SetInputs(args.Length == 1 ? Mode.Revisions : args.Length == 2 ? Mode.Pair : Mode.Verify,
                        args.Length > 1 ? args[0] : null, args.Length == 3 ? args[1] : null, args[args.Length - 1]);
                    window.Loaded += delegate { pane.Analyze(); };
                }
                app.Run(window);
            }
        }
    }
}
