using System;
using System.Diagnostics;
using System.Threading;
using System.Windows.Forms;

namespace DocxDiff.WordReview
{
    internal static class Setup
    {
        [STAThread]
        public static int Main(string[] args)
        {
            try
            {
                using (var mutex = new Mutex(false, @"Local\DocxDiff.WordReview.Setup"))
                {
                    if (!mutex.WaitOne(0)) throw new InvalidOperationException("安装程序正在运行。");
                    try { return Configure(args); }
                    finally { mutex.ReleaseMutex(); }
                }
            }
            catch (Exception ex)
            {
                if (args.Length == 0) MessageBox.Show(ex.Message, Identity.Label, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else Console.Error.WriteLine(ex.Message);
                return 1;
            }
        }

        private static int Configure(string[] args)
        {
            var registration = new Registration(AppDomain.CurrentDomain.BaseDirectory);
            bool installed = registration.OwnEntries() > 0;
            if (args.Length == 0)
            {
                string note = installed ? "卸载当前用户的 Word 插件？文稿、历史记录和程序文件将保留。" :
                    "为当前用户启用文稿审阅插件？下次启动 64 位 Word 时会加载此目录中的插件。请保留这个目录，移动前先卸载。";
                if (MessageBox.Show(note, Identity.Label, MessageBoxButtons.OKCancel, MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2) != DialogResult.OK) return 0;
            }
            else if (args.Length != 1 || (args[0] != "--install" && args[0] != "--uninstall")) return 2;
            else if ((args[0] == "--install") == installed) return 3;
            if (Process.GetProcessesByName("WINWORD").Length != 0)
                throw new InvalidOperationException("请关闭所有 Word 窗口后重试。");
            if (installed) registration.Uninstall();
            else registration.Install(true);
            if (args.Length == 0)
                MessageBox.Show(installed ? "已卸载 Word 插件。" : "已启用。请在 Word 的“文稿审阅”选项卡中打开侧栏。",
                    Identity.Label, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 0;
        }
    }
}
