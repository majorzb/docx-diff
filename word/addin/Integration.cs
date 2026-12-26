using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Word = Microsoft.Office.Interop.Word;
using Office = Microsoft.Office.Core;

namespace DocxDiff.WordReview
{
    // This test-only COM object supplies the same arguments as a Word
    // Ribbon button. VT_EMPTY is not an IRibbonControl.
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(Office.IRibbonControl))]
    public sealed class RibbonButton : Office.IRibbonControl
    {
        private readonly Word.Window window;
        public RibbonButton(Word.Window view) { window = view; }
        public string Id { get { return "DocxDiffOpen"; } }
        public object Context { get { return window; } }
        public string Tag { get { return ""; } }
    }

    // Compiled as a separate test executable. The DLL under test is
    // exactly the file shipped in the package.
    internal static class Integration
    {
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out int process);
        private static int count;
        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException("Failed: " + message);
            Console.WriteLine("ok  " + message);
            count++;
        }
        private static bool Until(Func<bool> condition)
        {
            var clock = Stopwatch.StartNew();
            while (clock.Elapsed.TotalSeconds < 15)
            {
                try { if (condition()) return true; }
                catch (COMException ex)
                {
                    if ((uint)ex.ErrorCode != 0x80010001 && (uint)ex.ErrorCode != 0x8001010A) throw;
                }
                Thread.Sleep(125);
            }
            return false;
        }

        private static void Run(string folder)
        {
            Word.Application app = null;
            Word.Document doc = null, other = null;
            bool own = false;
            Office.COMAddIn plugin = null;
            try
            {
                app = new Word.Application();
                var fresh = Process.GetProcessesByName("WINWORD");
                Check(fresh.Length == 1 && app.Documents.Count == 0, "isolated empty Word");
                own = true;
                Console.WriteLine("Word " + app.Version + " PID " + fresh[0].Id);
                app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                doc = app.Documents.Add(Visible:true);
                var first = doc.Windows[1];
                int pid;
                GetWindowThreadProcessId(new IntPtr(first.Hwnd),out pid);
                Check(pid == fresh[0].Id, "owned document");
                doc.Content.Text = "Synthetic review. Only this document belongs to the check.";
                doc.SaveAs2(FileName:Path.Combine(folder,"sample.docx"),FileFormat:Word.WdSaveFormat.wdFormatXMLDocument,AddToRecentFiles:false);
                app.Visible = true;
                object key = Identity.Addin;
                plugin = app.COMAddIns.Item(ref key);
                bool startup = plugin.Connect;
                Console.WriteLine("Connected on startup: " + startup);
                if (!startup) plugin.Connect = true;
                Check(plugin.Connect, "COM add-in connected");
                dynamic commands = plugin.Object;
                Check(commands != null, "automation interface");
                Console.WriteLine("Startup: " + commands.Status);
                Check(Until(() => ((string)commands.Status).Contains("factory")), "Word supplied task-pane factory");
                Check(Until(() => ((string)commands.Status).StartsWith("ribbon+")), "Word loaded Ribbon XML and called onLoad");
                commands.ShowReview();
                Console.WriteLine("First pane: " + commands.Status);
                Check(Until(() => (string)commands.Status == "ribbon+factory+visible+loaded"),"Word hosts the WPF pane");
                commands.ShowReview();
                Check((int)commands.PaneCount == 1, "same window reuses pane");
                commands.HideReview();
                Check(((string)commands.Status).Contains("+hidden"),"hide pane");
                commands.OpenReview(new RibbonButton(first));
                Check(Until(() => (int)commands.PaneCount == 1 && ((string)commands.Status).Contains("+visible+loaded")),
                    "Ribbon callback with test control shows the original pane");
                var second = first.NewWindow();
                second.Activate();
                Check(!((string)commands.Status).Contains("visible"),"no inherited pane");
                commands.ShowReview();
                Check(Until(() => (int)commands.PaneCount == 2 && ((string)commands.Status).Contains("+visible+loaded")),"two views isolated");
                second.Close();
                first.Activate();
                Check(Until(() => (int)commands.PaneCount == 1 && ((string)commands.Status).Contains("+visible+loaded")),"closed view cleaned up");
                other = app.Documents.Add(Visible:true);
                other.Content.Text = "Separate synthetic document.";
                other.Activate();
                commands.ShowReview();
                Check(Until(() => (int)commands.PaneCount == 2), "two documents isolated");
                ((Word._Document)other).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                other = null;
                first.Activate();
                Check(Until(() => (int)commands.PaneCount == 1),"closed document cleaned up");
                Check(doc.Saved, "pane did not edit document");
                plugin.Connect = false;
                Check(!plugin.Connect,"add-in disconnected");
                Check(startup, "startup registration");
            }
            finally
            {
                try { if (plugin != null && plugin.Connect) plugin.Connect = false; }
                catch (COMException) { }
                try
                {
                    if (other != null) ((Word._Document)other).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    if (doc != null) ((Word._Document)doc).Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                }
                finally
                {
                    if (own && app.Documents.Count == 0) ((Word._Application)app).Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                }
            }
        }

        [STAThread]
        private static int Main()
        {
            var root = AppDomain.CurrentDomain.BaseDirectory;
            var registration = new Registration(root);
            var folder = Path.Combine(Path.GetTempPath(),"docx-diff-integration-"+Guid.NewGuid().ToString("N"));
            bool installed = false;
            try
            {
                Check(Process.GetProcessesByName("WINWORD").Length == 0, "no existing Word process");
                Check(registration.OwnEntries() == 0,"no existing registration");
                Directory.CreateDirectory(folder);
                try
                {
                    registration.Install(true);
                    installed = true;
                    Check(registration.OwnEntries() == 5,"user-level registration");
                    Run(folder);
                }
                finally
                {
                    if (installed)
                    {
                        registration.Uninstall();
                        Check(registration.OwnEntries() == 0,"temporary registration removed");
                    }
                    Directory.Delete(folder,true);
                }
                Console.WriteLine("Word add-in checks passed: "+count);
                return 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex);return 1; }
        }
    }
}
