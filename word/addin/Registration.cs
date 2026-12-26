using System;
using System.IO;
using System.Linq;
using System.Reflection;
using Microsoft.Win32;

namespace DocxDiff.WordReview
{
    // Register exactly two managed COM classes for the interactive user.
    // No machine-wide RegAsm, certificate store or Office policy changes.
    internal sealed class Registration
    {
        private const string Classes = @"Software\Classes\";
        private const string Addin = @"Software\Microsoft\Office\Word\Addins\" + Identity.Addin;
        private const string Owner = "DocxDiffOwner";
        private readonly string folder;
        private readonly string assembly;
        private readonly string[] paths = {
            Classes + Identity.Control,
            Classes + @"CLSID\{" + Identity.ControlId + "}",
            Classes + Identity.Addin,
            Classes + @"CLSID\{" + Identity.AddinId + "}",
            Addin
        };

        public Registration(string dir)
        {
            if (!Environment.Is64BitProcess) throw new InvalidOperationException("需要 64 位 Windows 和 64 位 Word。");
            folder = Path.GetFullPath(dir).TrimEnd(Path.DirectorySeparatorChar);
            assembly = Path.Combine(folder, Identity.FileName);
        }

        private static bool Exists(RegistryKey root, string path)
        {
            using (var key = root.OpenSubKey(path)) return key != null;
        }

        public int OwnEntries()
        {
            int count = 0;
            foreach (var path in paths)
            {
                using (var key = Registry.CurrentUser.OpenSubKey(path))
                {
                    if (key == null) continue;
                    if (!String.Equals(key.GetValue(Owner) as string, folder, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("同名注册项已存在。请先从原目录卸载，不会覆盖或删除其他安装。");
                    count++;
                }
            }
            return count;
        }

        private RegistryKey NewKey(string path)
        {
            if (Exists(Registry.CurrentUser, path))
                throw new InvalidOperationException("注册项已存在，已停止安装。");
            var key = Registry.CurrentUser.CreateSubKey(path);
            try { key.SetValue(Owner, folder); return key; }
            catch { key.Dispose(); throw; }
        }

        private void RegisterClass(string progId, string id, string type)
        {
            string guid = "{" + id + "}";
            string name = "DocxDiff.WordReview." + type;
            using (var prog = NewKey(Classes + progId))
            {
                prog.SetValue("", name);
                using (var key = prog.CreateSubKey("CLSID")) key.SetValue("", guid);
            }
            using (var cls = NewKey(Classes + @"CLSID\" + guid))
            {
                cls.SetValue("", name);
                using (var key = cls.CreateSubKey("ProgId")) key.SetValue("", progId);
                using (var key = cls.CreateSubKey(@"Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}")) { }
                if (id == Identity.ControlId)
                    using (var key = cls.CreateSubKey("Control")) { }
                using (var server = cls.CreateSubKey("InprocServer32"))
                {
                    server.SetValue("", "mscoree.dll");
                    server.SetValue("ThreadingModel", "Both");
                    server.SetValue("Class", name);
                    server.SetValue("Assembly", AssemblyName.GetAssemblyName(assembly).FullName);
                    server.SetValue("RuntimeVersion", "v4.0.30319");
                    server.SetValue("CodeBase", new Uri(assembly).AbsoluteUri);
                }
            }
        }

        public void Install(bool startWithWord)
        {
            if (OwnEntries() != 0) throw new InvalidOperationException("此目录已注册。升级前请先卸载。");
            foreach (var path in paths)
                if (Exists(Registry.LocalMachine, path))
                    throw new InvalidOperationException("发现计算机级同名注册项，已取消安装。");
            if (new Uri(assembly).IsUnc || !File.Exists(assembly) || !File.Exists(Path.Combine(folder,"docx-diff.exe")))
                throw new InvalidOperationException("请先将完整插件包解压到 Windows 本地目录。");
            var name = AssemblyName.GetAssemblyName(assembly);
            if (name.Name != Path.GetFileNameWithoutExtension(Identity.FileName)) throw new InvalidDataException("插件不匹配。");
            try
            {
                RegisterClass(Identity.Control, Identity.ControlId, "TaskControl");
                RegisterClass(Identity.Addin, Identity.AddinId, "Connect");
                using (var key = NewKey(Addin))
                {
                    key.SetValue("FriendlyName", Identity.Label);
                    key.SetValue("Description", "在 Word 侧栏比较文稿、复核修改和检查风险");
                    key.SetValue("LoadBehavior", startWithWord ? 3 : 0, RegistryValueKind.DWord);
                }
            }
            catch { RemoveOwned(); throw; }
        }

        public void Uninstall()
        {
            OwnEntries();
            RemoveOwned();
            if (OwnEntries() != 0) throw new InvalidOperationException("部分注册项未能移除。");
        }

        private void RemoveOwned()
        {
            foreach (string path in paths.Reverse())
            {
                using (var key = Registry.CurrentUser.OpenSubKey(path))
                    if (key == null || !String.Equals(key.GetValue(Owner) as string, folder, StringComparison.OrdinalIgnoreCase))
                        continue;
                Registry.CurrentUser.DeleteSubKeyTree(path, false);
            }
        }
    }
}
