using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace DocxDiff.WordReview
{
    internal enum Mode { Pair, Revisions, Verify }

    // No COM objects or controls cross the worker boundary.
    internal sealed class Analysis
    {
        public readonly Mode Mode;
        public readonly string[] Paths;
        private readonly string cli;

        public Analysis(string executable, Mode mode, params string[] inputs)
        {
            cli = Path.GetFullPath(executable);
            if (!File.Exists(cli) || !Path.GetFileName(cli).Equals("docx-diff.exe", StringComparison.OrdinalIgnoreCase))
                throw new FileNotFoundException("找不到配套的 docx-diff.exe，请核对安装目录。");
            Mode = mode;
            int count = mode == Mode.Revisions ? 1 : mode == Mode.Pair ? 2 : 3;
            if (inputs.Length != count || inputs.Any(p => String.IsNullOrWhiteSpace(p) ||
                !Path.IsPathRooted(p) || !Path.GetExtension(p).Equals(".docx", StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("请为当前模式选择已保存到磁盘的 DOCX 文件。");
            Paths = inputs.Select(Path.GetFullPath).ToArray();
        }

        internal static FileStream ReadShared(string path)
        {
            var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            if (stream.Length == 0 || stream.Length > 128L * 1024 * 1024)
            {
                stream.Dispose();
                throw new InvalidDataException("文件为空或大于 128 MiB，请检查所选 DOCX。");
            }
            return stream;
        }

        internal static string Hash(Stream stream)
        {
            using (var hash = SHA256.Create())
                return BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", "").ToLowerInvariant();
        }

        internal static string Fingerprint(string text)
        {
            using (var bytes = new MemoryStream(Encoding.UTF8.GetBytes(text))) return Hash(bytes);
        }

        internal static string FileHash(string path)
        {
            using (var input = ReadShared(path)) return Hash(input);
        }

        public void CheckSources(string[] expected, CancellationToken cancel)
        {
            for (int i = 0; i < Paths.Length; i++)
            {
                cancel.ThrowIfCancellationRequested();
                using (var input = ReadShared(Paths[i]))
                    if (Hash(input) != expected[i])
                        throw new InvalidDataException("稿件内容已变化，请重新分析。");
            }
        }

        // A saved document can still be locked for editing by Word. Always
        // analyze private copies, then verify every source against the report.
        public Review Run(CancellationToken cancel)
        {
            cancel.ThrowIfCancellationRequested();
            string folder = Path.Combine(Path.GetTempPath(), "docx-diff-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            var copies = new List<string>();
            try
            {
                foreach (var path in Paths)
                {
                    cancel.ThrowIfCancellationRequested();
                    string copy = Path.Combine(folder, copies.Count + ".docx");
                    using (var source = ReadShared(path))
                    using (var output = new FileStream(copy, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        copies.Add(copy);
                        source.CopyTo(output);
                    }
                }
                string args = String.Join(" ", copies.Select(p => "\"" + p + "\""));
                if (Mode == Mode.Verify) args = "verify " + args;
                else if (Mode == Mode.Revisions) args = "revisions " + args + " --include-risks --context 1";
                else args += " --view final --include-risks --context 1";
                var report = Review.Parse(Invoke(cli, args + " --json", cancel, true), Mode);
                CheckSources(report.Hashes, cancel);
                return report;
            }
            finally
            {
                foreach (var copy in copies) File.Delete(copy);
                Directory.Delete(folder);
            }
        }

        internal static string Invoke(string cli, string arguments, CancellationToken cancel, bool allowFindings = false)
        {
            if (!Path.IsPathRooted(cli) || !File.Exists(cli) || !Path.GetFileName(cli).Equals("docx-diff.exe", StringComparison.OrdinalIgnoreCase))
                throw new FileNotFoundException("找不到配套的 docx-diff.exe。");
            var start = new ProcessStartInfo(cli, arguments) {
                WorkingDirectory = Path.GetDirectoryName(cli),
                UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
            };
            using (var process = Process.Start(start))
            {
                var output = ReadOutput(process.StandardOutput);
                var errors = ReadOutput(process.StandardError);
                var clock = Stopwatch.StartNew();
                try
                {
                    while (!process.WaitForExit(100))
                    {
                        cancel.ThrowIfCancellationRequested();
                        if (clock.Elapsed.TotalMinutes > 3) throw new TimeoutException("分析超时，请用命令行核对大文件。");
                        if (output.IsFaulted) output.GetAwaiter().GetResult();
                        if (errors.IsFaulted) errors.GetAwaiter().GetResult();
                    }
                    cancel.ThrowIfCancellationRequested();
                    string error = errors.GetAwaiter().GetResult().Trim();
                    if (process.ExitCode != 0 && !(allowFindings && process.ExitCode == 1))
                        throw new InvalidDataException(error.Length > 0 ? error : "分析程序运行失败。");
                    return output.GetAwaiter().GetResult();
                }
                finally
                {
                    if (!process.HasExited)
                    {
                        try { process.Kill(); }
                        catch (InvalidOperationException) { }
                        process.WaitForExit();
                    }
                }
            }
        }

        private static async Task<string> ReadOutput(StreamReader input)
        {
            var buffer = new char[8192];
            var result = new StringBuilder();
            int count;
            while ((count = await input.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(false)) > 0)
            {
                if (result.Length + count > Review.MaxLength)
                    throw new InvalidDataException("报告过大，请用命令行分章节审阅。");
                result.Append(buffer, 0, count);
            }
            return result.ToString();
        }
    }
}
