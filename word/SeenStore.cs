using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace DocxDiff.WordReview
{
    // Content and filenames stay out of the progress file. The key binds IDs
    // to the exact report, including mode, views, CLI version and file hashes.
    internal sealed class SeenStore
    {
        private readonly string directory;
        private readonly string path;
        private readonly HashSet<string> valid;

        public SeenStore(string root, Review review)
        {
            directory = root;
            path = Path.Combine(directory, review.Key + ".txt");
            valid = new HashSet<string>(review.Cards.Select(c => c.Id));
        }

        public HashSet<string> Load()
        {
            return File.Exists(path) ? new HashSet<string>(File.ReadAllLines(path).Where(valid.Contains)) :
                new HashSet<string>();
        }

        public HashSet<string> Set(string id, bool value)
        {
            if (!valid.Contains(id)) throw new ArgumentException("当前报告中找不到这一项。");
            Directory.CreateDirectory(directory);
            // Two windows may be reviewing the same saved copy. Merge the latest
            // markers under a short lock, then atomically publish the new set.
            using (new FileStream(path + ".lock", FileMode.OpenOrCreate, FileAccess.Write, FileShare.None,
                             1, FileOptions.DeleteOnClose))
            {
                var seen = Load();
                if (value) seen.Add(id); else seen.Remove(id);
                string tmp = path + "." + Guid.NewGuid().ToString("N");
                try
                {
                    File.WriteAllLines(tmp, seen.OrderBy(s => s), Encoding.ASCII);
                    if (File.Exists(path)) File.Replace(tmp, path, null);
                    else File.Move(tmp, path);
                }
                finally { File.Delete(tmp); }
                return seen;
            }
        }
    }
}
