using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace DocxDiff.WordReview
{
    internal enum Intent { None, Keep, Drop }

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
            return Update(id, path, () => {
                var seen = Load();
                if (value) seen.Add(id); else seen.Remove(id);
                return seen;
            }, seen => seen.OrderBy(s => s));
        }

        // An intention may be changed or cleared independently of having
        // read the item. It never certifies the result of a Word operation.
        public Dictionary<string, Intent> LoadIntents()
        {
            var choices = new Dictionary<string, Intent>();
            if (File.Exists(path + ".intent"))
                foreach (var line in File.ReadAllLines(path + ".intent"))
                {
                    var parts = line.Split('\t');
                    if (parts.Length == 2 && valid.Contains(parts[0]) && (parts[1] == "keep" || parts[1] == "drop"))
                        choices[parts[0]] = parts[1] == "keep" ? Intent.Keep : Intent.Drop;
                }
            return choices;
        }

        public Dictionary<string, Intent> SetIntent(string id, Intent value)
        {
            return Update(id, path + ".intent", () => {
                var choices = LoadIntents();
                if (value == Intent.None) choices.Remove(id); else choices[id] = value;
                return choices;
            }, choices => choices.OrderBy(c => c.Key).Select(c => c.Key + (c.Value == Intent.Keep ? "\tkeep" : "\tdrop")));
        }

        private T Update<T>(string id, string file, Func<T> change, Func<T, IEnumerable<string>> lines)
        {
            if (!valid.Contains(id)) throw new ArgumentException("当前报告中找不到这一项。");
            Directory.CreateDirectory(directory);
            // Two windows may be reviewing the same saved copy. Merge the latest
            // markers under a short lock, then atomically publish the new set.
            using (new FileStream(path + ".lock", FileMode.OpenOrCreate, FileAccess.Write, FileShare.None,
                             1, FileOptions.DeleteOnClose))
            {
                var result = change();
                string tmp = file + "." + Guid.NewGuid().ToString("N");
                try
                {
                    File.WriteAllLines(tmp, lines(result), Encoding.UTF8);
                    if (File.Exists(file)) File.Replace(tmp, file, null);
                    else File.Move(tmp, file);
                }
                finally { File.Delete(tmp); }
                return result;
            }
        }
    }
}
