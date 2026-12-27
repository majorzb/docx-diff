using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;

namespace DocxDiff.WordReview
{
    // A comparison card can describe many revisions. A native edit instead
    // starts with the exact Revision in Word and an independent saved witness.
    internal sealed class NativeProof
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private readonly int block;
        private readonly string[] remaining;
        internal readonly string Prefix, Change, Suffix;
        internal readonly bool Insertion;

        private NativeProof(int position, string[] rest, string prefix, string text, string suffix, bool insert)
        {
            block = position;
            remaining = rest;
            Prefix = prefix;
            Change = text;
            Suffix = suffix;
            Insertion = insert;
        }

        internal string Outcome(bool accept)
        {
            return Prefix + (accept == Insertion ? Change : "") + Suffix;
        }

        private static XElement ReadBody(string path)
        {
            using (var input = Analysis.ReadShared(path))
            using (var zip = new ZipArchive(input, ZipArchiveMode.Read))
            {
                var part = zip.Entries.Single(e => e.FullName == "word/document.xml");
                if (part.Length > 64L * 1024 * 1024) throw new InvalidDataException("文稿太大，请在 Word 中手工处理。");
                var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null, MaxCharactersInDocument = 64 * 1024 * 1024 };
                using (var stream = part.Open())
                using (var reader = XmlReader.Create(stream, settings))
                {
                    var root = XElement.Load(reader);
                    var body = root.Element(W + "body");
                    if (body == null) throw new InvalidDataException("暂不支持此文稿格式。");
                    return body;
                }
            }
        }

        private static bool IsRevision(XElement node)
        {
            return node.Name.Namespace == W && (node.Name == W + "ins" || node.Name == W + "del" ||
                node.Name == W + "moveFrom" || node.Name == W + "moveTo" ||
                node.Name.LocalName.EndsWith("Change", StringComparison.Ordinal));
        }

        private static string Signature(XElement node)
        {
            string author = (string)node.Attribute(W + "author") ?? "";
            return node.Name.LocalName + "." + author.Length + "." + author + node.Value;
        }

        private static bool PlainRun(XElement run, XName text)
        {
            return run.Name == W + "r" && run.Elements().All(e => e.Name == text || e.Name == W + "rPr") &&
                !run.Descendants().Any(e => e.Name == W + "vanish" || e.Name == W + "webHidden" ||
                    e.Name == W + "specVanish" || e.Name == W + "rtl" || IsRevision(e));
        }

        private static bool PlainLine(XElement para, XElement change)
        {
            return para.Name == W + "p" && para.Elements().All(e => e == change ||
                e.Name == W + "pPr" || e.Name == W + "proofErr" || PlainRun(e, W + "t")) &&
                !para.Descendants(W + "sectPr").Any() &&
                !para.Descendants().Any(e => e != change && IsRevision(e));
        }

        // Word can place a start marker directly under the body and its end
        // inside a paragraph. Count both levels, pairing ranges by kind and ID.
        private static bool CrossesBoundary(XElement para)
        {
            int fields = 0;
            var open = new HashSet<string>(StringComparer.Ordinal);
            foreach (var node in para.ElementsBeforeSelf().DescendantsAndSelf())
            {
                if (node.Name.Namespace != W) continue;
                if (node.Name == W + "fldChar")
                {
                    string t = (string)node.Attribute(W + "fldCharType");
                    if (t == "begin") fields++;
                    if (t == "end" && --fields < 0) return true;
                    continue;
                }
                string kind;
                switch (node.Name.LocalName)
                {
                    case "bookmarkStart": case "bookmarkEnd": kind = "bookmark"; break;
                    case "commentRangeStart": case "commentRangeEnd": kind = "comment"; break;
                    case "permStart": case "permEnd": kind = "permission"; break;
                    default: continue;
                }
                string id = (string)node.Attribute(W + "id");
                if (String.IsNullOrWhiteSpace(id)) return true;
                string key = kind + ":" + id;
                bool start = node.Name.LocalName.EndsWith("Start", StringComparison.Ordinal);
                if (!(start ? open.Add(key) : open.Remove(key))) return true;
            }
            return fields != 0 || open.Count != 0;
        }

        internal static NativeProof Match(string path, bool insert, string author, string change)
        {
            var body = ReadBody(path);
            var marks = body.Descendants().Where(IsRevision).ToArray();
            var matches = marks.Where(e => e.Name == W + (insert ? "ins" : "del") &&
                (string)e.Attribute(W + "author") == author && e.Value == change).Take(2).ToArray();
            if (matches.Length != 1) return null;
            var marker = matches[0];
            var para = marker.Parent;
            if (para == null || para.Parent != body || !PlainLine(para, marker) || CrossesBoundary(para) ||
                !marker.Elements().All(r => PlainRun(r, W + (insert ? "t" : "delText")))) return null;
            string left = String.Concat(marker.ElementsBeforeSelf(W + "r").Select(r => r.Value));
            string right = String.Concat(marker.ElementsAfterSelf(W + "r").Select(r => r.Value));
            if (left.Length + right.Length + change.Length > 5000) return null;
            return new NativeProof(para.ElementsBeforeSelf().Count(), marks.Where(e => e != marker).Select(Signature).ToArray(),
                left, change, right, insert);
        }

        internal bool CheckSaved(string path, bool accept)
        {
            var body = ReadBody(path);
            var para = body.Elements().ElementAtOrDefault(block);
            return para != null && PlainLine(para, null) && !CrossesBoundary(para) &&
                String.Concat(para.Elements(W + "r").Select(r => r.Value)) == Outcome(accept) &&
                body.Descendants().Where(IsRevision).Select(Signature).SequenceEqual(remaining);
        }
    }
}
