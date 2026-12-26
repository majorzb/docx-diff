using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace DocxDiff.WordReview
{
    // Read only the fields shared with the CLI. Ignore raw OOXML style and image data.
    internal sealed class ReportData
    {
        public string schemaVersion { get; set; }
        public Draft before { get; set; }
        public Draft after { get; set; }
        public Draft @base { get; set; }
        public Draft suggestion { get; set; }
        public Draft result { get; set; }
        public string[] warnings { get; set; }
        public Change[] changes { get; set; }
        public Finding[] items { get; set; }
        public Pending[] pending { get; set; }

        internal class Draft
        {
            public string sha256 { get; set; }
            public string view { get; set; }
            public int? revisionMarkCount { get; set; }
        }
        internal class Risk { public string message { get; set; } }
        internal class Context { public string[] headings { get; set; } }
        internal class Style
        {
            public string property { get; set; }
            public string source { get; set; }
            public string before { get; set; }
            public string after { get; set; }
        }
        internal class Segment
        {
            public int start { get; set; }
            public int length { get; set; }
            public string value { get; set; }
        }
        internal class Span
        {
            public string property { get; set; }
            public Segment before { get; set; }
            public Segment after { get; set; }
            public bool Format
            {
                get { return before != null && before.value != null || after != null && after.value != null; }
            }
        }
        internal class Row
        {
            public string id { get; set; }
            public string category { get; set; }
            public Risk[] risks { get; set; }
        }
        internal class Change : Row
        {
            public string operation { get; set; }
            public string beforeAnchor { get; set; }
            public string afterAnchor { get; set; }
            public string beforeText { get; set; }
            public string afterText { get; set; }
            public Context beforeContext { get; set; }
            public Context afterContext { get; set; }
            public Style[] styleChanges { get; set; }
            public Span[] reviewSpans { get; set; }
        }
        internal class Finding : Row
        {
            public string status { get; set; }
            public string baseAnchor { get; set; }
            public string suggestionAnchor { get; set; }
            public string resultAnchor { get; set; }
            public Part[] parts { get; set; }
        }
        internal class Part
        {
            public string status { get; set; }
            public string property { get; set; }
            public string reason { get; set; }
            public Evidence @base { get; set; }
            public Evidence suggestion { get; set; }
            public Evidence result { get; set; }
        }
        internal class Evidence
        {
            public string value { get; set; }
            public string source { get; set; }
            public string context { get; set; }
            public int? start { get; set; }
            public int? contextStart { get; set; }
            public int? length { get; set; }
        }
        internal class Pending
        {
            public string originalAnchor { get; set; }
            public string finalAnchor { get; set; }
            public string originalText { get; set; }
            public string finalText { get; set; }
            public string category { get; set; }
            public string operation { get; set; }
        }
    }

    internal sealed class Card
    {
        public string Id, Title, Details, Section, Location;
        public bool Risk, Pending;
        public Target Target;
        public ReportData.Row Data;
        public ReportData.Pending Revision;
        public string Place
        {
            get
            {
                if (String.IsNullOrEmpty(Location)) return "无对应位置";
                var labels = new List<string>();
                foreach (var segment in Location.Split('/'))
                {
                    if (segment == "body") continue;
                    var match = Regex.Match(segment, @"^([a-z]+)\[(\d+)\]$");
                    if (!match.Success) { labels.Add(segment); continue; }
                    string n = match.Groups[2].Value.TrimStart('0');
                    switch (match.Groups[1].Value)
                    {
                        case "p": labels.Add("第 " + n + " 段"); break;
                        case "t": labels.Add("表格 " + n); break;
                        case "c": labels.Add("第 " + n + " 列"); break;
                        case "r": labels.Add("第 " + n + " 行"); break;
                        case "footnote": labels.Add("脚注 " + n); break;
                        case "endnote": labels.Add("尾注 " + n); break;
                        case "comment": labels.Add("批注 " + n); break;
                        case "image": labels.Add("图片 " + n); break;
                        case "header": labels.Add("页眉 " + n); break;
                        case "footer": labels.Add("页脚 " + n); break;
                        default: labels.Add(segment); break;
                    }
                }
                return labels.Count == 0 ? "正文" : String.Join(" · ", labels);
            }
        }

        public bool Matches(string query, bool risk, bool unread, HashSet<string> seen)
        {
            if (risk && !Risk || unread && seen.Contains(Id)) return false;
            return query.Length == 0 || new[] { Title, Details, Section, Location, Place, Id }
                .Any(s => s != null && s.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0);
        }
    }

    internal sealed class Review
    {
        internal const int MaxLength = 32 * 1024 * 1024;
        public readonly List<Card> Cards = new List<Card>();
        public readonly InlineText Baseline = new InlineText(), Proposal = new InlineText(), Saved = new InlineText();
        public string Key, Notice;
        public string[] Hashes;
        public int RevisionMarks;

        private static readonly Dictionary<string, string> Labels = new Dictionary<string, string> {
            {"content","内容"}, {"text","文字"}, {"format","格式"}, {"object","文档对象"},
            {"layout","布局"}, {"media","图片"}, {"structure","结构"}, {"visual","视觉"},
            {"insert","新增"}, {"delete","删除"}, {"replace","修改"}, {"move","移动"},
            {"split","拆段"}, {"merge","合段"}, {"accepted","已采纳"}, {"rejected","未采纳"},
            {"partial","部分采纳"}, {"rewritten","另有改写"}, {"extra","额外修改"}, {"uncertain","无法确定"}
        };

        internal static string Label(string name)
        {
            string value;
            return Labels.TryGetValue(name, out value) ? value : name;
        }

        internal static string Value(string value)
        {
            return value == null ? "无对应项" : value.Length == 0 ? "∅" : value;
        }

        internal static string Value(ReportData.Evidence evidence)
        {
            return evidence == null ? "无对应项" : Value(evidence.value) +
                (evidence.source == null ? "" : "  ·  " + evidence.source);
        }

        private static Card Entry(ReportData.Row row, string action, string anchor, StringBuilder text)
        {
            var card = new Card { Data = row, Id = row.id, Title = Label(action) + " · " + Label(row.category),
                Location = anchor, Risk = row.risks != null && row.risks.Length > 0 };
            if (card.Risk)
            {
                foreach (var risk in row.risks) text.AppendLine("核查　" + risk.message);
                text.AppendLine();
            }
            return card;
        }

        private void AddChange(ReportData.Change change, bool revisions)
        {
            var text = new StringBuilder();
            var card = Entry(change, change.operation, change.afterAnchor ?? change.beforeAnchor, text);
            var section = change.afterContext ?? change.beforeContext;
            if (section != null) card.Section = String.Join(" › ", section.headings);
            text.AppendLine(revisions ? "全部拒绝后" : "基准稿").AppendLine(Value(change.beforeText)).AppendLine()
                .AppendLine(revisions ? "全部接受后" : "当前稿").AppendLine(Value(change.afterText));
            foreach (var style in change.styleChanges ?? new ReportData.Style[0])
                text.AppendLine().AppendLine(style.source + " · " + style.property)
                    .AppendLine((style.before ?? "未设置") + " → " + (style.after ?? "未设置"));
            foreach (var span in change.reviewSpans ?? new ReportData.Span[0])
            {
                Baseline.Record(change.beforeAnchor, span.property, span.before);
                Saved.Record(change.afterAnchor, span.property, span.after);
                if (span.Format) text.AppendLine(span.property + "  " + (span.before == null ? "∅" : span.before.value) +
                    " → " + (span.after == null ? "∅" : span.after.value));
            }
            card.Details = text.ToString().TrimEnd();
            if (RevisionMarks == 0 && change.operation != "split" && change.operation != "merge")
            {
                var part = (change.reviewSpans ?? new ReportData.Span[0]).Select(s => s.after)
                    .FirstOrDefault(s => s != null && s.length > 0);
                card.Target = part == null ? Target.Paragraph(change.afterAnchor, change.afterText) :
                    Target.Paragraph(change.afterAnchor, change.afterText, part.start, part.length);
            }
            Cards.Add(card);
        }

        private void AddFinding(ReportData.Finding finding)
        {
            var text = new StringBuilder();
            var card = Entry(finding, finding.status,
                finding.resultAnchor ?? finding.baseAnchor ?? finding.suggestionAnchor, text);
            foreach (var part in finding.parts)
            {
                if (finding.category == "format")
                {
                    Baseline.Record(finding.baseAnchor, part.property, part.@base);
                    Proposal.Record(finding.suggestionAnchor, part.property, part.suggestion);
                    Saved.Record(finding.resultAnchor, part.property, part.result);
                }
                text.AppendLine(part.property + " · " + Label(part.status))
                    .AppendLine("基准　" + Value(part.@base)).AppendLine("建议　" + Value(part.suggestion))
                    .AppendLine("结果　" + Value(part.result));
                if (part.result != null && part.result.context != null)
                {
                    text.AppendLine("原位　" + part.result.context);
                    if (card.Target == null && RevisionMarks == 0 && finding.status != "uncertain")
                        card.Target = Target.Excerpt(finding.resultAnchor, part.result);
                }
                if (part.reason != null) text.AppendLine(part.reason);
                text.AppendLine();
            }
            card.Details = text.ToString().TrimEnd();
            Cards.Add(card);
        }

        public static Review Parse(string json, Mode mode)
        {
            var data = new JavaScriptSerializer { MaxJsonLength = MaxLength }.Deserialize<ReportData>(json);
            bool triple = mode == Mode.Verify, revisions = mode == Mode.Revisions;
            var drafts = triple ? new[] { data.@base, data.suggestion, data.result } : new[] { data.before, data.after };
            if (data.schemaVersion != (triple ? "1.0" : "1.5") ||
                (triple ? data.items == null || data.pending == null : data.changes == null) ||
                drafts.Any(d => d == null || !d.revisionMarkCount.HasValue ||
                    d.sha256 == null || !Regex.IsMatch(d.sha256, @"\A[a-f0-9]{64}\z")) ||
                drafts[0].view != (revisions ? "original" : "final") || drafts.Skip(1).Any(d => d.view != "final") ||
                revisions && data.before.sha256 != data.after.sha256)
                throw new InvalidDataException("报告格式或修订视图不匹配，请使用配套版本的 docx-diff。");

            var review = new Review {
                Key = Analysis.Fingerprint(mode + "\n" + json),
                Hashes = drafts.Skip(revisions ? 1 : 0).Select(d => d.sha256).ToArray(),
                RevisionMarks = drafts.Last().revisionMarkCount.Value
            };
            var notices = new List<string>(data.warnings ?? new string[0]);
            if (triple)
            {
                foreach (var item in data.items) review.AddFinding(item);
                int index = 0;
                foreach (var item in data.pending)
                    review.Cards.Add(new Card { Id = "pending-" + (++index), Pending = true, Revision = item,
                        Title = "未决修订 · " + Label(item.operation) + Label(item.category),
                        Location = item.finalAnchor ?? item.originalAnchor,
                        Details = "全部拒绝后\r\n" + Value(item.originalText) + "\r\n\r\n全部接受后\r\n" + Value(item.finalText) });
            }
            else
            {
                if (!revisions && data.before.revisionMarkCount > 0)
                    notices.Add("基准稿含修订，按全部接受后视图比较。");
                foreach (var change in data.changes) review.AddChange(change, revisions);
            }
            if (review.RevisionMarks > 0)
                notices.Insert(0, "当前稿有 " + review.RevisionMarks + " 个修订标记，请在 Word 中手动定位。");
            review.Notice = String.Join("\r\n", notices.Distinct());
            if (review.Cards.Any(c => String.IsNullOrEmpty(c.Id)) ||
                review.Cards.Select(c => c.Id).Distinct().Count() != review.Cards.Count)
                throw new InvalidDataException("报告缺少唯一的审阅项编号。");
            return review;
        }
    }
}
