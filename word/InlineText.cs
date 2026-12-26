using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace DocxDiff.WordReview
{
    // A text edit and its formatting can be separate review items. Draw the
    // selected edit over all known formatting for the same saved paragraph.
    internal sealed class InlineText
    {
        private enum Layer { Mark, Italic, Bold, Sub, Super, Caret }
        private sealed class StyleRange
        {
            public int Start, Length;
            public Layer Style;
        }
        private readonly Dictionary<string, List<StyleRange>> styles = new Dictionary<string, List<StyleRange>>();

        public void Record(string anchor, string property, ReportData.Evidence evidence)
        {
            if (evidence != null && evidence.start.HasValue && evidence.length.HasValue)
                Record(anchor, property, evidence.value, evidence.start.Value, evidence.length.Value);
        }

        public void Record(string anchor, string property, ReportData.Segment segment)
        {
            if (segment != null) Record(anchor, property, segment.value, segment.start, segment.length);
        }

        private void Record(string anchor, string property, string value, int start, int length)
        {
            if (String.IsNullOrEmpty(anchor) || start < 0 || length <= 0) return;
            Layer style;
            if (property == "斜体" && value == "开启") style = Layer.Italic;
            else if (property == "加粗" && value == "开启") style = Layer.Bold;
            else if (property == "上下标" && value == "下标") style = Layer.Sub;
            else if (property == "上下标" && value == "上标") style = Layer.Super;
            else return;
            List<StyleRange> list;
            if (!styles.TryGetValue(anchor, out list)) styles[anchor] = list = new List<StyleRange>();
            list.Add(new StyleRange { Start = start, Length = length, Style = style });
        }

        private static int[] At(SortedDictionary<int, int[]> events, int offset)
        {
            int[] counts;
            if (!events.TryGetValue(offset, out counts)) events[offset] = counts = new int[(int)Layer.Caret + 1];
            return counts;
        }

        // Offsets are UTF-16 units in the CLI's normalized text. The origin
        // accounts for the generated leading ellipsis of a clipped excerpt.
        public void Draw(TextBlock block, string text, string anchor, int origin, Brush highlight,
            IEnumerable<ReportData.Segment> edits)
        {
            var events = new SortedDictionary<int, int[]>();
            foreach (var part in edits)
            {
                if (part == null || part.start < 0 || part.length < 0 || part.start > text.Length - part.length) continue;
                if (part.length == 0) At(events, part.start)[(int)Layer.Caret] = 1;
                else
                {
                    At(events, part.start)[(int)Layer.Mark]++;
                    At(events, part.start + part.length)[(int)Layer.Mark]--;
                }
            }
            List<StyleRange> list;
            if (anchor != null && styles.TryGetValue(anchor, out list))
                foreach (var span in list)
                {
                    int start = span.Start - origin;
                    if (start < 0 || start > text.Length - span.Length) continue;
                    At(events, start)[(int)span.Style]++;
                    At(events, start + span.Length)[(int)span.Style]--;
                }
            At(events, text.Length);
            var active = new int[(int)Layer.Caret];
            int offset = 0;
            foreach (var entry in events)
            {
                if (entry.Key > offset)
                {
                    var run = new Run(text.Substring(offset, entry.Key - offset));
                    if (active[(int)Layer.Mark] > 0) run.Background = highlight;
                    if (active[(int)Layer.Italic] > 0) run.FontStyle = FontStyles.Italic;
                    if (active[(int)Layer.Bold] > 0) run.FontWeight = FontWeights.Bold;
                    bool sub = active[(int)Layer.Sub] > 0, sup = active[(int)Layer.Super] > 0;
                    if (sub != sup)
                    {
                        run.BaselineAlignment = sub ? BaselineAlignment.Subscript : BaselineAlignment.Superscript;
                        run.FontSize = Math.Round(block.FontSize * .78);
                    }
                    block.Inlines.Add(run);
                }
                if (entry.Value[(int)Layer.Caret] > 0) block.Inlines.Add(new Run("│") { Background = highlight });
                for (int i = 0; i < active.Length; i++) active[i] += entry.Value[i];
                offset = entry.Key;
            }
        }
    }
}
