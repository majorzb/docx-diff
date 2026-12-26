using DocRefract.Core.Model;
using DocRefract.Core.Diff;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    private sealed class FormatReader(DocumentNode node)
    {
        private readonly List<FormatRange> ranges=StyleSignature.Comparable(node.Info);
        private int first;

        // Use offsets in each version independently. Offsets in a replacement
        // word are only comparable when the whole word has one style.
        public Dictionary<string,string> Read(Passage text,int index)
        {
            int start=text.Offsets[index], end=start+text.Tokens[index].Length;
            while(first<ranges.Count && ranges[first].Start+ranges[first].Length<=start) first++;
            var result=new Dictionary<string,string>();
            for(int j=first;j<ranges.Count && ranges[j].Start<end;j++)
            {
                var range=ranges[j];
                bool full=range.Start<=start && range.Start+range.Length>=end;
                string scope=full?"":$" [{Math.Max(start,range.Start)-start},{Math.Min(end,range.Start+range.Length)-start})";
                foreach(var field in range.Style.Split(" · ",StringSplitOptions.RemoveEmptyEntries))
                {
                    var part=field.Split(' ',2);
                    var (name,value)=field switch
                    {
                        "上标" or "下标"=>("上下标",field),
                        _ when field.EndsWith(" pt",StringComparison.Ordinal)=>("字号",field),
                        _=>(part[0],part.Length>1?part[1]:"开启")
                    };
                    result[name+scope]=value;
                }
            }
            return result;
        }
    }

    private static List<Finding> RunChanges(DocumentNode b,DocumentNode c,DocumentNode d,Passage source,TokenMap? x,TokenMap? y)
    {
        var changes=new List<Finding>();
        if(x==null || y==null || new[]{b,c,d}.All(n=>n.Info?.Formatting.Count is null or 0)) return changes;
        var before=new FormatReader(b);
        var proposed=new FormatReader(c);
        var actual=new FormatReader(d);
        for(int i=0;i<source.Count;i++)
        {
            int j=x.Right[i], k=y.Right[i];
            if(j==x.Left[i+1]) continue;
            bool deleted=k==y.Left[i+1];
            var old=before.Read(source,i);
            var next=proposed.Read(x.Target,j);
            var saved=deleted?[]:actual.Read(y.Target,k);
            foreach(var field in old.Keys.Union(next.Keys).Union(saved.Keys))
            {
                var p=old.GetValueOrDefault(field);
                var q=next.GetValueOrDefault(field);
                var r=saved.GetValueOrDefault(field);
                if(p==q && (deleted || p==r)) continue;
                var reason=deleted?"结果稿中没有对应文字。":
                    (b.Text==d.Text && p==r || c.Text==d.Text && q==r) ? null:
                    (x.Ambiguous[i] || y.Ambiguous[i]) && b.Text!=d.Text && c.Text!=d.Text?"格式所附文字的对应位置不唯一。":
                    field.Contains('[') && (source.Tokens[i]!=x.Target.Tokens[j] || source.Tokens[i]!=y.Target.Tokens[k]) ?
                        "改写词内含多种格式，需查看各自范围。":null;
                changes.Add(new(field,reason==null?Decide(p,q,r):Outcome.Uncertain,
                    source.Slice(i,i+1,p??"未设置"),x.Target.Slice(j,j+1,q??"未设置"),
                    deleted?null:y.Target.Slice(k,k+1,r??"未设置"),reason));
            }
        }
        return changes;
    }
}
