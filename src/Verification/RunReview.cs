using DocRefract.Core.Model;
using DocRefract.Core.Diff;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    private sealed class FormatReader(DocumentNode node)
    {
        private readonly List<FormatRange> ranges=StyleSignature.Comparable(node.Info);
        private int first, appearance;

        // Positions are local to each file. For a mixed word the relative
        // offsets describe evidence, not a correspondence inside its rewrite.
        public Dictionary<string,CharacterValue> Read(Passage text,int index)
        {
            int start=text.Offsets[index], end=start+text.Tokens[index].Length;
            while(first<ranges.Count && ranges[first].Start+ranges[first].Length<=start) first++;
            var result=new Dictionary<string,CharacterValue>();
            for(int j=first;j<ranges.Count && ranges[j].Start<end;j++)
            {
                var range=ranges[j];
                bool full=range.Start<=start && range.Start+range.Length>=end;
                string scope=full?"":$" [{Math.Max(start,range.Start)-start},{Math.Min(end,range.Start+range.Length)-start})";
                foreach(var field in range.Style.Split(" · ",StringSplitOptions.RemoveEmptyEntries))
                {
                    if(field is "上标" or "下标" or "斜体" or "加粗") continue;
                    var part=field.Split(' ',2);
                    var (name,value)=field.EndsWith(" pt",StringComparison.Ordinal)
                        ? ("字号",field) : (part[0],part.Length>1?part[1]:"开启");
                    result[name+scope]=new(value,"直接格式");
                }
            }
            var runs=node.Appearance;
            while(appearance<runs.Length && runs[appearance].End<=start) appearance++;
            if(appearance<runs.Length && runs[appearance].Start<end)
            {
                ReadProperty("斜体",l=>l.Italic);
                ReadProperty("加粗",l=>l.Bold);
                ReadProperty("上下标",l=>l.Vertical);
            }
            return result;

            void ReadProperty(string name,Func<CharacterLook,CharacterValue> read)
            {
                var segments=new List<(int End,CharacterValue Value)>();
                void Append(int stop,CharacterValue value)
                {
                    if(segments.Count>0 && segments[^1].Value==value) segments[^1]=(stop,value);
                    else segments.Add((stop,value));
                }
                int at=start;
                for(int j=appearance;j<runs.Length && runs[j].Start<end;j++)
                {
                    var range=runs[j];
                    if(range.Start>at) Append(range.Start,read(CharacterLook.Default));
                    at=Math.Min(range.End,end);
                    Append(at,read(range.Look));
                }
                if(at<end) Append(end,read(CharacterLook.Default));
                var value=segments[0].Value;
                if(segments.All(s=>s.Value.Value==value.Value))
                {
                    if(value!=read(CharacterLook.Default)) result[name]=value;
                    return;
                }
                result[name]=new(string.Join(" / ",segments.Select((s,k)=>
                    $"[{(k==0?0:segments[k-1].End-start)},{s.End-start}) {s.Value.Value}")),"词内多种格式");
            }
        }
    }

    private static CharacterValue DefaultFor(string property)=>property switch
    {
        "斜体" or "加粗"=>CharacterLook.Default.Italic,
        "上下标"=>CharacterLook.Default.Vertical,
        _=>new("未设置","默认")
    };

    private sealed record RunDelta(string Field,CharacterValue Old,CharacterValue Next,CharacterValue? Actual,
        Outcome Status,string? Reason);

    private static Evidence Show(Passage t,int a,int b,CharacterValue v)=>t.Slice(a,b,v.Value) with { Source=v.Source };

    private List<Finding> RunChanges(DocumentNode b,DocumentNode c,DocumentNode d,Passage source,TokenMap? x,TokenMap? y)
    {
        var changes=new List<Finding>();
        if(x==null || y==null || new[]{b,c,d}.All(n=>n.Appearance.Length==0 && n.Info?.Formatting.Count is null or 0))
            return changes;
        var before=new FormatReader(b);
        var proposed=new FormatReader(c);
        var actual=new FormatReader(d);
        var spans=new List<(RunDelta Delta,int First,int End)>();
        var previous=new Dictionary<RunDelta,int>();
        for(int i=0;i<=source.Count;i++)
        {
            if(y.Left[i]<y.Right[i]) InsertedFormats(changes,i,x,y,proposed,actual);
            if(i==source.Count) break;
            int j=x.Right[i], k=y.Right[i];
            bool deleted=k==y.Left[i+1];
            if(j==x.Left[i+1])
            {
                // Rejecting a deletion does not imply retaining the old format.
                if(!deleted)
                {
                    var original=before.Read(source,i);
                    var retained=actual.Read(y.Target,k);
                    foreach(string field in original.Keys.Union(retained.Keys))
                    {
                        var a=original.GetValueOrDefault(field,DefaultFor(field));
                        var v=retained.GetValueOrDefault(field,DefaultFor(field));
                        if(a.Value==v.Value) continue;
                        bool unsure=x.Ambiguous[i] || y.Ambiguous[i] || source.Tokens[i]!=y.Target.Tokens[k]
                            || a.Value=="未知" || v.Value=="未知";
                        changes.Add(new(field,unsure?Outcome.Uncertain:Outcome.Extra,Show(source,i,i+1,a),null,
                            Show(y.Target,k,k+1,v),unsure?"建议删除的文字在结果稿中无法唯一对应。":"结果稿保留了建议删除的文字，并另改了格式。"));
                    }
                }
                continue;
            }
            var old=before.Read(source,i);
            var next=proposed.Read(x.Target,j);
            var saved=deleted?[]:actual.Read(y.Target,k);
            foreach(var field in old.Keys.Union(next.Keys).Union(saved.Keys))
            {
                var fallback=DefaultFor(field);
                var p=old.GetValueOrDefault(field,fallback);
                var q=next.GetValueOrDefault(field,fallback);
                var r=deleted?null:saved.GetValueOrDefault(field,fallback);
                bool origin=p.Value==q.Value && (r==null || p.Value==r.Value);
                if(origin && p.Source==q.Source && (r==null || p.Source==r.Source)) continue;
                var reason=deleted?"结果稿中没有对应文字。":
                    p.Value=="未知" || q.Value=="未知" || r?.Value=="未知" ? "样式继承链无法完整解析。":
                    (b.Text==d.Text && p==r || c.Text==d.Text && q==r) ? null:
                    x.Ambiguous[i] || y.Ambiguous[i] ? "格式所附文字的对应位置不唯一。":
                    (field.Contains('[') || p.Source=="词内多种格式" || q.Source=="词内多种格式" || r?.Source=="词内多种格式") &&
                        (source.Tokens[i]!=x.Target.Tokens[j] || source.Tokens[i]!=y.Target.Tokens[k]) ?
                        "改写词内含多种格式，需查看各自范围。":null;
                var status=reason!=null ? Outcome.Uncertain : origin ? Decide(p.Source,q.Source,r?.Source)
                    : Decide(p.Value,q.Value,r?.Value);
                var delta=new RunDelta(field+(origin?"来源":""),p,q,r,status,reason);
                if(previous.TryGetValue(delta,out int at) && spans[at].End==i &&
                    x.Left[i]==x.Right[i] && y.Left[i]==y.Right[i])
                    spans[at]=(delta,spans[at].First,i+1);
                else
                {
                    previous[delta]=spans.Count;
                    spans.Add((delta,i,i+1));
                }
            }
        }
        foreach(var (delta,start,end) in spans)
        {
            changes.Add(new(delta.Field,delta.Status,Show(source,start,end,delta.Old),
                Show(x.Target,x.Right[start],x.Left[end],delta.Next),
                delta.Actual==null?null:Show(y.Target,y.Right[start],y.Left[end],delta.Actual),delta.Reason));
        }
        return changes.OrderBy(f=>f.Result?.Start??f.Suggestion?.Start).ToList();
    }
}
