using DocRefract.Core.Model;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    private sealed record NewFormat(string Field,CharacterValue? Proposed,CharacterValue Saved,
        Outcome Status,string? Reason);

    // New words have no character properties in the base. Compare only the
    // retained words at this boundary, keeping their original paragraph offsets.
    private void InsertedFormats(List<Finding> changes,int gap,TokenMap x,TokenMap y,
        FormatReader proposed,FormatReader actual)
    {
        int a=x.Left[gap],b=x.Right[gap],u=y.Left[gap],v=y.Right[gap];
        var c=x.Target;
        var d=y.Target;
        var spans=new List<(NewFormat Delta,int C,int D,int Count)>();
        var previous=new Dictionary<NewFormat,int>();
        bool ambiguous=c.Text!=d.Text && (x.AmbiguousGap[gap] || y.AmbiguousGap[gap]);
        if(a==b)
            for(int k=u;k<v;k++) Compare(-1,k,false);
        else if(c.Tokens.AsSpan(a,b-a).SequenceEqual(d.Tokens.AsSpan(u,v-u)))
            for(int k=u;k<v;k++) Compare(a+k-u,k,false);
        else
        {
            var left=new Passage(c.Slice(a,b).Value);
            var right=new Passage(d.Slice(u,v).Value);
            var map=TokenMap.Align(left,right,ref budget);
            if(map==null || left.Count!=b-a || right.Count!=v-u)
            {
                changes.Add(new("插入文字的格式",Outcome.Uncertain,null,c.Slice(a,b),d.Slice(u,v),
                    "无法逐词核对新增文字的格式。"));
                return;
            }
            for(int i=0;i<=left.Count;i++)
            {
                for(int k=map.Left[i];k<map.Right[i];k++)
                    Compare(-1,u+k,map.AmbiguousGap[i]);
                if(i==left.Count || map.Right[i]==map.Left[i+1]) continue;
                int j=map.Right[i];
                Compare(a+i,u+j,map.Ambiguous[i] || left.Tokens[i]!=right.Tokens[j]);
            }
        }
        foreach(var (delta,j,k,count) in spans)
            changes.Add(new(delta.Field,delta.Status,null,
                delta.Proposed==null?null:Show(c,j,j+count,delta.Proposed),
                Show(d,k,k+count,delta.Saved),delta.Reason));

        void Compare(int j,int k,bool unsure)
        {
            var next=j<0?null:proposed.Read(c,j);
            var saved=actual.Read(d,k);
            foreach(var field in saved.Keys.Union(next?.Keys.AsEnumerable()??[]))
            {
                var fallback=DefaultFor(field);
                var q=next?.GetValueOrDefault(field,fallback);
                var r=saved.GetValueOrDefault(field,fallback);
                if((q==null || q.Value==fallback.Value) && r.Value==fallback.Value) continue;
                // Ordinary inherited formatting around an insertion is not a
                // separate suggestion. Preserve specific scientific notation.
                if((q==null || q.Value==r.Value) && field!="上下标" &&
                    (r.Source.StartsWith("样式 ",StringComparison.Ordinal) || field is not ("斜体" or "加粗"))) continue;
                string? reason=ambiguous || unsure ? "新增文字之间的格式对应不唯一。" :
                    q?.Value=="未知" || r.Value=="未知" ? "样式继承链无法完整解析。":null;
                var status=reason!=null ? Outcome.Uncertain :
                    q==null || q.Value==fallback.Value ? Outcome.Extra :
                    q.Value==r.Value ? Outcome.Accepted : r.Value==fallback.Value ? Outcome.Rejected : Outcome.Rewritten;
                var delta=new NewFormat(field,q,r,status,reason);
                if(previous.TryGetValue(delta,out int pos))
                {
                    var last=spans[pos];
                    if(last.D+last.Count==k && (j<0 || last.C+last.Count==j))
                    {
                        spans[pos]=(delta,last.C,last.D,last.Count+1);
                        continue;
                    }
                }
                previous[delta]=spans.Count;
                spans.Add((delta,j,k,1));
            }
        }
    }
}
