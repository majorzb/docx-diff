using DocRefract.Core.Model;
using DocRefract.Core.Diff;
using System.Text.Json;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    private void CompareNode(DocumentNode b,DocumentNode c,DocumentNode d,
        IEnumerable<ChangeRecord> proposed,IEnumerable<ChangeRecord> actual,string? reason)
    {
        var fields=proposed.Concat(actual).ToArray();
        var text=b.Text!=c.Text || b.Text!=d.Text;
        bool hasFormat=fields.Any(f=>f.Category==ChangeCategory.Format);
        if(text || hasFormat || !b.Appearance.SequenceEqual(c.Appearance) || !b.Appearance.SequenceEqual(d.Appearance))
        {
            var source=new Passage(b.Text);
            var x=TokenMap.Align(source,new Passage(c.Text),ref budget);
            var y=ReferenceEquals(c,d)?x:TokenMap.AlignResult(source,x,new Passage(d.Text),ref budget);
            if(text)
            {
                var changes=x==null || y==null ? [] : Wording(source,x,y);
                if(changes.Count==0)
                {
                    var status=Decide(b.Text,c.Text,d.Text);
                    bool unsure=(x==null || y==null) && status==Outcome.Rewritten;
                    changes.Add(new("整段文字",unsure?Outcome.Uncertain:status,new(b.Text),new(c.Text),new(d.Text),
                        unsure?"超出逐词比对上限，需核对整段。":null));
                }
                Add(Aspect.Text,b.Anchor,c.Anchor,d.Anchor,changes,reason);
            }
            var runChanges=RunChanges(b,c,d,source,x,y);
            Add(Aspect.Format,b.Anchor,c.Anchor,d.Anchor,runChanges,reason);
            var format=Properties(proposed,actual,ChangeCategory.Format);
            if(hasFormat && format.Count==0 && runChanges.Count==0)
            {
                // The pairwise engine also detects properties outside the
                // supported character cascade. Never silently drop those.
                bool p=proposed.Any(f=>f.Category==ChangeCategory.Format);
                bool a=actual.Any(f=>f.Category==ChangeCategory.Format);
                // Lengths of identical runs can change solely with the text.
                // Do not attribute them to D if C and D have the same format.
                if(p || StyleSignature.HasFormatChange(c,d))
                {
                    var status=!p ? Outcome.Extra : !a ? Outcome.Rejected :
                        !StyleSignature.HasFormatChange(c,d) ? Outcome.Accepted : Outcome.Uncertain;
                    format.Add(new("其他格式",status,new(b.Style),new(c.Style),new(d.Style),
                        status==Outcome.Uncertain?"无法独立定位格式属性。":null));
                }
            }
            Add(Aspect.Format,b.Anchor,c.Anchor,d.Anchor,format,reason);
        }
        if(fields.Any(f=>f.Category==ChangeCategory.Layout))
        {
            var layout=Properties(proposed,actual,ChangeCategory.Layout);
            if(layout.Count==0)
            {
                string Value(DocumentNode n)=>n.Kind==NodeKind.Section?n.Style:n.Layout;
                layout.Add(Field("布局",Value(b),Value(c),Value(d)));
            }
            Add(Aspect.Layout,b.Anchor,c.Anchor,d.Anchor,layout,reason);
        }
        if(fields.Any(f=>f.Category==ChangeCategory.Media))
            Add(Aspect.Media,b.Anchor,c.Anchor,d.Anchor,[Field("图片内容",b.MediaHash,c.MediaHash,d.MediaHash)],reason);
        if(fields.Any(f=>f.Category==ChangeCategory.Content))
        {
            var objects=new List<Finding>();
            void Object(string name,Func<WordInfo?,string?> read)
            {
                string? before=read(b.Info),after=read(c.Info),saved=read(d.Info);
                if(before!=after || before!=saved) objects.Add(Field(name,before,after,saved));
            }
            static string? ListValue<T>(List<T>? list)=>list is {Count:>0} ? JsonSerializer.Serialize(list) : null;
            Object("公式",i=>i?.Equations.Count>0 ? string.Join("\n",i.Equations) : null);
            Object("引文",i=>ListValue(i?.Citations));
            Object("引用与链接",i=>ListValue(i?.References));
            Object("图表",i=>ListValue(i?.Charts));
            Object("自动编号",i=>i?.Numbering);
            Object("编号标签",i=>i?.NumberLabel);
            Object("批注",i=>i?.Comment is {} m ? JsonSerializer.Serialize(m with { Id="" }) : null);
            if(!text && objects.Count==0)
                objects.Add(new("其他文档标记",Outcome.Uncertain,new(b.Text),new(c.Text),new(d.Text),"文档标记需核对。"));
            Add(Aspect.Object,b.Anchor,c.Anchor,d.Anchor,objects,reason);
        }
    }

    private static Finding Field(string property,string? b,string? c,string? d)=>
        new(property,Decide(b,c,d),b==null?null:new(b),c==null?null:new(c),d==null?null:new(d));

    private static List<Finding> Properties(IEnumerable<ChangeRecord> proposed,IEnumerable<ChangeRecord> actual,ChangeCategory category)
    {
        static ILookup<(string Source,string Property),StyleChange> Index(IEnumerable<ChangeRecord> changes,ChangeCategory category)=>
            changes.Where(f=>f.Category==category).SelectMany(f=>f.StyleChanges??[]).Where(f=>f.Source!="生效字符格式").ToLookup(f=>(f.Source,f.Property));
        var x=Index(proposed,category);
        var y=Index(actual,category);
        var result=new List<Finding>();
        foreach(var key in x.Concat(y).Select(g=>g.Key).Distinct())
        {
            var p=x[key].FirstOrDefault(); var a=y[key].FirstOrDefault();
            string? old=(p??a)!.Before;
            var item=Field(key.Source+" · "+key.Property,old,p==null?old:p.After,a==null?old:a.After);
            if(x[key].Count()>1 || y[key].Count()>1 || p!=null && a!=null && p.Before!=a.Before)
                item=item with {Status=Outcome.Uncertain,Reason="该属性有多个来源。"};
            result.Add(item);
        }
        return result;
    }

    private static List<Finding> Wording(Passage source,TokenMap x,TokenMap y)
    {
        var findings=new List<Finding>();
        var c=x.Target; var d=y.Target;
        bool ambiguous=false;
        int first=-1,end=0,left=0,right=0,saved=0,last=0;
        Outcome status=default;

        void Flush()
        {
            if(first<0) return;
            string name=first==end?"插入文字":left==right && status!=Outcome.Extra?"删除文字":"文字";
            findings.Add(new(name,ambiguous?Outcome.Uncertain:status,
                source.Slice(first,end),c.Slice(left,right),d.Slice(saved,last),
                ambiguous?"相同代价的词序对应有多种，无法唯一定位。":null));
            first=-1;
        }

        for(int i=0;i<=source.Count;i++)
        {
            int a=x.Left[i],b=x.Right[i],u=y.Left[i],v=y.Right[i];
            if(a!=b || u!=v)
            {
                Flush();
                string suggestion=c.Slice(a,b).Value, actual=d.Slice(u,v).Value;
                var outcome=Decide("",suggestion,actual);
                if(outcome==Outcome.Rewritten && v-u<b-a &&
                    IsSubsequence(c.Tokens.AsSpan(a,b-a),d.Tokens.AsSpan(u,v-u))) outcome=Outcome.Partial;
                bool uncertain=(x.AmbiguousGap[i] || y.AmbiguousGap[i]) && source.Text!=d.Text && c.Text!=d.Text;
                findings.Add(new("插入文字",uncertain?Outcome.Uncertain:outcome,source.Slice(i,i),c.Slice(a,b),d.Slice(u,v),
                    uncertain?"插入位置不唯一。":null));
            }
            if(i==source.Count) break;
            string old=source.Tokens[i], next=b==x.Left[i+1]?"":c.Tokens[b], value=v==y.Left[i+1]?"":d.Tokens[v];
            if(old==next && old==value) { Flush(); continue; }
            var decision=Decide(old,next,value);
            bool unsure=(x.Ambiguous[i] || y.Ambiguous[i]) && source.Text!=d.Text && c.Text!=d.Text;
            if(first>=0 && (decision!=status || unsure!=ambiguous || (left==right)!=(next=="") || (saved==last)!=(value==""))) Flush();
            if(first<0)
            {
                first=i; left=b; saved=v; status=decision; ambiguous=unsure;
            }
            end=i+1; right=x.Left[end]; last=y.Left[end];
        }
        Flush();
        return findings;
    }

    private static bool IsSubsequence(ReadOnlySpan<string> full,ReadOnlySpan<string> part)
    {
        int i=0;
        foreach(var token in full) if(i<part.Length && token==part[i]) i++;
        return i==part.Length;
    }
}
