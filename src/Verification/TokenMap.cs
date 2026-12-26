using System.Globalization;
using System.Text;

namespace DocxDiff.Verification;

// All coordinates are in the normalized snapshot, never Word Range offsets.
internal sealed class Passage
{
    public string Text { get; }
    public string[] Tokens { get; }
    public int[] Offsets { get; }
    public int Count=>Tokens.Length;

    public Passage(string text)
    {
        Text=text;
        var offsets=new List<int>();
        int last=0;
        var elements=StringInfo.GetTextElementEnumerator(text);
        while(elements.MoveNext())
        {
            int start=elements.ElementIndex;
            var rune=Rune.GetRuneAt(text,start);
            if (rune.Value==32) { last=0; continue; }
            int kind=Rune.IsDigit(rune) ? 1 :
                Rune.IsLetter(rune) && rune.Value is not (>=0x3400 and <=0x9fff or >=0x20000 and <=0x323af) ? 2 : 0;
            if (kind==0 || kind!=last) offsets.Add(start);
            last=kind;
        }
        offsets.Add(text.Length);
        Offsets=offsets.ToArray();
        Tokens=new string[Offsets.Length-1];
        for(int i=0;i<Count;i++) Tokens[i]=text[Offsets[i]..Offsets[i+1]].TrimEnd(' ');
    }

    public Evidence Slice(int start,int end,string? value=null)
    {
        int left=Offsets[start],right=Offsets[end];
        if (right>left && Text[right-1]==' ') right--;
        int from=Math.Max(0,left-32),to=Math.Min(Text.Length,right+32);
        if (from>0 && char.IsLowSurrogate(Text[from])) from--;
        if (to<Text.Length && char.IsLowSurrogate(Text[to])) to++;
        return new(value??Text[left..right],left,right-left,
            (from>0?"…":"")+Text[from..to]+(to<Text.Length?"…":""),left-from+(from>0?1:0));
    }
}

// At each base boundary, [Left,Right) contains only inserted tokens. The
// following base token maps to [Right[i],Left[i+1]) or an empty deletion.
internal sealed class TokenMap
{
    public int[] Left { get; }
    public int[] Right { get; }
    public bool[] Ambiguous { get; }
    public bool[] AmbiguousGap { get; }
    public Passage Target { get; }

    private TokenMap(Passage source,Passage target)
    {
        Left=new int[source.Count+1];
        Right=new int[source.Count+1];
        Ambiguous=new bool[source.Count];
        AmbiguousGap=new bool[source.Count+1];
        Target=target;
    }

    // If a whole proposed (or original) sentence survives intact, an appended
    // sentence must not steal its final period or a common word like "were".
    // Only anchor at a unique, independent sentence boundary. Same-gap edits
    // and competing endpoint matches still go through ordinary alignment.
    public static TokenMap? AlignResult(Passage source,TokenMap? suggestion,Passage result,ref long budget)
    {
        static bool Stop(string token)=>token is "." or "!" or "?" or "。" or "？" or "！";
        static int Locate(Passage candidate,Passage target)
        {
            if(candidate.Count<2 || candidate.Count>=target.Count || !Stop(candidate.Tokens[^1])) return -1;
            int offset=target.Text.IndexOf(candidate.Text,StringComparison.Ordinal);
            if(offset<0 || offset!=target.Text.LastIndexOf(candidate.Text,StringComparison.Ordinal)) return -1;
            int start=Array.BinarySearch(target.Offsets,offset);
            if(start<0 || start+candidate.Count>target.Count || start>0 && !Stop(target.Tokens[start-1])) return -1;
            return target.Tokens.AsSpan(start,candidate.Count).SequenceEqual(candidate.Tokens) ? start : -1;
        }
        if(suggestion!=null && result.Text!=source.Text && result.Text!=suggestion.Target.Text)
        {
            int original=Locate(source,result), proposed=Locate(suggestion.Target,result);
            if((original>=0)!=(proposed>=0))
            {
                int start=Math.Max(original,proposed);
                var endpoint=proposed>=0?suggestion:Align(source,source,ref budget)!;
                if((start==0 || suggestion.Right[0]==0) &&
                    (start+endpoint.Target.Count==result.Count || suggestion.Left[^1]==suggestion.Right[^1]))
                {
                    var map=new TokenMap(source,result);
                    for(int i=0;i<=source.Count;i++)
                    {
                        map.Left[i]=start+endpoint.Left[i];
                        map.Right[i]=start+endpoint.Right[i];
                    }
                    map.Left[0]=0;
                    map.Right[^1]=result.Count;
                    return map;
                }
            }
        }
        return Align(source,result,ref budget);
    }

    public static TokenMap? Align(Passage source,Passage target,ref long budget)
    {
        int n=source.Count,m=target.Count;
        var map=new TokenMap(source,target);
        if(source.Text==target.Text)
        {
            for(int i=0;i<=n;i++) map.Left[i]=map.Right[i]=i;
            return map;
        }
        long cells=(long)(n+1)*(m+1);
        if(cells>Math.Min(budget,1_500_000)) return null;
        budget-=cells;
        var score=new int[n+1,m+1];
        int Cost(int i,int j)
        {
            var a=source.Tokens[i]; var b=target.Tokens[j];
            if (a==b) return 0;
            if (char.IsWhiteSpace(a[0]) || char.IsWhiteSpace(b[0])) return 5;
            return char.IsLetterOrDigit(a[0])==char.IsLetterOrDigit(b[0]) ? 2 : 3;
        }
        for(int i=0;i<=n;i++) score[i,0]=i*2;
        for(int j=0;j<=m;j++) score[0,j]=j*2;
        for(int i=1;i<=n;i++)
        for(int j=1;j<=m;j++)
            score[i,j]=Math.Min(score[i-1,j-1]+Cost(i-1,j-1),Math.Min(score[i-1,j],score[i,j-1])+2);

        // Trace one edit script, then check every optimal predecessor. Repeated
        // words can admit several optimal placements even with the same score.
        int x=n,y=m;
        map.Right[n]=m;
        while(x>0 || y>0)
        {
            if(x>0 && y>0 && score[x,y]==score[x-1,y-1]+Cost(x-1,y-1))
            {
                map.Left[x]=y;
                map.Right[--x]=--y;
            }
            else if(x>0 && score[x,y]==score[x-1,y]+2)
            {
                map.Left[x]=y;
                map.Right[--x]=y;
            }
            else y--;
        }
        var live=new bool[n+1,m+1];
        live[n,m]=true;
        for(int i=n;i>=0;i--)
        for(int j=m;j>=0;j--)
        {
            if(!live[i,j]) continue;
            if(j>0 && score[i,j]==score[i,j-1]+2)
            {
                live[i,j-1]=true;
                if(j<=map.Left[i] || j>map.Right[i]) map.AmbiguousGap[i]=true;
            }
            if(i==0) continue;
            if(score[i,j]==score[i-1,j]+2) Visit(j);
            if(j>0 && score[i,j]==score[i-1,j-1]+Cost(i-1,j-1)) Visit(j-1);
            void Visit(int previous)
            {
                live[i-1,previous]=true;
                if(j!=map.Left[i] || previous!=map.Right[i-1]) map.Ambiguous[i-1]=true;
                if(j!=map.Left[i]) map.AmbiguousGap[i]=true;
                if(previous!=map.Right[i-1]) map.AmbiguousGap[i-1]=true;
            }
        }
        return map;
    }
}
