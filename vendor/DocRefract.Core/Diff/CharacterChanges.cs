using DocRefract.Core.Model;

namespace DocRefract.Core.Diff;

public static partial class StyleSignature
{
    // Compare the union of both sets of boundaries, not the segmentation of
    // runs. A direct "off" must not disappear into an inherited "on".
    private static IEnumerable<StyleChange> CharacterChanges(DocumentNode before,DocumentNode after)
    {
        if(before.Text!=after.Text || before.Appearance.SequenceEqual(after.Appearance)) yield break;
        int i=0,j=0;
        static CharacterLook At(AppearanceRange[] ranges,ref int pos,int offset,ref int next)
        {
            while(pos<ranges.Length && ranges[pos].End<=offset) pos++;
            if(pos<ranges.Length)
            {
                var range=ranges[pos];
                if(range.Start<=offset)
                {
                    next=Math.Min(next,range.End);
                    return range.Look;
                }
                next=Math.Min(next,range.Start);
            }
            return CharacterLook.Default;
        }
        for(int start=0;start<before.Text.Length;)
        {
            int end=before.Text.Length;
            var x=At(before.Appearance,ref i,start,ref end);
            var y=At(after.Appearance,ref j,start,ref end);
            if(x!=y && !before.Text.AsSpan(start,end-start).IsWhiteSpace())
            {
                foreach(var (name,old,current) in new[]{("斜体",x.Italic,y.Italic),("加粗",x.Bold,y.Bold),("上下标",x.Vertical,y.Vertical)})
                {
                    if(old.Value==current.Value || old.Value=="未知" || current.Value=="未知") continue;
                    yield return new("生效字符格式",$"{name} [{start},{end})",
                        $"{old.Value}（{old.Source}）",$"{current.Value}（{current.Source}）");
                }
            }
            start=end;
        }
    }
}
