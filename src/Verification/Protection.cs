using DocRefract.Core.Model;

namespace DocxDiff.Verification;


internal sealed partial class Verifier
{
    // A risk is a reason to inspect the saved result. An accepted suggestion
    // may still change a measurement or turn a field into ordinary text.
    private readonly Dictionary<string,int> equationDelta=new(StringComparer.Ordinal);

    private void CountEquations(IEnumerable<DocumentNode> nodes,int sign)
    {
        foreach(var node in nodes)
        foreach(var equation in node.Info?.Equations??[])
            equationDelta[equation]=equationDelta.GetValueOrDefault(equation)+sign;
    }

    private IEnumerable<Risk> EquationRisks(IEnumerable<string> before,IEnumerable<string> after,bool moved)
    {
        var a=before.ToArray();
        var b=after.ToArray();
        if(a.Length==0 && b.Length==0) yield break;
        if(a.SequenceEqual(b) && !moved) yield break;
        if(a.Any(eq=>equationDelta.GetValueOrDefault(eq)<0))
            yield return new("formulaLoss","原公式的出现次数减少，请核对公式是否遗漏、改写或转成普通文字。");
        if(b.Any(eq=>equationDelta.GetValueOrDefault(eq)>0))
            yield return new("formulaGain","结果稿出现新增或重复的公式，请核对表达式及出现次数。");
        if(moved || a.Concat(b).Any(eq=>equationDelta.GetValueOrDefault(eq)==0))
            yield return new("formulaLocation","公式所在位置或顺序有变化，请核对所属段落、编号和引用。");
    }

    private static bool ProtectedRun(DocumentNode node,Evidence? evidence,Func<CharacterLook,bool> test)
    {
        if(evidence?.Start is not int start || evidence.Length is not int length || length==0) return false;
        int left=0,right=node.Appearance.Length;
        while(left<right)
        {
            int mid=left+(right-left)/2;
            if(node.Appearance[mid].End<=start) left=mid+1;
            else right=mid;
        }
        for(int j=left;j<node.Appearance.Length && node.Appearance[j].Start<start+length;j++)
            if(test(node.Appearance[j].Look)) return true;
        return false;
    }

    private IEnumerable<Risk> Risks(Aspect category,string? from,string? to,Finding[] parts)
    {
        if(from==null || to==null || !baseline.TryGetValue(from,out var b) || !result.TryGetValue(to,out var d)) yield break;
        var changed=parts.Where(f=>f.Base?.Value!=f.Result?.Value).ToArray();
        if(changed.Length==0) yield break;
        if(category==Aspect.Text)
        {
            var numeric=Manuscript.ChangedMeasurements(b.Text,d.Text);
            if(numeric!=null && changed.Any(f=>numeric(f.Base?.Start,f.Base?.Length,f.Result?.Start,f.Result?.Length)))
                yield return new("number","数值、符号或单位有变化，请核对原始数据和量级。");
            if(changed.Any(f=>ProtectedRun(b,f.Base,l=>l.Vertical.Value is "上标" or "下标") &&
                !ProtectedRun(d,f.Result,l=>l.Vertical.Value is "上标" or "下标")))
                yield return new("vertical","原文带上下标的文字已删除或改写，请核对指数、单位和化学式。");
            if(changed.Any(f=>f.Result?.Length==0 && ProtectedRun(b,f.Base,l=>l.Italic.Value=="开启")))
                yield return new("italic","改写删除了斜体文字，请核对术语或变量。");
        }
        if(category==Aspect.Format)
        {
            if(changed.Any(f=>f.Property=="上下标"))
                yield return new("vertical","上下标发生变化，请核对指数、单位和化学式。");
            if(changed.Any(f=>f.Property=="加粗" && f.Base?.Source!=f.Result?.Source &&
                (f.Base?.Source?.StartsWith("样式 ")==true || f.Result?.Source?.StartsWith("样式 ")==true)))
                yield return new("bold","继承样式与字符设置共同改变了加粗状态，请核对强调范围。");
            if(changed.Any(f=>f.Property=="斜体" && (b.Text!=d.Text || f.Base?.Length<b.Text.Length ||
                f.Result?.Length<d.Text.Length)))
                yield return new("italic","局部文字或改写词的斜体状态变化，请核对术语和变量。");
            if(changed.Any(f=>f.Property.EndsWith("字体",StringComparison.Ordinal) &&
                f.Base?.Length<b.Text.Length && f.Result?.Length<d.Text.Length && b.Text!=d.Text))
                yield return new("font","局部改写同时改变了字体，请核对符号和原文字形。");
        }
        if(category==Aspect.Layout && b.Info?.Table!=null &&
            (b.Info.CellMerge!=d.Info?.CellMerge || changed.Any(f=>f.Property is "表格布局 · 行首空列" or "表格布局 · 行尾空列")))
            yield return new("tableSpan","表格跨列、合并关系或空列有变化，请核对表头与数据的对应关系。");
        if(category==Aspect.Media) yield return new("media","图片内容发生变化，请对照原图和图注。");
        if(category!=Aspect.Object) yield break;
        if(changed.Any(f=>f.Property=="公式"))
            foreach(var risk in EquationRisks(b.Info?.Equations??[],d.Info?.Equations??[],false)) yield return risk;
        if(changed.Any(f=>f.Property is "引文" or "引用与链接"))
        {
            static IEnumerable<(string,string)> Keys(WordInfo? info)=>
                (info?.Citations??[]).Concat(info?.References??[]).Select(r=>(r.Source,r.Key));
            if(!Keys(b.Info).SequenceEqual(Keys(d.Info)))
                yield return new("reference",b.Text==d.Text ? "显示文字未变，引用域或链接目标已变化，请检查是否变成了静态文字。"
                    : "引用身份或链接目标变化，请核对文献和交叉引用。");
        }
        if(changed.Any(f=>f.Property=="图表"))
            yield return new("chart","图表内容或数据源变化，请核对图中数据。");
    }

    private IEnumerable<Risk> StructureRisks(ChangeRecord? edit)
    {
        if(edit==null) yield break;
        if(Role(edit)!=null)
            yield return new("tableStructure","表格行列或单元格结构改变，请核对表头、顺序和各行数据。");
        if(BookmarkName(edit)!=null)
            yield return new("bookmark","书签范围或目标有变化，请核对依赖它的交叉引用。");
        if(edit.BeforeMediaHash!=edit.AfterMediaHash)
            yield return new("media","插图有增删或替换，请核对图片及其位置。");
        var nodes=edit.CellChanges??[edit];
        var a=edit.BeforeParts?.Select(n=>n.Info)??nodes.Select(n=>n.BeforeInfo);
        var b=edit.AfterParts?.Select(n=>n.Info)??nodes.Select(n=>n.AfterInfo);
        foreach(var risk in EquationRisks(a.SelectMany(i=>i?.Equations??[]),b.SelectMany(i=>i?.Equations??[]),
            edit.Operation is ChangeOperation.Move or ChangeOperation.Split or ChangeOperation.Merge)) yield return risk;
        if(a.Concat(b).Any(i=>i?.Citations.Count>0 || i?.References.Count>0))
            yield return new("reference","结构调整涉及引用域或链接，请核对目标和显示内容。");
        if(Manuscript.ChangedMeasurements(edit.BeforeText??"",edit.AfterText??"")!=null)
            yield return new("number","结构调整涉及数值或单位变化，请对照原始数据。");
    }
}
