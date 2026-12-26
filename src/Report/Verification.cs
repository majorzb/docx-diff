using System.Text;
using DocxDiff.Verification;
using DocRefract.Core;

static partial class Review
{
    static string Label(Outcome value)=>value switch
    {
        Outcome.Accepted=>"已采纳", Outcome.Rejected=>"未采纳", Outcome.Partial=>"部分采纳",
        Outcome.Rewritten=>"另有改写", Outcome.Uncertain=>"无法确定", Outcome.Extra=>"额外修改",
        _=>throw new ArgumentOutOfRangeException(nameof(value))
    };
    static string Label(Aspect value)=>value switch
    {
        Aspect.Text=>"文字", Aspect.Format=>"格式", Aspect.Layout=>"布局", Aspect.Structure=>"结构",
        Aspect.Object=>"文档对象", Aspect.Media=>"图片", _=>throw new ArgumentOutOfRangeException(nameof(value))
    };

    public static string Verification(VerificationReport report)
    {
        var body=new StringBuilder();
        void DraftInfo(string title,Draft draft)
        {
            string view=draft.View==RevisionView.Final?"接受后":"拒绝后";
            body.Append($"<div title='{E(draft.Sha256)}'><small>{title} · {view}视图</small><strong>{E(draft.Name)}</strong></div>");
        }
        body.Append("<div class='drafts'>");
        DraftInfo("基准稿",report.Base);
        DraftInfo("建议稿",report.Suggestion);
        DraftInfo("结果稿",report.Result);
        body.Append("</div><p>根据三份文件判断保存结果。采纳状态不代表实际操作记录。文字与格式分开核对，建议范围外的改动单列。</p>");
        if(report.Warnings.Length>0)
        {
            body.Append("<details class='notice' open><summary>提取与修订提示</summary>");
            foreach(var w in report.Warnings) body.Append($"<div>{E(Warning(w))}</div>");
            body.Append("</details>");
        }
        if(report.Result.RevisionMarkCount>0)
        {
            body.Append($"<details class='notice'><summary>结果稿尚有修订 · 拒绝与接受视图的净差异 {report.Pending.Length} 处</summary>");
            foreach(var p in report.Pending)
                body.Append($"<div><b>{E(Location(p.OriginalAnchor))} → {E(Location(p.FinalAnchor))}</b> · {p.Category} / {p.Operation}<br>{E(p.OriginalText)} → {E(p.FinalText)}</div>");
            body.Append("</details>");
        }
        body.Append($"<nav><div class='filters'><button data-status='all' aria-pressed='true'>全部 {report.Items.Count}</button>");
        foreach(var status in Enum.GetValues<Outcome>())
        {
            int n=report.Items.Count(i=>i.Status==status);
            if(n>0) body.Append($"<button data-status='{status}' aria-pressed='false'>{Label(status)} {n}</button>");
        }
        body.Append("</div><div class='controls'><input id='query' type='search' placeholder='搜索文字、位置或属性' aria-label='搜索'><select id='category' aria-label='类别'><option value=''>所有类别</option>");
        foreach(var type in report.Items.Select(i=>i.Category).Distinct())
            body.Append($"<option value='{type}'>{Label(type)}</option>");
        body.Append($"</select><label><input type='checkbox' id='risk'>仅风险 {report.Summary.WithRisks}</label><output aria-live='polite'></output><button id='prev'>上一项</button><button id='next'>下一项</button></div></nav>");
        if(report.Items.Count==0) body.Append("<h2>在当前视图的比较范围内未发现变化</h2>");
        foreach(var item in report.Items)
        {
            body.Append($"<article id='{item.Id}' data-cat='{item.Category}' data-state='{item.Status}' data-risk='{item.Risks.Length}'>")
                .Append($"<header><span class='{item.Status}'>{Label(item.Status)}</span> <b>{Label(item.Category)}</b> · {E(Location(item.BaseAnchor??item.SuggestionAnchor??item.ResultAnchor))} <small>{item.Id}</small></header>");
            foreach(var risk in item.Risks) body.Append($"<div class='warning'>{E(risk.Message)}</div>");
            foreach(var f in item.Parts)
            {
                body.Append($"<section><div class='property'>{E(f.Property)}");
                if(f.Status!=item.Status) body.Append($" <span class='{f.Status}'>{Label(f.Status)}</span>");
                body.Append("</div><div class='values'>");
                Cell("基准",item.BaseAnchor,f.Base,f.Property);
                Cell("建议",item.SuggestionAnchor,f.Suggestion,f.Property);
                Cell("结果",item.ResultAnchor,f.Result,f.Property);
                body.Append("</div>");
                if(f.Reason!=null) body.Append($"<div class='why'>{E(f.Reason)}</div>");
                body.Append("</section>");
            }
            body.Append("</article>");
        }
        using var reader=new StreamReader(typeof(Review).Assembly.GetManifestResourceStream("DocxDiff.Verify.html")!);
        return reader.ReadToEnd().Replace("@@BODY@@",body.ToString());

        void Cell(string title,string? anchor,Evidence? evidence,string property)
        {
            body.Append($"<div><small title='{E(anchor)}'>{title} · {E(Location(anchor))}</small>");
            if(evidence==null) body.Append("<em>无对应项</em>");
            else
            {
                body.Append($"<strong>{(evidence.Value.Length==0?"∅":E(evidence.Value))}</strong>");
                if(evidence.Source!=null) body.Append($"<small>{E(evidence.Source)}</small>");
                if(evidence.Context is {} context && evidence.ContextStart is int start && evidence.Length is int length)
                {
                    string literal=length>0?E(context.Substring(start,length)):"│";
                    string marked=(property,evidence.Value) switch {
                        ("上下标","下标")=>$"<sub>{literal}</sub>",
                        ("上下标","上标")=>$"<sup>{literal}</sup>",
                        ("斜体","开启")=>$"<i>{literal}</i>",
                        ("加粗","开启")=>$"<b>{literal}</b>",
                        _=>literal
                    };
                    body.Append($"<div class='context'>{E(context[..start])}<mark>{marked}</mark>{E(context[(start+length)..])}</div>");
                }
            }
            body.Append("</div>");
        }
    }
}
