using DocRefract.Core;
using DocRefract.Core.Model;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    private readonly List<ReviewItem> items=[];
    private readonly Dictionary<string,DocumentNode> baseline, proposal, result;
    private readonly DiffReport bc,bd;
    private readonly DiffReport? cd;
    private readonly HashSet<string> pending=[];
    private readonly HashSet<DocumentNode> repeated=new(ReferenceEqualityComparer.Instance);
    private readonly HashSet<string> pendingTables=[];
    private readonly bool sameAsBase,sameAsProposal;
    private long budget=25_000_000;

    private Verifier(ComparisonResult suggestions, ComparisonResult outcome, DiffReport? cross)
    {
        bc=suggestions.Report;
        bd=outcome.Report;
        cd=cross;
        baseline=suggestions.Before.Nodes.ToDictionary(n=>n.Anchor);
        proposal=suggestions.After.Nodes.ToDictionary(n=>n.Anchor);
        result=ReferenceEquals(suggestions.After,outcome.After)?proposal:outcome.After.Nodes.ToDictionary(n=>n.Anchor);
        CountEquations(baseline.Values,-1);
        CountEquations(result.Values,1);
        sameAsBase=SameEndpoint(bd,baseline);
        sameAsProposal=cd==null || SameEndpoint(cd,proposal);
        if(cd==null) return;

        // Word may repackage a document. A matching file hash is sufficient
        // only for the same view. Otherwise verify every aligned endpoint.
        bool SameEndpoint(DiffReport report,Dictionary<string,DocumentNode> source)=>
            report.Before.Sha256==report.After.Sha256 && report.Before.View==report.After.View ||
            report.Changes.Count==0 && report.StyleOrigins==null && source.Count==result.Count &&
            source.Values.All(n=>result.TryGetValue(n.Anchor,out var other) &&
                n.Kind==other.Kind && n.Text==other.Text && n.MediaHash==other.MediaHash &&
                report.MatchedNodes.GetValueOrDefault(n.Anchor)==n.Anchor);
        foreach(var doc in new[]{baseline,proposal,result})
        foreach(var group in doc.Values.Where(n=>n.Kind==NodeKind.Paragraph && n.Text.Length>0)
            .GroupBy(n=>(Scope(n.Anchor),n.Text)).Where(g=>g.Count()>1))
            foreach(var node in group) repeated.Add(node);
    }

    public static VerificationReport Run(string[] paths, RevisionView[] views, string version)
    {
        var service=new ComparisonService();
        var docs=paths.Select((path,i)=>service.Inspect(path,views[i],captureAppearance:true)).ToArray();
        Draft Input(int i)=>new(Path.GetFileName(paths[i]),docs[i].SourceHash,views[i],docs[i].RevisionMarkCount);
        DiffReport Compare(int i,int j)=>service.CompareSnapshots(docs[i],docs[j],Input(i).Name,Input(j).Name);
        ComparisonResult Pair(int i,int j)=>new(){ Before=docs[i],After=docs[j],Report=Compare(i,j),PolicyFailed=false };
        var verifier=new Verifier(Pair(0,1),Pair(0,2),Compare(1,2));
        string[] labels=["基准稿","建议稿","结果稿"];
        var warnings=new List<string>();
        for(int i=0;i<3;i++)
        {
            warnings.AddRange(docs[i].Warnings.Select(w=>labels[i]+" · "+w));
            if(docs[i].RevisionMarkCount>0)
                warnings.Add($"{labels[i]}有 {docs[i].RevisionMarkCount} 个修订标记，按{(views[i]==RevisionView.Final?"全部接受":"全部拒绝")}视图复核。");
        }
        PendingChange[] changes=[];
        if(docs[2].RevisionMarkCount>0)
        {
            bool final=views[2]==RevisionView.Final;
            var other=service.Inspect(paths[2],final ? RevisionView.Original : RevisionView.Final,captureAppearance:true);
            if(other.SourceHash!=docs[2].SourceHash) throw new IOException("复核过程中结果稿发生变化，请重新运行。");
            var diff=service.CompareSnapshots(final?other:docs[2],final?docs[2]:other,Input(2).Name,Input(2).Name);
            warnings.AddRange(other.Warnings.Select(w=>"结果稿 · "+w));
            changes=diff.Changes.Select(c=>new PendingChange(c.BeforeAnchor,c.AfterAnchor,c.Category,
                c.Operation,c.BeforeText,c.AfterText)).ToArray();
            foreach(var change in diff.Changes)
            foreach(var part in change.CellChanges??[change])
            {
                var anchor=final?part.AfterAnchor:part.BeforeAnchor;
                if(anchor!=null) verifier.pending.Add(anchor);
                var parts=final?part.AfterParts:part.BeforeParts;
                if(parts!=null) foreach(var n in parts) verifier.pending.Add(n.Anchor);
                if((anchor??part.BeforeAnchor??part.AfterAnchor) is {} a && Table(a) is {} t)
                    verifier.pendingTables.Add(t);
            }
            verifier.unresolvedDeletions=diff.Changes.Any(c=>(final?c.AfterAnchor:c.BeforeAnchor)==null);
        }
        verifier.CompareChanges();
        return new("1.0",version,Input(0),Input(1),Input(2),VerificationSummary.From(verifier.items),
            verifier.items,changes,warnings.Distinct().ToArray());
    }

    private bool unresolvedDeletions;
    private static string Scope(string anchor)=>anchor.Split('/')[0];
    private static string? Table(string anchor)
    {
        int i=anchor.LastIndexOf("/t[",StringComparison.Ordinal);
        return i<0 ? null : anchor[..(anchor.IndexOf(']',i)+1)];
    }
    private static Outcome Decide(string? b,string? c,string? d)=>
        b==c ? Outcome.Extra : d==c ? Outcome.Accepted : d==b ? Outcome.Rejected : Outcome.Rewritten;

    private static Outcome Combine(Finding[] parts)
    {
        if(parts.Any(p=>p.Status==Outcome.Uncertain)) return Outcome.Uncertain;
        if(parts.Any(p=>p.Status==Outcome.Rewritten)) return Outcome.Rewritten;
        return parts.All(p=>p.Status==parts[0].Status) ? parts[0].Status : Outcome.Partial;
    }

    private void Add(Aspect category,string? b,string? c,string? d,IEnumerable<Finding> findings,
        string? reason=null,params Risk[] risks)
    {
        if(d!=null && (pending.Contains(d) || Table(d) is {} t && pendingTables.Contains(t))
            || d==null && unresolvedDeletions)
            reason="结果位置仍有未决修订，请核对两种视图。";
        foreach(var group in findings.GroupBy(f=>f.Status==Outcome.Extra))
        {
            var parts=group.Select(f=>reason==null?f:f with {Status=Outcome.Uncertain,Reason=reason}).ToArray();
            items.Add(new($"item-{items.Count+1:D4}",category,Combine(parts),b,c,d,parts,
                risks.Concat(Risks(category,b,d,parts)).DistinctBy(r=>r.Code).ToArray()));
        }
    }

    private static bool Ordinary(ChangeRecord change)=>change.Operation==ChangeOperation.Replace &&
        change.BeforeBookmark==null && change.AfterBookmark==null;

    private void CompareChanges()
    {
        var left=bc.Changes.Where(Ordinary).ToLookup(c=>c.BeforeAnchor!);
        var right=bd.Changes.Where(Ordinary).ToLookup(c=>c.BeforeAnchor!);
        var processed=new HashSet<string>();
        foreach(var (anchor,b) in baseline)
        {

            if(!bc.MatchedNodes.TryGetValue(anchor,out var ca) || !bd.MatchedNodes.TryGetValue(anchor,out var da)) continue;
            var c=proposal[ca];
            var d=result[da];
            if(!left.Contains(anchor) && !right.Contains(anchor) && b.Appearance.SequenceEqual(c.Appearance) && b.Appearance.SequenceEqual(d.Appearance)) continue;
            string? reason=null;
            if(cd!=null && !sameAsBase && !sameAsProposal)
            {
                if(cd.MatchedNodes.GetValueOrDefault(ca)!=da || Scope(anchor)!=Scope(ca) || Scope(anchor)!=Scope(da))
                    reason="三组段落对应关系不一致。";
                else if(repeated.Contains(b) || repeated.Contains(c) || repeated.Contains(d))
                    reason="同一范围内有重复段落，无法唯一定位。";
                else if(Table(anchor) is {} t && (!bc.Grids.ContainsKey(t) || !bd.Grids.ContainsKey(t) ||
                    !cd.Grids.ContainsKey(Table(ca)??"")))
                    reason="表格行列无法可靠对齐。";
            }
            CompareNode(b,c,d,left[anchor],right[anchor],reason);
            processed.Add(anchor);
        }
        bool Remaining(ChangeRecord c)=>!Ordinary(c) || !processed.Contains(c.BeforeAnchor!);
        if(cd!=null) CompareStructure(bc.Changes.Where(Remaining),bd.Changes.Where(Remaining),cd);
    }
}
