using DocRefract.Core;
using DocRefract.Core.Model;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    // Review a proposed draft before a result exists. Reuse the same change
    // classification, but attach warnings to the original two-way records.
    public static IEnumerable<ChangeRecord> WithRisks(ComparisonResult pair, bool risksOnly)
    {
        var scan=new Verifier(pair,pair,null);
        scan.CompareChanges();
        var found=scan.items.Where(i=>i.Risks.Length>0)
            .ToLookup(i=>(i.BaseAnchor,i.ResultAnchor));
        var formats=pair.Report.Changes.Where(c=>c.Category==ChangeCategory.Format)
            .Select(c=>(c.BeforeAnchor,c.AfterAnchor)).ToHashSet();
        foreach(var change in pair.Report.Changes)
        {
            var key=(change.BeforeAnchor,change.AfterAnchor);
            bool Applies(Aspect aspect)=>aspect switch
            {
                Aspect.Text or Aspect.Object=>change.Category==ChangeCategory.Content,
                Aspect.Format=>change.Category==ChangeCategory.Format ||
                    change.Category==ChangeCategory.Content && !formats.Contains(key),
                Aspect.Layout=>change.Category==ChangeCategory.Layout,
                Aspect.Media=>change.Category==ChangeCategory.Media,
                _=>false
            };
            var notes=Ordinary(change)
                ? found[key].Where(i=>Applies(i.Category)).SelectMany(i=>i.Risks)
                : scan.StructureRisks(change);
            var risks=notes.DistinctBy(r=>r.Code).ToArray();
            if(risks.Length!=0) yield return change with { Risks=risks };
            else if(!risksOnly) yield return change;
        }
    }
}
