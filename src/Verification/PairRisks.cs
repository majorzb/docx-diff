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
        var found=scan.items.ToLookup(i=>(i.BaseAnchor,i.ResultAnchor));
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
            var items=Ordinary(change)?found[key].Where(i=>Applies(i.Category)).ToArray():[];
            var notes=Ordinary(change) ? items.SelectMany(i=>i.Risks) : scan.StructureRisks(change);
            var risks=notes.DistinctBy(r=>r.Code).ToArray();
            if(risksOnly && risks.Length==0) continue;
            static ReviewRange? Range(Evidence? value,Aspect aspect)=>value is {Start:int start,Length:int length} ?
                new(start,length,aspect==Aspect.Format ? value.Value : null) : null;
            var spans=items.Where(i=>i.Category is Aspect.Text or Aspect.Format)
                .SelectMany(i=>i.Parts.Select(f=>new ReviewSpan(f.Property,Range(f.Base,i.Category),Range(f.Result,i.Category))))
                .Where(p=>p.Before!=null || p.After!=null).ToArray();
            yield return change with { Risks=risks.Length==0?null:risks,ReviewSpans=spans.Length==0?null:spans };
        }
    }
}
