using DocRefract.Core.Model;
using System.Text.Json;

namespace DocxDiff.Verification;

internal sealed partial class Verifier
{
    private static string? Role(ChangeRecord change)=>(change.BeforeInfo??change.AfterInfo)?.Table;
    private static string Operation(ChangeRecord change)
    {
        string action=change.Operation switch
        {
            ChangeOperation.Insert=>"新增", ChangeOperation.Delete=>"删除", ChangeOperation.Move=>"移动",
            ChangeOperation.Merge=>"合段", ChangeOperation.Split=>"拆段", _=>"调整"
        };
        return action+(Role(change) switch
        {
            "column"=>"整列","row"=>"整行","cell"=>"单元格","table"=>"表格",
            _ when change.BeforeBookmark!=null || change.AfterBookmark!=null=>"书签",
            _ when change.Category==ChangeCategory.Media=>"图片",
            _ when change.Operation is ChangeOperation.Split or ChangeOperation.Merge=>"",
            _=>"段落"
        });
    }

    private static string? BookmarkName(ChangeRecord change)=>(change.BeforeBookmark??change.AfterBookmark)?.Name;
    private static string? Value(ChangeRecord change,bool old)
    {
        if((old?change.BeforeAnchor:change.AfterAnchor)==null) return null;
        var mark=old?change.BeforeBookmark:change.AfterBookmark;
        if(mark!=null) return mark.Name+" · "+mark.Preview+" @"+mark.Offset;
        return (old?change.BeforeMediaHash:change.AfterMediaHash) ??
            (old?change.BeforeText:change.AfterText) ?? "";
    }

    private static string Fingerprint(ChangeRecord change,bool old)
    {
        // Structural groups may contain empty cells, images or formatted runs.
        // A newline-joined text label alone would lose these boundaries.
        if(change.CellChanges!=null) return JsonSerializer.Serialize(change.CellChanges.Select(x=>Fingerprint(x,old)));
        return JsonSerializer.Serialize(new{
            Value=Value(change,old), Style=old?change.BeforeStyle:change.AfterStyle,
            Parts=old?change.BeforeParts:change.AfterParts,
            Bookmark=old?change.BeforeBookmark:change.AfterBookmark,
            Info=old?change.BeforeInfo:change.AfterInfo
        });
    }

    private void CompareStructure(IEnumerable<ChangeRecord> suggestions,IEnumerable<ChangeRecord> results,DiffReport cd)
    {
        var actual=results.ToArray();
        var used=new HashSet<string>();
        var byBase=actual.Where(f=>f.BeforeAnchor!=null).ToLookup(c=>c.BeforeAnchor!);
        var byTarget=actual.Where(f=>f.AfterAnchor!=null).ToLookup(c=>c.AfterAnchor!);
        var byName=actual.Where(f=>BookmarkName(f)!=null).ToLookup(BookmarkName);
        var crossDeleted=cd.Changes.Where(c=>c.Operation==ChangeOperation.Delete).Select(c=>c.BeforeAnchor).ToHashSet();
        var inserted=actual.Where(c=>c.Operation==ChangeOperation.Insert).ToLookup(c=>(Role(c),Value(c,false)));
        var proposedInserts=suggestions.Where(c=>c.Operation==ChangeOperation.Insert).ToLookup(c=>(Role(c),Value(c,false)));
        foreach(var edit in suggestions)
        {
            var old=edit.BeforeAnchor; var next=edit.AfterAnchor;
            var oldPeer=old==null?null:bd.MatchedNodes.GetValueOrDefault(old);
            var nextPeer=next==null?null:cd.MatchedNodes.GetValueOrDefault(next);
            var name=BookmarkName(edit);
            var key=(Role(edit),Value(edit,false));
            IEnumerable<ChangeRecord> candidates;
            if(name!=null) candidates=byName[name];
            else if(old!=null) candidates=byBase[old].Where(c=>BookmarkName(c)==null && Role(c)==Role(edit));
            else if(nextPeer!=null) candidates=byTarget[nextPeer].Where(c=>c.Operation==ChangeOperation.Insert);
            else candidates=inserted[key];
            var matches=candidates.Where(c=>!used.Contains(c.Id) && c.Category==edit.Category).Take(2).ToArray();
            var match=matches.Length==1 ? matches[0] : null;
            string? uncertain=null;
            Outcome status;
            if(matches.Length>1 || !sameAsBase && !sameAsProposal && old==null &&
                (proposedInserts[key].Count()>1 || inserted[key].Count()>1))
                uncertain="存在多个相似的新增项。";
            if(match!=null)
            {
                used.Add(match.Id);
                bool equal=edit.Operation==match.Operation && Fingerprint(edit,false)==Fingerprint(match,false);
                if(edit.Operation==ChangeOperation.Delete) equal=match.Operation==ChangeOperation.Delete;
                if(edit.Operation==ChangeOperation.Move && edit.AfterAnchor!=match.AfterAnchor && nextPeer!=match.AfterAnchor)
                    uncertain="移动目标无法唯一核对。";
                if(edit.Operation!=match.Operation || edit.Operation is ChangeOperation.Split or ChangeOperation.Merge && !equal)
                    uncertain="结构发生交叠或重组，需对照原文。";
                status=equal ? Outcome.Accepted : Outcome.Rewritten;
            }
            else
            {
                status=Outcome.Rejected;
                if(name==null && (old==null ? !crossDeleted.Contains(next) : oldPeer==null))
                    uncertain="缺少可核验的对应位置。";
                if(oldPeer!=null && old!=null && baseline.TryGetValue(old,out var node) &&
                    result.TryGetValue(oldPeer,out var saved) && (node.Text!=saved.Text || node.MediaHash!=saved.MediaHash))
                    uncertain="原范围被另行改写。";
            }
            if(!sameAsBase && !sameAsProposal && old!=null && baseline.TryGetValue(old,out var original) && repeated.Contains(original))
                uncertain="重复段落的结构对应不唯一。";
            string? target=match!=null?match.AfterAnchor:oldPeer;
            string? value=match!=null?Value(match,false):oldPeer==null?null:Value(edit,true);
            if(sameAsProposal || sameAsBase)
            {
                status=sameAsProposal?Outcome.Accepted:Outcome.Rejected;
                uncertain=null;
                target=sameAsProposal?next:old;
                value=Value(edit,!sameAsProposal);
            }
            if(uncertain!=null && match==null && oldPeer!=null) value=result[oldPeer].Text;
            Add(Aspect.Structure,old,next,target,
                [new(Operation(edit),status,Ev(Value(edit,true)),Ev(Value(edit,false)),Ev(value))],uncertain,StructureRisks(match).ToArray());
        }
        foreach(var extra in actual.Where(f=>!used.Contains(f.Id)))
        {
            var old=extra.BeforeAnchor;
            string? peer=old==null?null:bc.MatchedNodes.GetValueOrDefault(old);
            string? reason=old!=null && peer==null && BookmarkName(extra)==null ?
                "建议稿结构已改变，无法分离结果稿的修改。":null;
            Add(Aspect.Structure,old,peer,extra.AfterAnchor,
                [new(Operation(extra),Outcome.Extra,Ev(Value(extra,true)),peer==null?null:Ev(Value(extra,true)),Ev(Value(extra,false)))],reason,StructureRisks(extra).ToArray());
        }
        static Evidence? Ev(string? value)=>value==null?null:new(value);
    }
}
