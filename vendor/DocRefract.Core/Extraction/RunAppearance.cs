using DocumentFormat.OpenXml;
using DocRefract.Core.Model;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocRefract.Core.Extraction;

internal sealed partial class DocxDocumentExtractor
{
    private sealed partial class ObjectIndex
    {
        private string defaultParagraph="";
        private OpenXmlElement? runDefaults;

        // Toggle properties in a style invert the inherited value. The same
        // flags on an individual run set it absolutely, including explicit off.
        private static CharacterLook Apply(CharacterLook look,OpenXmlElement? props,string origin,bool toggle)
        {
            if(props==null) return look;
            foreach(var property in props.Elements())
            {
                if(property.LocalName is not ("i" or "b" or "vertAlign")) continue;
                string value=Attr(property,"val");
                if(property.LocalName=="vertAlign")
                {
                    string label=value switch
                    {
                        "superscript"=>"上标","subscript"=>"下标","baseline"=>"基线",_=>"未知"
                    };
                    look=look with {Vertical=new(label,origin)};
                    continue;
                }
                bool on=value is not ("false" or "off" or "0");
                if(toggle && !on) continue;
                var previous=property.LocalName=="i"?look.Italic:look.Bold;
                string state=toggle ? previous.Value switch { "开启"=>"关闭","关闭"=>"开启",_=>"未知" }
                    : on ? "开启" : "关闭";
                look=property.LocalName=="i" ? look with {Italic=new(state,origin)} : look with {Bold=new(state,origin)};
            }
            return look;
        }

        private CharacterLook Styled(CharacterLook look,string id,string kind,bool requireStable=false)
        {
            if(id=="") return look;
            var chain=new Stack<OpenXmlElement>();
            while(id!="")
            {
                if(chain.Count>=MaxStyleInheritanceDepth || !styles.TryGetValue(id,out var style) ||
                    Attr(style,"type")!=kind) return CharacterLook.Unknown;
                if(requireStable && style.GetFirstChild<W.StyleRunProperties>()?.Elements()
                    .Any(e=>e.LocalName=="rPrChange")==true) return CharacterLook.Unknown;
                chain.Push(style);
                id=Attr(style.GetFirstChild<W.BasedOn>(),"val");
            }
            foreach(var style in chain)
                look=Apply(look,style.GetFirstChild<W.StyleRunProperties>(),"样式 "+Attr(style,"styleId"),true);
            return look;
        }

        private CharacterLook ParagraphLook(string id,bool requireStable=false)
        {
            var defaults=Apply(CharacterLook.Default,runDefaults,"文档默认样式",false);
            return Styled(defaults,id==""?defaultParagraph:id,"paragraph",requireStable);
        }

        public AppearanceRange[] Appearance(W.Paragraph p,string text,ISet<string> warnings)
        {
            if(text.Length==0) return [];
            var paragraph=ParagraphLook(Attr(p.ParagraphProperties?.ParagraphStyleId,"val"));
            var ranges=new List<AppearanceRange>();
            int position=0;
            foreach(var e in EnumerateDescendantsBounded(p))
            {
                if(e is not W.Run && e is not DocumentFormat.OpenXml.Math.Text || HasDeletedRunAncestor(e)) continue;
                string raw=e is W.Run r?ElementText(r):e.InnerText;
                string part=ExtractionUtilities.NormalizeText(raw,true);
                if(part.Length==0) continue;
                while(position<text.Length && text[position]==' ') position++;
                if(!text.AsSpan(position).StartsWith(part,StringComparison.Ordinal))
                {
                    warnings.Add("部分字符格式无法映射到归一化文字，请在 Word 中核对。");
                    return [];
                }
                int start=position;
                position+=part.Length;
                if(e is not W.Run run) continue;
                var props=run.RunProperties;
                var style=Styled(paragraph,Attr(props?.RunStyle,"val"),"character");
                var look=Apply(style,props,"直接格式",false);
                if(look==CharacterLook.Default) continue;
                if(ranges.Count>0 && ranges[^1].Look==look && ranges[^1].End==start)
                    ranges[^1]=ranges[^1] with { End=position };
                else ranges.Add(new(start,position,look));
            }
            return ranges.ToArray();
        }
    }
}
