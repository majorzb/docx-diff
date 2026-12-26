using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocRefract.Core.Model;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocRefract.Core.Extraction;

internal sealed partial class DocxDocumentExtractor
{
    private sealed partial class ObjectIndex
    {
        // Word 16.0 rejects tracked direct emphasis relative to the paragraph
        // style in effect before rejection. When the inherited toggle flips,
        // a run matching the old style retains the new style's value. A run
        // overriding the old value falls back to that old style instead.
        public void RestoreRunToggles(W.RunProperties props,string oldId,string newId)
        {
            var old=ParagraphLook(oldId,true);
            var current=ParagraphLook(newId,true);
            var saved=Apply(old,props,"直接格式",false);
            Restore<W.Bold>(old.Bold,current.Bold,saved.Bold);
            Restore<W.Italic>(old.Italic,current.Italic,saved.Italic);

            void Restore<T>(CharacterValue a,CharacterValue b,CharacterValue value) where T:W.OnOffType,new()
            {
                if(a.Value==b.Value || a.Value=="未知" || b.Value=="未知") return;
                props.RemoveAllChildren<T>();
                if(value.Value==a.Value) props.AddChild(new T { Val=b.Value=="开启" });
            }
        }
    }

    // Word Compare expands inherited values into the old style snapshot.
    // On rejection Word stores just the overrides. Only simplify known scalar
    // properties, never toggle properties (e.g. bold) or unresolved values.
    private static void SimplifyRestoredFormatting(MainDocumentPart main, HashSet<OpenXmlElement> restored)
    {
        var root = main.StyleDefinitionsPart?.Styles;
        if (root == null) return;
        var revisedStyles = restored.Where(g => g.LocalName == "pPr" && g.Parent is W.Style)
            .Select(g => Attr(g.Parent,"styleId")).ToHashSet();
        var styles = root.Elements<W.Style>().Take(MaxStyles).ToLookup(s => Attr(s,"styleId"));
        var defaults = root.GetFirstChild<W.DocDefaults>();
        static OpenXmlElement? Child(OpenXmlElement? parent,string name) =>
            parent?.Elements().FirstOrDefault(e => e.LocalName == name);

        string Inherited(string id,string group,string prop,string key)
        {
            for (int depth = 0; id != ""; depth++)
            {
                if (depth >= MaxStyleInheritanceDepth || styles[id].FirstOrDefault() is not {} style) return "";
                var value = Attr(Child(Child(style,group),prop),key);
                if (value != "") return value;
                id = Attr(style.BasedOn,"val");
            }
            return Attr(Child(Child(Child(defaults,group+"Default"),group),prop),key);
        }

        void Trim(OpenXmlElement group,string id)
        {
            foreach (var prop in group.Elements().ToArray())
            {
                if (prop.LocalName is not ("sz" or "szCs" or "lang" or "rFonts" or "spacing")) continue;
                foreach (var attr in prop.GetAttributes())
                {
                    if (string.IsNullOrEmpty(attr.Value) || attr.NamespaceUri != prop.NamespaceUri) continue;
                    if (attr.Value == Inherited(id, group.LocalName, prop.LocalName, attr.LocalName))
                        prop.RemoveAttribute(attr.LocalName,attr.NamespaceUri);
                }
                if (!prop.HasAttributes && !prop.HasChildren) prop.Remove();
            }
        }

        foreach (var group in restored)
        {
            if (group.Parent is not W.Style style) continue;
            Trim(group,Attr(style.BasedOn,"val"));
            if (!group.HasChildren) group.Remove();
        }

        // Numbered paragraphs may carry copies of the list level's indentation.
        var numbering = main.NumberingDefinitionsPart?.Numbering;
        if (revisedStyles.Count == 0 || main.Document?.Body is not {} body) return;
        foreach (var props in body.Descendants<W.ParagraphProperties>())
        {
            var id = Attr(props.ParagraphStyleId,"val");
            if (props.NumberingProperties == null && revisedStyles.Contains(id) && props.Ancestors<W.Table>().Any())
                Trim(props,id);
        }
        if (numbering == null) return;
        var instances = numbering.Elements<W.NumberingInstance>().ToLookup(e => Attr(e,"numId"));
        var definitions = numbering.Elements<W.AbstractNum>().ToLookup(e => Attr(e,"abstractNumId"));
        foreach (var props in body.Descendants<W.ParagraphProperties>())
        {
            if (props.NumberingProperties is not {} num) continue;
            var instance = instances[Attr(num.NumberingId,"val")].FirstOrDefault();
            if (instance == null || instance.Descendants<W.Level>().Any()) continue;
            var definition = definitions[Attr(instance.AbstractNumId,"val")].FirstOrDefault();
            var index = Attr(num.NumberingLevelReference,"val");
            var level = definition?.Elements<W.Level>().FirstOrDefault(e => Attr(e,"ilvl") == (index=="" ? "0" : index));
            if (level == null) continue;
            var baseProps = Child(level,"pPr");
            var id = Attr(props.ParagraphStyleId,"val");
            if (!revisedStyles.Contains(id)) continue;
            if (Child(baseProps,"spacing") == null) Trim(props,id);
            if (props.Indentation is {} ind && Child(baseProps,"ind") is {} inherited &&
                CanonicalizeElement(ind) == CanonicalizeElement(inherited) &&
                ind.GetAttributes().All(a => Inherited(id,"pPr","ind",a.LocalName) == "")) ind.Remove();
        }
    }
}
