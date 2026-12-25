using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>
    /// A copy without the text Word hides (<c>w:vanish</c>, directly or from a style), for an export that shows only what
    /// Word prints, or null when nothing is hidden.
    /// </summary>
    internal WordDocument? CreateSnapshotWithoutHiddenText() {
        if (FindHiddenRuns(this).Count == 0) return null;

        WordDocument copy = CreateWritableSnapshot();
        copy.FilePath = FilePath;
        List<OfficeXmlNode> hidden = FindHiddenRuns(copy);
        List<OfficeXmlNode> paragraphs = hidden.Select(run => run.Ancestor(WordXml.W, "p")).Distinct().ToList();
        List<OfficeXmlNode> equations = hidden.Where(run => run.Is(WordXml.M, "r")).Select(run => run.Ancestor(WordXml.M, "oMath")).Distinct().ToList();
        WordOwnedEdits.PrepareBodyEdit(copy.Model);
        RemoveHiddenNotes(copy, hidden);
        foreach (OfficeXmlNode run in hidden) run.Remove();
        foreach (OfficeXmlNode equation in equations) {
            if (equation.Exists && !equation.Descendants(WordXml.M, "t").Any()) equation.Remove();
        }
        paragraphs.RemoveAll(paragraph => !HidesParagraphMark(copy, paragraph) || HasContent(paragraph));
        List<OfficeXmlNode> rows = paragraphs.Select(paragraph => paragraph.Ancestor(WordXml.W, "tr")).Where(row => row.Exists).Distinct().ToList();
        foreach (OfficeXmlNode paragraph in paragraphs) {
            // A cell always ends in a paragraph.
            if (!paragraph.Parent.IsW("tc") || paragraph.Parent.Children(WordXml.W, "p").ToList().Count > 1) paragraph.Remove();
        }
        foreach (OfficeXmlNode row in rows) RemoveHiddenRow(row);
        copy.Model.MarkChanged();
        return copy;
    }

    private static List<OfficeXmlNode> FindHiddenRuns(WordDocument document) {
        OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(document);
        bool stylesHide = styles.Exists && styles.DescendantElements().Any(element => element.IsW("vanish"));
        var hidden = new List<OfficeXmlNode>();
        foreach ((_, OfficeXmlNode root) in OwnedHiddenDataStories(document.Model, includeComments: false)) {
            foreach (OfficeXmlNode run in root.DescendantElements()) {
                if (!run.Is(WordXml.W, "r") && !run.Is(WordXml.M, "r")) continue;
                OfficeXmlNode properties = run.WChild("rPr");
                if (!Hides(styles, stylesHide, properties, stylesHide ? run.Ancestor(WordXml.W, "p") : default)) continue;
                // Field marks and comment anchors have no text of their own, and their other half may be visible.
                if (run.Children().ToList().Any(child => child.IsW("fldChar") || child.IsW("instrText") || child.IsW("commentReference"))) continue;
                hidden.Add(run);
            }
        }
        return hidden;
    }

    private static bool Hides(OfficeXmlNode styles, bool stylesHide, OfficeXmlNode properties, OfficeXmlNode paragraph) {
        OfficeXmlNode direct = properties.WChild("vanish");
        if (direct.Exists) return direct.IsOn();
        if (!stylesHide) return false;
        // Hiding is a toggle: the character and paragraph styles combine, as in Word.
        bool character = FromStyle(properties.WChild("rStyle").WVal(), "character");
        bool block = FromStyle(paragraph.WChild("pPr").WChild("pStyle").WVal(), "paragraph");
        return character != block || styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr").WChild("vanish").OnOff() == true;

        bool FromStyle(string? styleId, string type) {
            foreach (OfficeXmlNode style in WordRunFormatting.GetStyleChain(styles, styleId, type)) {
                OfficeXmlNode vanish = style.WChild("rPr").WChild("vanish");
                if (vanish.Exists) return vanish.IsOn();
            }
            return false;
        }
    }

    private static bool HidesParagraphMark(WordDocument document, OfficeXmlNode paragraph) {
        OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(document);
        return Hides(styles, stylesHide: true, paragraph.WChild("pPr").WChild("rPr"), paragraph);
    }

    // A section break kept in the paragraph's properties counts, because the sections after it depend on it.
    private static bool HasContent(OfficeXmlNode paragraph) =>
        paragraph.DescendantElements().Any(element => element.IsW("r") || element.Is(WordXml.M, "oMath") || element.IsW("sectPr"));

    private static void RemoveHiddenRow(OfficeXmlNode row) {
        if (row.WChild("trPr").WChild("hidden").OnOff() != true || row.Descendants(WordXml.W, "p").Any(HasContent)) return;
        OfficeXmlNode table = row.Ancestor(WordXml.W, "tbl");
        row.Remove();
        if (table.Descendants(WordXml.W, "tr").Count == 0) table.Remove();
    }

    // Word leaves out a note whose reference it hides.
    private static void RemoveHiddenNotes(WordDocument document, List<OfficeXmlNode> hidden) {
        foreach (string kind in new[] { "footnote", "endnote" }) {
            var ids = new HashSet<string>(hidden.SelectMany(run => run.Children(WordXml.W, kind + "Reference").ToList())
                .Select(reference => reference.WAttr("id") ?? string.Empty), StringComparer.Ordinal);
            if (ids.Count == 0) continue;
            foreach ((_, OfficeXmlNode root) in OwnedHiddenDataStories(document.Model, includeComments: false)) {
                if (!root.IsW(kind + "s")) continue;
                foreach (OfficeXmlNode note in root.Children(WordXml.W, kind).ToList()) {
                    if (ids.Contains(note.WAttr("id") ?? string.Empty)) note.Remove();
                }
            }
        }
    }
}
