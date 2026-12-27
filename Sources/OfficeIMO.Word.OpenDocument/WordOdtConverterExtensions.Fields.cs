using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>A field that Word stores as separate marks around its result, the first run that shows it, and all such runs.</summary>
    private sealed record WordComplexField(int Run, IReadOnlyList<int> Runs, OdtFieldKind Kind, string? Format, string Text, bool IsLocked);

    private static bool TryMapWordField(WordInlineFieldInfo field, out OdtFieldKind kind, out string? format) {
        kind = default;
        format = null;
        return !field.HasUnsupportedContainer && (!field.HasUnsupportedResultContent || field.HasOnlyTextResult) &&
            TryMapWordField(field.Instruction, field.IsLocked, out kind, out format);
    }

    /// <param name="instruction">The Word field code.</param>
    /// <param name="locked">Whether Word keeps the shown result.</param>
    /// <param name="kind">The matching ODT field.</param>
    /// <param name="format">The ODF number format of a page number, when the field states one.</param>
    private static bool TryMapWordField(string instruction, bool locked, out OdtFieldKind kind, out string? format) {
        kind = default;
        format = null;
        string[] tokens = instruction.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length == 0 || tokens.Length % 2 == 0) return false;
        string name = tokens[0].ToUpperInvariant();
        for (int index = 1; index < tokens.Length; index += 2) {
            if (tokens[index] != "\\*") return false;
            if (string.Equals(tokens[index + 1], "MERGEFORMAT", StringComparison.OrdinalIgnoreCase)) continue;
            if (name != "PAGE") return false;
            format = tokens[index + 1] switch {
                "Arabic" or "arabic" or "ARABIC" => "1",
                "roman" => "i",
                "ROMAN" or "Roman" => "I",
                "alphabetic" => "a",
                "ALPHABETIC" or "Alphabetic" => "A",
                _ => null
            };
            if (format == null) return false;
        }
        switch (name) {
            case "PAGE": kind = OdtFieldKind.PageNumber; return true;
            case "NUMPAGES":
                if (locked) return false;
                kind = OdtFieldKind.PageCount; return true;
            case "DATE": kind = OdtFieldKind.Date; return true;
            case "TIME": kind = OdtFieldKind.Time; return true;
            default: return false;
        }
    }

    private static void AddField(OdtParagraph target, OdtFieldKind kind, string? format, string text, bool locked, WordRunInfo? run, OdtExportContext context) {
        OdtField field = target.AddField(kind, text);
        field.IsFixed = locked;
        if (format != null) field.Element.SetAttributeValue(OdfNamespaces.Style + "num-format", format);
        if (run == null || !OdtStyleWriter.HasFormatting(run)) return;
        XElement element = field.Element;
        element.Remove();
        OdtSpan span = target.AddRun(string.Empty);
        context.Styles.Write(run, span.EnsureStyle());
        target.Element.Elements(OdfNamespaces.Text + "span").Last().Add(element);
    }

    /// <summary>Whether a field result changes its look within the text, while an ODT field has one look.</summary>
    private static bool HasMixedFormatting(IEnumerable<WordRunInfo> runs) => runs.Where(run => run.Source != null && run.Text.Length > 0)
        .Select(run => string.Concat(run.Source!.RunNode().WChild("rPr").Elements().Where(child => child.LocalName is not ("noProof" or "lang")).Select(child => child.OuterXmlText())))
        .Distinct(StringComparer.Ordinal).Skip(1).Any();

    /// <summary>Finds the runs that show the result of a page number, page count, date or time field.</summary>
    private static IReadOnlyDictionary<int, WordComplexField> FindComplexFields(WordParagraphInfo paragraph) {
        var found = new Dictionary<int, WordComplexField>();
        if (!paragraph.Source.Exists || paragraph.Source.Descendants(WordXml.W, "fldChar").Count == 0) return found;
        var results = new Dictionary<OfficeXmlNode, OpenField>();
        var open = new Stack<OpenField>();
        foreach (OfficeXmlNode run in paragraph.Source.Descendants(WordXml.W, "r")) {
            bool other = false;
            OpenField? shown = null;
            foreach (OfficeXmlNode child in run.Elements()) {
                if (child.LocalName == "fldChar") {
                    string? type = child.WAttr("fldCharType");
                    if (type == "begin") {
                        // A field with a nested field is already marked when its first child opens.
                        if (open.Count != 0) open.Peek().HasOtherContent = true;
                        open.Push(new OpenField(child.WAttr("fldLock") is "1" or "true" or "on"));
                    } else if (open.Count > 0 && type == "separate") open.Peek().ShowsResult = true;
                    else if (open.Count > 0 && type == "end") open.Pop();
                } else if (child.LocalName == "instrText") {
                    if (open.Count > 0 && !open.Peek().ShowsResult) open.Peek().Instruction.Append(child.InnerText);
                } else if (open.Count > 0 && open.Peek().ShowsResult && child.LocalName == "t") shown = open.Peek();
                else if (child.LocalName is not ("rPr" or "lastRenderedPageBreak")) {
                    other = true;
                    if (open.Count != 0) open.Peek().HasOtherContent = true;
                }
            }
            if (open.Count > 0 && run.Ancestor(WordXml.W, "fldSimple").Exists) open.Peek().HasOtherContent = true;
            if (shown == null) continue;
            if (other) shown.HasOtherContent = true;
            results[run] = shown;
        }
        // The rest of the result is in another paragraph.
        if (open.Count != 0) open.Peek().HasOtherContent = true;
        for (int index = 0; index < paragraph.Runs.Count; index++) {
            WordRunInfo run = paragraph.Runs[index];
            if (run.Source == null || !results.TryGetValue(run.Source.RunNode(), out OpenField? field)) continue;
            if (run.IsHyperlink) field.HasOtherContent = true;
            field.Runs.Add(index);
        }
        // A field whose result holds more than text stays the text and marks that Word shows, in their order.
        foreach (OpenField field in results.Values.Distinct()) {
            if (field.HasOtherContent || field.Runs.Count == 0 ||
                !TryMapWordField(field.Instruction.ToString(), field.IsLocked, out OdtFieldKind kind, out string? format)) continue;
            var mapped = new WordComplexField(field.Runs[0], field.Runs, kind, format, string.Concat(field.Runs.Select(index => paragraph.Runs[index].Text)), field.IsLocked);
            foreach (int member in field.Runs) found[member] = mapped;
        }
        return found;
    }

    private sealed class OpenField(bool isLocked) {
        internal bool IsLocked { get; } = isLocked;
        internal System.Text.StringBuilder Instruction { get; } = new();
        internal bool ShowsResult { get; set; }
        internal List<int> Runs { get; } = new();
        internal bool HasOtherContent { get; set; }
    }

    private static bool TryMapOdtField(OdtField field, out WordFieldType type) {
        type = default;
        if (!field.IsBasic) return false;
        type = field.Kind switch {
            OdtFieldKind.PageNumber => WordFieldType.Page,
            OdtFieldKind.PageCount => WordFieldType.NumPages,
            OdtFieldKind.Date => WordFieldType.Date,
            OdtFieldKind.Time => WordFieldType.Time,
            _ => default
        };
        return Enum.IsDefined(typeof(OdtFieldKind), field.Kind);
    }

    private static int CountOdtFields(OdtDocument document) =>
        new[] { "content.xml", "styles.xml" }.Sum(part => document.Package.GetXml(part)
            .Descendants().Count(element => OdtField.TryGetKind(element.Name, out _)));
}
