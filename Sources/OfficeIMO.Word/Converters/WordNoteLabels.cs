using OfficeIMO.Core;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;

namespace OfficeIMO.Word;

/// <summary>
/// Numbers footnote and endnote references the way Word labels them: each section's number format
/// and start, falling back to the document's note settings, restarting where a section asks for it.
/// A reference with a custom mark shows its typed mark instead and takes no number. Converters ask
/// for one label per reference, in document order, after starting each section.
/// </summary>
internal sealed class WordNoteLabels {
    private readonly OfficeXmlNode settings;
    private int? nextFootnote;
    private int? nextEndnote;
    private bool hasFootnotes;
    private bool hasEndnotes;
    private string footnoteFormat = "decimal";
    private string endnoteFormat = "lowerRoman";
    private bool footnotePageRestart;
    private bool endnotePageRestart;

    internal WordNoteLabels(WordDocument document) => settings = document.SettingsNode();

    /// <summary>The last label is in a number format Word has that this class writes as decimal.</summary>
    internal bool LastUsedUnsupportedFormat { get; private set; }

    /// <summary>The last label is in a section whose notes restart on each page, which is not applied.</summary>
    internal bool LastUsedPageRestart { get; private set; }

    internal void BeginSection(WordSection section) {
        OfficeXmlNode foot = section.SectionNode.WChild("footnotePr");
        OfficeXmlNode end = section.SectionNode.WChild("endnotePr");
        OfficeXmlNode documentFoot = settings.WChild("footnotePr");
        OfficeXmlNode documentEnd = settings.WChild("endnotePr");
        footnoteFormat = foot.ChildVal("numFmt") ?? documentFoot.ChildVal("numFmt") ?? "decimal";
        endnoteFormat = end.ChildVal("numFmt") ?? documentEnd.ChildVal("numFmt") ?? "lowerRoman";
        string? footRestart = foot.ChildVal("numRestart") ?? documentFoot.ChildVal("numRestart");
        string? endRestart = end.ChildVal("numRestart") ?? documentEnd.ChildVal("numRestart");
        if (!hasFootnotes || footRestart == "eachSect")
            nextFootnote = WordXml.ParseInt32(foot.ChildVal("numStart")) ?? WordXml.ParseInt32(documentFoot.ChildVal("numStart")) ?? 1;
        if (!hasEndnotes || endRestart == "eachSect")
            nextEndnote = WordXml.ParseInt32(end.ChildVal("numStart")) ?? WordXml.ParseInt32(documentEnd.ChildVal("numStart")) ?? 1;
        footnotePageRestart = footRestart == "eachPage";
        endnotePageRestart = endRestart == "eachPage";
    }

    /// <summary>Whether a footnote or endnote reference shows the mark typed after it instead of a number.</summary>
    internal static bool HasCustomMark(OfficeXmlNode reference) =>
        WordXml.ParseBoolean(reference.WAttr("customMarkFollows")) == true;

    /// <summary>
    /// The mark typed after a custom-mark reference: the text that follows it in its run, up to the
    /// next note reference.
    /// </summary>
    internal static string CustomMarkText(OfficeXmlNode reference) {
        var text = new StringBuilder();
        for (OfficeXmlNode sibling = reference.NextSibling; sibling.Exists; sibling = sibling.NextSibling) {
            if (IsNoteReference(sibling)) break;
            if (sibling.IsW("t")) text.Append(sibling.InnerText);
        }
        return text.ToString();
    }

    /// <summary>
    /// The run text elements under <paramref name="container"/> that are the typed marks of custom-mark
    /// references, found in one pass over each run; null when there are none.
    /// </summary>
    internal static HashSet<OfficeXmlNode>? CustomMarkTexts(OfficeXmlNode container) {
        HashSet<OfficeXmlNode>? marks = null;
        if (container.IsW("r")) CollectCustomMarkTexts(container, ref marks);
        foreach (OfficeXmlNode element in container.DescendantElements()) {
            if (element.IsW("r")) CollectCustomMarkTexts(element, ref marks);
        }
        return marks;
    }

    private static void CollectCustomMarkTexts(OfficeXmlNode run, ref HashSet<OfficeXmlNode>? marks) {
        bool inMark = false;
        for (OfficeXmlNode child = run.FirstChild; child.Exists; child = child.NextSibling) {
            if (IsNoteReference(child)) inMark = HasCustomMark(child);
            else if (inMark && child.IsW("t")) (marks ??= new HashSet<OfficeXmlNode>()).Add(child);
        }
    }

    private static bool IsNoteReference(OfficeXmlNode element) =>
        element.IsW("footnoteReference") || element.IsW("endnoteReference");

    /// <summary>
    /// The label of the next numbered reference. Word permits a zero start: decimal shows 0, and the
    /// other formats leave that label blank before continuing at 1.
    /// </summary>
    internal string Next(bool endnote) {
        int number = (endnote ? nextEndnote : nextFootnote) ?? 1;
        if (endnote) { nextEndnote = checked(number + 1); hasEndnotes = true; }
        else { nextFootnote = checked(number + 1); hasFootnotes = true; }
        LastUsedPageRestart = endnote ? endnotePageRestart : footnotePageRestart;
        LastUsedUnsupportedFormat = false;
        string format = endnote ? endnoteFormat : footnoteFormat;
        if (format == "chicago") return number < 1 ? string.Empty : Chicago(number);
        OfficeNumberStyle style;
        if (format == "lowerRoman") style = OfficeNumberStyle.LowerRoman;
        else if (format == "upperRoman") style = OfficeNumberStyle.UpperRoman;
        else if (format == "lowerLetter") style = OfficeNumberStyle.RepeatedLowerLetter;
        else if (format == "upperLetter") style = OfficeNumberStyle.RepeatedUpperLetter;
        else {
            style = OfficeNumberStyle.Decimal;
            LastUsedUnsupportedFormat = format != "decimal";
        }
        return number == 0 ? (style == OfficeNumberStyle.Decimal ? "0" : string.Empty) : OfficeNumberFormatter.Format(number, style);
    }

    // Word's chicago note marks: *, †, ‡, §, then each doubled, tripled and so on.
    private static readonly char[] ChicagoSymbols = { '*', '†', '‡', '§' };
    private const int MaximumChicagoRepeat = 1024;

    private static string Chicago(int number) {
        int repeat = (number - 1) / ChicagoSymbols.Length + 1;
        if (repeat > MaximumChicagoRepeat)
            throw new InvalidDataException("The chicago note label exceeds the supported expansion limit.");
        return new StringBuilder(repeat).Append(ChicagoSymbols[(number - 1) % ChicagoSymbols.Length], repeat).ToString();
    }
}
