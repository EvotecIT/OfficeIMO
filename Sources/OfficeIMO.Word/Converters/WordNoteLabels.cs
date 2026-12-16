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
    // A continuous section can change the label format while sharing the preceding
    // counter. A section restart instead gives that section a new counter.
    private sealed class Counter {
        internal long? Next;
    }
    private Counter footnotes = new();
    private Counter endnotes = new();
    private int footnoteStart = 1;
    private int endnoteStart = 1;

    // Keep the previous section's format and counters available to its footer and nested notes.
    internal WordNoteLabels ForSection(WordSection section) {
        var next = (WordNoteLabels)MemberwiseClone();
        next.BeginSection(section);
        return next;
    }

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
        if (footRestart == "eachSect") footnotes = new Counter();
        if (endRestart == "eachSect") endnotes = new Counter();
        footnoteStart = WordXml.ParseInt32(foot.ChildVal("numStart")) ?? WordXml.ParseInt32(documentFoot.ChildVal("numStart")) ?? 1;
        endnoteStart = WordXml.ParseInt32(end.ChildVal("numStart")) ?? WordXml.ParseInt32(documentEnd.ChildVal("numStart")) ?? 1;
        footnotePageRestart = footRestart == "eachPage";
        endnotePageRestart = endRestart == "eachPage";
    }

    internal bool UsesChicago(bool endnote) => (endnote ? endnoteFormat : footnoteFormat) == "chicago";

    /// <summary>Whether a footnote or endnote reference shows the mark typed after it instead of a number.</summary>
    internal static bool HasCustomMark(OfficeXmlNode reference) =>
        WordXml.ParseBoolean(reference.WAttr("customMarkFollows")) == true;

    /// <summary>Reads the visible text following a custom reference up to the next reference in its run.</summary>
    internal static string CustomMarkText(OfficeXmlNode reference, Func<OfficeXmlNode, bool>? visible) {
        var text = new StringBuilder();
        for (OfficeXmlNode sibling = reference.NextSibling; sibling.Exists; sibling = sibling.NextSibling) {
            if (IsNoteReference(sibling)) break;
            if (sibling.IsW("t") && (visible == null || visible(sibling))) text.Append(sibling.InnerText);
        }
        return text.ToString();
    }

    /// <summary>Finds the visible text that will be written inside exported note links.</summary>
    internal static HashSet<OfficeXmlNode>? CustomMarkTexts(OfficeXmlNode container, bool footnotes, bool endnotes,
        Func<OfficeXmlNode, bool> visible) {
        if (!footnotes && !endnotes) return null;
        HashSet<OfficeXmlNode>? marks = null;
        if (container.IsW("r")) Collect(container);
        foreach (OfficeXmlNode element in container.DescendantElements()) {
            if (element.IsW("r")) Collect(element);
        }
        return marks;

        void Collect(OfficeXmlNode run) {
            bool inMark = false;
            for (OfficeXmlNode child = run.FirstChild; child.Exists; child = child.NextSibling) {
                if (IsNoteReference(child))
                    inMark = (child.IsW("footnoteReference") ? footnotes : endnotes) && HasCustomMark(child) && visible(child);
                else if (inMark && child.IsW("t") && visible(child))
                    (marks ??= new HashSet<OfficeXmlNode>()).Add(child);
            }
        }
    }

    private static bool IsNoteReference(OfficeXmlNode element) =>
        element.IsW("footnoteReference") || element.IsW("endnoteReference");

    /// <summary>
    /// The label of the next numbered reference. Word permits a zero start: decimal shows 0, and the
    /// other formats leave that label blank before continuing at 1.
    /// </summary>
    internal string Next(bool endnote, int maxChicagoLength = MaximumChicagoRepeat) {
        Counter counter = endnote ? endnotes : footnotes;
        long ordinal = counter.Next ?? (endnote ? endnoteStart : footnoteStart);
        counter.Next = ordinal + 1;
        LastUsedPageRestart = endnote ? endnotePageRestart : footnotePageRestart;
        LastUsedUnsupportedFormat = false;
        string format = endnote ? endnoteFormat : footnoteFormat;
        if (ordinal < 0 || ordinal > int.MaxValue) return DecimalFallback(ordinal);
        int number = (int)ordinal;
        if (format == "chicago") {
            if (number == 0) return string.Empty;
            int repeats = (number - 1) / ChicagoSymbols.Length + 1;
            // The PDF budget is an average per note. Below the width of a possible decimal
            // fallback, even short expansions can consume space needed by later ordinals.
            // In that case keep a symbol only when it costs no more than its own decimal label.
            const int maximumDecimalWidth = 11; // Int32 start (including sign), followed by up to Int32.MaxValue notes.
            if (repeats > MaximumChicagoRepeat ||
                ((maxChicagoLength < maximumDecimalWidth || repeats > maxChicagoLength) &&
                    repeats > number.ToString(System.Globalization.CultureInfo.InvariantCulture).Length))
                return DecimalFallback(number);
            return Chicago(number);
        }
        OfficeNumberStyle style;
        if (format == "lowerRoman") style = OfficeNumberStyle.LowerRoman;
        else if (format == "upperRoman") style = OfficeNumberStyle.UpperRoman;
        else if (format == "lowerLetter") style = OfficeNumberStyle.RepeatedLowerLetter;
        else if (format == "upperLetter") style = OfficeNumberStyle.RepeatedUpperLetter;
        else {
            style = OfficeNumberStyle.Decimal;
            LastUsedUnsupportedFormat = format != "decimal";
        }
        if (number == 0) return style == OfficeNumberStyle.Decimal ? "0" : string.Empty;
        try {
            return OfficeNumberFormatter.Format(number, style);
        } catch (InvalidDataException) {
            // The expanded Roman or repeated-letter label would exceed the formatter's limit.
            return DecimalFallback(number);
        }
    }

    private string DecimalFallback(long number) {
        LastUsedUnsupportedFormat = true;
        return number.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    // Word's chicago note marks: *, †, ‡, §, then each doubled, tripled and so on.
    private static readonly char[] ChicagoSymbols = { '*', '†', '‡', '§' };
    private const int MaximumChicagoRepeat = 1024;

    private static string Chicago(int number) {
        int repeat = (number - 1) / ChicagoSymbols.Length + 1;
        return new string(ChicagoSymbols[(number - 1) % ChicagoSymbols.Length], repeat);
    }
}
