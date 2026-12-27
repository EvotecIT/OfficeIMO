using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>The settings and running totals of one ODT to Word conversion.</summary>
    private sealed class OdtImportContext(OdtDocument document, WordDocument target, OdtStyleReader styles, Dictionary<string, string> wordStyles, OdtWordExportOptions options, CultureInfo textCaseCulture,
        OdfConversionReport report, NoteMappingStats notes) {
        private Dictionary<string, XElement>? _controls;

        internal OdtDocument Document { get; } = document;
        internal WordDocument Target { get; } = target;
        internal OdtStyleReader Styles { get; } = styles;
        /// <summary>The Word style identifier for the name of each ODT paragraph style that was used so far.</summary>
        internal Dictionary<string, string> WordStyles { get; } = wordStyles;
        /// <summary>The width between the page margins, in points.</summary>
        internal double TextWidth { get; set; } = 468D;
        internal OdtPageStyles PageStyles { get; init; } = null!;
        /// <summary>The Word sections so far with the page style each one stands for.</summary>
        internal List<(WordSection Section, OdtPageStyles.Start Start)> PageSections { get; } = new();
        internal OdtOutlineNumbering? Outline { get; set; }
        private readonly Dictionary<string, OfficeXmlNode> _styleProperties = new(StringComparer.Ordinal);

        /// <summary>What a Word paragraph style itself states for its paragraphs.</summary>
        internal OfficeXmlNode PropertiesOfStyle(string? styleId) {
            if (string.IsNullOrEmpty(styleId)) return default;
            if (!_styleProperties.TryGetValue(styleId!, out OfficeXmlNode properties))
                _styleProperties.Add(styleId!, properties = FindStyleNode(Target, styleId!).WChild("pPr"));
            return properties;
        }

        internal void ForgetStyle(string? styleId) => _styleProperties.Remove(styleId ?? string.Empty);

        private HashSet<int>? _mixedHeadingLevels;

        /// <summary>Whether headings of one level use different styles, so that the Word style of the level can look like none of them.</summary>
        internal bool HasSeveralHeadingStyles(int level) {
            _mixedHeadingLevels ??= new HashSet<int>(Document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "h")
                .Select(element => new OdtParagraph(Document, element)).GroupBy(heading => heading.HeadingLevel ?? 1)
                .Where(group => group.Select(heading => Styles.NamedStyleOf(heading)?.Name).Distinct().Skip(1).Any()).Select(group => group.Key));
            return _mixedHeadingLevels.Contains(level);
        }
        internal OdtWordExportOptions Options { get; } = options;
        internal CultureInfo TextCaseCulture { get; } = textCaseCulture;
        internal OdfConversionReport Report { get; } = report;
        internal NoteMappingStats Notes { get; } = notes;
        /// <summary>Whether pages are drawn from the result: ruby text then follows its base in parentheses, and hidden equations are left out.</summary>
        internal bool ForRendering { get; init; }
        internal HashSet<XElement> HandledFieldElements { get; } = new();
        internal int Paragraphs, Headings, Lists, Tables, ApproximatedHeadingLevels;
        internal int Hyperlinks, ExternalHyperlinks, Images, Bookmarks, MappedFields, UnsupportedFields;
        internal int ApproximatedRuns, ApproximatedBookmarkRanges, ApproximatedFontFamilyLists;
        internal int UnsupportedMeasurements, UnsupportedFontFamilies;
        /// <summary>Where the paragraph that is being written belongs, or null inside a text box.</summary>
        internal OdtWordTarget? Story { get; set; }
        internal int TextBoxes;
        internal int Comments, Equations, FormControls, TablesOfContents;
        internal HashSet<XElement> Scripts { get; } = new();
        /// <summary>The stored objects behind the equations. A repeated table cell writes one object several times.</summary>
        internal HashSet<XElement> EquationObjects { get; } = new();
        internal HashSet<XElement> CommentElements { get; } = new();
        /// <summary>Frames whose picture only previews an equation that Word now holds itself.</summary>
        internal int ReplacedImages;

        internal XElement? FindControl(string? id) {
            _controls ??= ReadControls();
            return id != null && _controls.TryGetValue(id, out XElement? control) ? control : null;
        }

        private Dictionary<string, XElement> ReadControls() {
            var controls = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (XElement element in new[] { "content.xml", "styles.xml" }.Where(Document.Package.ContainsEntry)
                .SelectMany(part => Document.Package.GetXml(part).Descendants()).Where(element => element.Name.Namespace == OdfNamespaces.Form)) {
                foreach (string? id in new[] { (string?)element.Attribute(XNamespace.Xml + "id"), (string?)element.Attribute(OdfNamespaces.Form + "id") })
                    if (id != null && !controls.ContainsKey(id)) controls.Add(id, element);
            }
            return controls;
        }
    }

    /// <summary>The part of a Word document that receives the blocks of an ODT story.</summary>
    private sealed class OdtWordTarget {
        private OdtWordTarget(Func<WordParagraph> addParagraph, Func<WordListStyle, WordList> addList, Action<WordParagraph> appendItem,
            Func<int, int, WordTable> addTable, bool allowsNotes) {
            AddParagraph = addParagraph;
            AddList = addList;
            AppendItem = appendItem;
            AddTable = addTable;
            AllowsNotes = allowsNotes;
        }

        internal Func<WordParagraph> AddParagraph { get; }
        internal Func<WordListStyle, WordList> AddList { get; }
        internal Action<WordParagraph> AppendItem { get; }
        internal Func<int, int, WordTable> AddTable { get; }
        /// <summary>Word has no footnotes, endnotes or comments in headers and footers.</summary>
        internal bool AllowsNotes { get; }
        internal bool IsBody { get; private init; }

        /// <summary>The same place for the content of a text box, which has no sections, outline or notes.</summary>
        internal OdtWordTarget ForTextBox() => new(AddParagraph, AddList, AppendItem, AddTable, allowsNotes: false) { IsTextBox = true };
        internal bool IsTextBox { get; private init; }
        internal bool IsCell { get; private init; }

        internal static OdtWordTarget For(WordDocument document) => new(() => document.AddParagraph(), style => document.AddList(style), item => {
            item.ParagraphNode.Remove();
            document.AddParagraph(item);
        }, (rows, columns) => document.AddTable(rows, columns), allowsNotes: true) { IsBody = true };

        internal static OdtWordTarget For(WordHeaderFooter story) => new(() => story.AddParagraph(), style => story.AddList(style), item => {
            OfficeXmlNode paragraph = item.ParagraphNode;
            if (paragraph.NextSibling.IsNone) return;
            paragraph.Remove();
            story.Node().Append(paragraph);
        }, (rows, columns) => story.AddTable(rows, columns), allowsNotes: false);

        internal static OdtWordTarget For(WordTableCell cell, bool allowsNotes) {
            bool empty = true;
            return new(() => {
                WordParagraph paragraph = cell.AddParagraph(removeExistingParagraphs: empty);
                empty = false;
                return paragraph;
            }, style => {
                empty = false;
                return cell.AddList(style);
            }, item => {
                item.Detach();
                cell.AddParagraph(item);
            }, (rows, columns) => {
                empty = false;
                return cell.AddTable(rows, columns);
            }, allowsNotes) { IsCell = true };
        }
    }

    private static void CopyBlocks(XElement story, OdtWordTarget target, OdtImportContext context, double? available = null) {
        var listState = new OdtListConversionState();
        foreach (OdtContentBlock block in context.Document.EnumerateStoryBlocks(story)) {
            bool startsSection = target.IsBody && StartPageStyle(block, context);
            if (block.Table != null) {
                ConvertTable(block.Table, target, context, available ?? context.TextWidth);
                if (target.IsCell) context.Report.Add("nested-tables", OdfConversionMappingStatus.Converted, 1);
                else context.Tables++;
                continue;
            }

            OdtParagraph paragraph = block.Paragraph!;
            WordParagraph converted;
            if (block.IsListItem) {
                converted = listState.AddParagraph(block, ordered => target.AddList(ordered ? WordListStyle.Numbered : WordListStyle.Bulleted),
                    target.AddParagraph, target.AppendItem, context.Report, out bool createdList);
                if (createdList && target.IsCell) context.Report.Add("table-cell-lists", OdfConversionMappingStatus.Converted, 1);
                else if (createdList) context.Lists++;
            } else {
                converted = target.IsBody ? context.Outline?.AddHeading(paragraph, target) ?? target.AddParagraph() : target.AddParagraph();
            }
            if (paragraph.IsHeading) {
                if (paragraph.HeadingLevel > 9) context.ApproximatedHeadingLevels++;
                converted.Style = HeadingStyle(paragraph.HeadingLevel ?? 1);
                if (target.IsBody) context.Headings++;
            }
            ApplyNamedStyle(paragraph, converted, block.IsListItem, context);
            if (target.IsBody && (block.IsListItem || !paragraph.IsHeading)) context.Paragraphs++;
            OdtWordTarget? outer = context.Story;
            if (!target.IsTextBox) context.Story = target;
            CopyParagraph(paragraph, converted, context, target.AllowsNotes);
            context.Story = outer;
            if (paragraph.IsHeading && context.Styles.StyleOf(paragraph) == null) KeepHeadingWeight(converted);
            if (startsSection) converted.PageBreakBefore = false;
        }
    }

    /// <summary>Reports content that Word now holds, but not in the form the ODT stored it.</summary>
    private static void AddImportedContentMappings(OdtImportContext context, IReadOnlyList<OdtHeaderFooter> headerFooters) {
        List<XElement> elements = headerFooters.Where(part => part.IsDisplayed && context.Options.IncludeHeadersAndFooters).Select(part => part.Element)
            .Prepend(context.Document.TextBody).SelectMany(story => story.Descendants())
            .Where(element => element.Name.Namespace == OdfNamespaces.Text || element.Name.Namespace == OdfNamespaces.Draw)
            .Where(element => OdtDocument.IsIndex(element) || OdtDocument.IsBlockDrawing(element))
            .Where(element => !element.Ancestors(OdfNamespaces.Text + "tracked-changes").Any()).ToList();
        int indexes = elements.Count(OdtDocument.IsIndex);
        context.TablesOfContents = elements.Count(element => element.Name == OdfNamespaces.Text + "table-of-content");
        OdfConversionReport report = context.Report;
        if (indexes > 0) report.Add("indexes", OdfConversionMappingStatus.Approximated, indexes,
            "Tables of contents, indexes and bibliographies keep their stored entries as text that Word does not update.");
        if (elements.Count > indexes) report.Add("page-anchored-shapes", OdfConversionMappingStatus.Approximated, elements.Count - indexes,
            "Drawings anchored to a page are placed in the text where the ODT stores them.");
        AddCount(report, "text-boxes", context.TextBoxes);
        AddCount(report, "comments", context.Comments);
        AddCount(report, "equations", context.Equations);
        if (context.FormControls > 0) report.Add("form-controls", OdfConversionMappingStatus.Approximated, context.FormControls,
            "Form controls are written as text that shows their current value or label.");
        if (context.Scripts.Count > 0) report.Add("inline-scripts", OdfConversionMappingStatus.Skipped, context.Scripts.Count,
            "Scripts inside paragraphs are not visible text and were left out.");
    }
}
