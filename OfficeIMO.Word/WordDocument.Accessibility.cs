using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private const int LongDocumentParagraphCount = 20;

    /// <summary>Inspects the document body against an accessibility policy: alternative text, headings, tables, links, contrast, floating objects, spacing, title and language.</summary>
    public OfficeAccessibilityReport InspectAccessibility(WordAccessibilityOptions? options = null) {
        options ??= new WordAccessibilityOptions();
        bool missingTitle = options.RequireDocumentTitle && string.IsNullOrWhiteSpace(ReadAccessibilityTitle());
        OfficeXmlNode document = GetAccessibilityDocumentRoot();
        OfficeXmlNode body = document.WChild("body");
        OfficeXmlNode styles = GetStyleDefinitionsRoot();
        var findings = new List<OfficeAccessibilityFinding>();
        var context = new AccessibilityContext(document, styles, options);

        if (missingTitle) {
            findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingDocumentTitle,
                "The document does not define a title.", "Document"));
        }
        if (options.RequireLanguage && GetDefaultLanguage(styles) == null) {
            findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingLanguage,
                "The document does not define a default text language.", "Document"));
        }
        if (body.IsNone) return new OfficeAccessibilityReport("Word", options.Profile, findings);

        List<OfficeXmlNode> paragraphs = AccessibilityDescendants(body, WordXml.W, "p").ToList();
        var paragraphIndexes = new Dictionary<OfficeXmlNode, int>(paragraphs.Count);
        for (int index = 0; index < paragraphs.Count; index++) paragraphIndexes[paragraphs[index]] = index;
        context.ParagraphIndexes = paragraphIndexes;

        if (options.CheckHeadings) InspectHeadings(paragraphs, context, findings);
        int tableIndex = 0;
        foreach (OfficeXmlNode table in AccessibilityDescendants(body, WordXml.W, "tbl")) InspectTable(table, ++tableIndex, context, findings);
        for (int index = 0; index < paragraphs.Count; index++) InspectParagraph(paragraphs[index], index, context, findings);
        if (options.CheckBlankParagraphs) InspectBlankParagraphs(body, context, findings);

        return new OfficeAccessibilityReport("Word", options.Profile, findings);
    }

    /// <summary>Applies the selected safe fixes (title, language, table header rows) and returns a fresh inspection with default options.</summary>
    public OfficeAccessibilityReport FixAccessibility(WordAccessibilityFixOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        if (!string.IsNullOrWhiteSpace(options.Title) && string.IsNullOrWhiteSpace(ReadAccessibilityTitle())) {
            WriteAccessibilityTitle(options.Title!.Trim());
        }
        OfficeXmlNode document = GetAccessibilityDocumentRoot();
        OfficeXmlNode styles = GetStyleDefinitionsRoot();
        if (!string.IsNullOrWhiteSpace(options.Language) && GetDefaultLanguage(styles) == null) {
            SetDefaultLanguage(GetStyleDefinitionsRoot(create: true), options.Language!.Trim());
            MarkStyleDefinitionsEdited();
        }
        if (options.MarkTableHeaderRows) {
            foreach (OfficeXmlNode table in AccessibilityDescendants(document.WChild("body"), WordXml.W, "tbl").ToList()) {
                List<OfficeXmlNode> rows = table.WElements("tr").ToList();
                if (rows.Count < 2 || HasHeaderRow(rows) || IsLikelyLayoutTable(table, rows)) continue;
                OfficeXmlNode row = rows[0];
                OfficeXmlNode properties = row.GetOrPrependChild(WordXml.W, "trPr");
                OfficeXmlNode extension = properties.Elements().FirstOrDefault(child => child.LocalName == "extLst");
                properties.InsertBefore(properties.CreateElement(WordXml.W, "tblHeader"), extension);
                _ownedModel?.MarkChanged();
            }
        }

        return InspectAccessibility();
    }

    private static readonly string[] AccessibilityCorePropertiesRelationship = { OfficeOpcPackage.CorePropertiesRelationshipType };

    private string? ReadAccessibilityTitle() {
        if (_ownedModel is not { } model) return Properties.Title;
        return GetAccessibilityCoreProperties(model, create: false).Child(OfficeXmlNamespaces.DublinCore, "title").InnerText;
    }

    private void WriteAccessibilityTitle(string title) {
        if (_ownedModel is not { } model) {
            Properties.Title = title;
            return;
        }
        if (IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
        OfficeXmlNode properties = GetAccessibilityCoreProperties(model, create: true);
        OfficeXmlNode element = properties.Child(OfficeXmlNamespaces.DublinCore, "title");
        if (element.IsNone) {
            OfficeXmlNode terminalExtension = properties.Elements().FirstOrDefault(child => child.LocalName == "extLst");
            element = properties.InsertBefore(properties.CreateElement(OfficeXmlNamespaces.DublinCore, "title"), terminalExtension);
        }
        element.SetInnerText(title);
        model.MarkChanged();
    }

    private static OfficeXmlNode GetAccessibilityCoreProperties(WordPackageModel model, bool create) {
        string? name = WordOwnedSave.RelatedParts(model, sourcePart: null, AccessibilityCorePropertiesRelationship).FirstOrDefault();
        if (name == null && !create) return default;
        OfficeXmlTree tree;
        if (name != null) {
            tree = model.Package.GetXml(name);
        } else {
            const string contentType = "application/vnd.openxmlformats-package.core-properties+xml";
            const string extension = "psmdcp";
            name = "/package/services/metadata/core-properties/" + Guid.NewGuid().ToString("N") + "." + extension;
            model.Package.AddDefaultContentType(extension, contentType);
            // Keep the core-properties part's package spelling and declarations when the title first creates it.
            const string markup = "\uFEFF<?xml version=\"1.0\" encoding=\"utf-8\"?><coreProperties"
                + " xmlns:dc=\"http://purl.org/dc/elements/1.1/\""
                + " xmlns:dcterms=\"http://purl.org/dc/terms/\""
                + " xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\""
                + " xmlns=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"></coreProperties>";
            model.Package.CreateBinaryPart(name, null, System.Text.Encoding.UTF8.GetBytes(markup));
            tree = model.Package.GetXml(name);
            if (model.Package.GetContentType(name) != contentType) model.Package.SetOverride(name, contentType);
            model.Package.AddRelationship(null, OfficeOpcPackage.CorePropertiesRelationshipType, name,
                id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        }
        return new OfficeXmlNode(tree, tree.Root);
    }

    private OfficeXmlNode GetAccessibilityDocumentRoot() {
        WordPartView main = WordPackageView.For(this).Main ?? throw new InvalidOperationException("MainDocumentPart is missing.");
        return main.RootNamed(WordXml.W, "document");
    }

    private static IEnumerable<OfficeXmlNode> AccessibilityDescendants(OfficeXmlNode root, int ns, string name) =>
        WordStoryContent.Descendants(root).Where(node => node.Is(ns, name));

    private sealed class AccessibilityContext {
        internal AccessibilityContext(OfficeXmlNode document, OfficeXmlNode styles, WordAccessibilityOptions options) {
            Options = options;
            Styles = IndexHeadingStyles(styles);
            StyleResolver = new WordStyleResolver(styles);
            string? pageColor = document.WChild("background").WAttr("color");
            PageBackground = TryParseWordColor(pageColor) ?? OfficeColor.White;
        }

        internal WordAccessibilityOptions Options { get; }
        internal Dictionary<string, OfficeXmlNode> Styles { get; }
        internal WordStyleResolver StyleResolver { get; }
        internal OfficeColor PageBackground { get; }
        internal Dictionary<OfficeXmlNode, int> ParagraphIndexes { get; set; } = new();

        /// <summary>Strict promotes structural warnings to errors; heuristics stay warnings.</summary>
        internal OfficeAccessibilitySeverity Structural =>
            Options.Profile == OfficeAccessibilityPolicyProfile.Strict ? OfficeAccessibilitySeverity.Error : OfficeAccessibilitySeverity.Warning;

        internal int IndexOf(OfficeXmlNode element) {
            OfficeXmlNode paragraph = element.Is(WordXml.W, "p") ? element :
                AccessibilityDescendants(element, WordXml.W, "p").FirstOrDefault();
            if (paragraph.IsNone) paragraph = element.Ancestor(WordXml.W, "p");
            return ParagraphIndexes.TryGetValue(paragraph, out int index) ? index : -1;
        }
    }

    private static void InspectHeadings(List<OfficeXmlNode> paragraphs, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        int previousLevel = 0;
        int headingCount = 0;
        int textParagraphCount = 0;
        for (int index = 0; index < paragraphs.Count; index++) {
            OfficeXmlNode paragraph = paragraphs[index];
            if (!string.IsNullOrWhiteSpace(ReadPlainStoryText(paragraph))) textParagraphCount++;
            int level = GetHeadingLevel(paragraph, context.Styles);
            if (level == 0) continue;
            headingCount++;
            if (previousLevel > 0 && level > previousLevel + 1) {
                findings.Add(new OfficeAccessibilityFinding(context.Structural, OfficeDiagnosticCodes.AccessibilityHeadingLevelSkipped,
                    "Heading level " + level.ToString(CultureInfo.InvariantCulture) + " follows level " + previousLevel.ToString(CultureInfo.InvariantCulture) + "; heading levels should not be skipped.",
                    ParagraphLocation(index), index));
            }
            previousLevel = level;
        }

        if (headingCount == 0 && textParagraphCount >= LongDocumentParagraphCount) {
            findings.Add(new OfficeAccessibilityFinding(context.Structural, OfficeDiagnosticCodes.AccessibilityMissingHeadings,
                "The document has " + textParagraphCount.ToString(CultureInfo.InvariantCulture) + " paragraphs of text but no headings to navigate by.", "Document"));
        }
    }

    private static void InspectTable(OfficeXmlNode table, int tableNumber, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        List<OfficeXmlNode> rows = table.WElements("tr").ToList();
        if (rows.Count == 0) return;
        int paragraphIndex = context.IndexOf(table);
        string location = "Table " + tableNumber.ToString(CultureInfo.InvariantCulture);
        if (IsLikelyLayoutTable(table, rows)) {
            findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Warning, OfficeDiagnosticCodes.AccessibilityLayoutTable,
                "The table looks like it is used for layout; screen readers announce it as a data table.", location,
                paragraphIndex < 0 ? null : paragraphIndex, isHeuristic: true));
            return;
        }
        if (context.Options.RequireTableHeaders && rows.Count > 1 && !HasHeaderRow(rows)) {
            findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingTableHeader,
                "The table does not mark its first row as a header row.", location, paragraphIndex < 0 ? null : paragraphIndex));
        }
    }

    private static void InspectParagraph(OfficeXmlNode paragraph, int index, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        WordAccessibilityOptions options = context.Options;
        foreach (OfficeXmlNode child in WordStoryContent.Descendants(paragraph)) {
            if (child.NamespaceId != WordXml.W || child.LocalName is not ("drawing" or "pict") ||
                child.Ancestor(WordXml.W, "p") != paragraph) continue;
            if (child.LocalName == "drawing") InspectDrawing(child, index, context, findings);
            else InspectVmlPicture(child, index, context, findings);
        }

        if (options.CheckMeaningfulLinks) {
            foreach (OfficeXmlNode hyperlink in paragraph.WElements("hyperlink")) {
                string label = ReadPlainStoryText(hyperlink);
                bool hasImage = AccessibilityDescendants(hyperlink, WordXml.W, "drawing").Any();
                if (string.IsNullOrWhiteSpace(label) && !hasImage) {
                    findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityLinkTextMissing,
                        "The hyperlink has no visible text.", ParagraphLocation(index), index));
                } else if (!hasImage && !OfficeAccessibilityText.IsMeaningfulLinkLabel(label)) {
                    findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel,
                        "Hyperlink text '" + label.Trim() + "' does not describe its destination without surrounding context.", ParagraphLocation(index), index));
                }
            }
        }

        if (options.CheckContrast) InspectParagraphContrast(paragraph, index, context, findings);
    }

    private static void InspectDrawing(OfficeXmlNode drawing, int index, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
        OfficeXmlNode properties = anchor.Child(WordXml.Wp, "docPr");
        if (properties.IsNone) properties = drawing.Child(WordXml.Wp, "inline").Child(WordXml.Wp, "docPr");
        if (properties.IsNone || IsDecorative(properties)) return;
        string? name = properties.Attribute("name");
        uint? objectId = properties.UInt32Attribute("id");
        string kind = DescribeGraphic(AccessibilityDescendants(drawing, WordXml.A, "graphicData").FirstOrDefault().Attribute("uri"));
        bool textShape = kind == "shape" && AccessibilityDescendants(drawing, WordXml.W, "txbxContent")
            .Any(content => !string.IsNullOrWhiteSpace(content.InnerText));

        if (context.Options.RequireAlternativeText && !textShape &&
            string.IsNullOrWhiteSpace(properties.Attribute("descr")) && string.IsNullOrWhiteSpace(properties.Attribute("title"))) {
            findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText,
                "The " + kind + " is neither decorative nor described with alternative text.", ParagraphLocation(index), index, objectId, name));
        }
        if (context.Options.CheckFloatingObjects && anchor.Exists) {
            findings.Add(new OfficeAccessibilityFinding(context.Structural, OfficeDiagnosticCodes.AccessibilityFloatingObject,
                "The " + kind + " floats over the text instead of sitting inline, so its reading order is unclear.", ParagraphLocation(index), index, objectId, name));
        }
    }

    private static void InspectVmlPicture(OfficeXmlNode picture, int index, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        foreach (OfficeXmlNode shape in picture.Elements().Where(element => element.LocalName == "shape")) {
            if (!WordStoryContent.Descendants(shape).Any(element => element.LocalName == "imagedata")) continue;
            string? alt = shape.Attributes().FirstOrDefault(attribute => attribute.LocalName == "alt").Value;
            if (context.Options.RequireAlternativeText && string.IsNullOrWhiteSpace(alt)) {
                findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText,
                    "The image is neither decorative nor described with alternative text.", ParagraphLocation(index), index));
            }
        }
    }

    private static void InspectParagraphContrast(OfficeXmlNode paragraph, int index, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        foreach (OfficeXmlNode run in AccessibilityDescendants(paragraph, WordXml.W, "r")) {
            if (run.Ancestor(WordXml.W, "p") != paragraph) continue;
            string text = string.Concat(run.WElements("t").Select(item => item.InnerText));
            if (string.IsNullOrWhiteSpace(text)) continue;
            EffectiveWordRunStyle style = context.StyleResolver.Resolve(run);
            if (style.Hidden) continue;
            OfficeColor? foreground = TryParseWordColor(style.Foreground);
            if (!foreground.HasValue) continue;
            OfficeColor background = TryParseHighlight(run.WChild("rPr").WChild("highlight").WVal())
                ?? TryParseWordColor(style.Background) ?? context.PageBackground;
            double size = style.FontSizePoints ?? 10D;
            bool large = size >= 18D || style.Bold && size >= 14D;
            double required = large ? context.Options.MinimumLargeTextContrastRatio : context.Options.MinimumTextContrastRatio;
            double measured = OfficeColorContrast.ContrastRatio(foreground.Value, background);
            if (measured + 0.000001D >= required) continue;
            findings.Add(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityLowContrast,
                "Text contrast is " + measured.ToString("0.##", CultureInfo.InvariantCulture) + ":1; the policy requires at least " +
                required.ToString("0.##", CultureInfo.InvariantCulture) + ":1.", ParagraphLocation(index), index,
                measuredValue: measured, requiredValue: required));
            return;
        }
    }

    private static void InspectBlankParagraphs(OfficeXmlNode body, AccessibilityContext context, List<OfficeAccessibilityFinding> findings) {
        OfficeXmlNode first = default;
        int count = 0;
        foreach (OfficeXmlNode element in body.Elements().Append(default(OfficeXmlNode))) {
            if (element.Is(WordXml.W, "p") && IsBlankParagraph(element)) {
                if (count++ == 0) first = element;
                continue;
            }
            if (count >= 2) {
                int index = context.IndexOf(first);
                findings.Add(new OfficeAccessibilityFinding(context.Structural, OfficeDiagnosticCodes.AccessibilityBlankParagraphSpacing,
                    count.ToString(CultureInfo.InvariantCulture) + " consecutive empty paragraphs are used for spacing; use paragraph spacing or a page break instead.",
                    ParagraphLocation(index), index));
            }
            count = 0;
            first = default;
        }
    }

    private static bool IsBlankParagraph(OfficeXmlNode paragraph) {
        if (paragraph.WChild("pPr").WChild("sectPr").Exists) return false;
        foreach (OfficeXmlNode element in WordStoryContent.Descendants(paragraph)) {
            if (element.NamespaceId == WordXml.W) {
                if (element.LocalName == "t" && element.InnerText.Length > 0) return false;
                if (element.LocalName is "drawing" or "pict" or "object" or "br" or "fldChar" or "fldSimple" or "tab" or "sym") return false;
            }
            if (element.LocalName is "oMath" or "oMathPara") return false;
        }
        return true;
    }

    private static bool HasHeaderRow(List<OfficeXmlNode> rows) {
        OfficeXmlNode header = rows[0].WChild("trPr").WChild("tblHeader");
        return header.Exists && WordXml.ParseOnOff(header.WVal()) != false;
    }

    /// <summary>A table with one row or one column, or a borderless table holding images or nested tables, is probably used for layout.</summary>
    private static bool IsLikelyLayoutTable(OfficeXmlNode table, List<OfficeXmlNode> rows) {
        int columns = rows.Max(row => row.WElements("tc").Count());
        if (rows.Count == 1 && columns > 1) return true;
        if (AccessibilityDescendants(table, WordXml.W, "tbl").Any()) return true;
        bool borderless = IsBorderless(table.WChild("tblPr"));
        bool holdsGraphics = AccessibilityDescendants(table, WordXml.W, "drawing").Any();
        return borderless && holdsGraphics;
    }

    private static bool IsBorderless(OfficeXmlNode properties) {
        if (properties.WChild("tblStyle").WVal() != null) return false;
        return properties.WChild("tblBorders").Elements()
            .Where(border => border.NamespaceId == WordXml.W && border.LocalName is
                "top" or "bottom" or "left" or "right" or "start" or "end" or "insideH" or "insideV")
            .All(border => border.WVal() is null or "none" or "nil");
    }

    internal static Dictionary<string, OfficeXmlNode> IndexHeadingStyles(OfficeXmlNode root) {
        var styles = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
        foreach (OfficeXmlNode style in root.WElements("style")) {
            string? id = style.WAttr("styleId");
            if (id != null && !styles.ContainsKey(id)) styles.Add(id, style);
        }
        return styles;
    }

    internal static int GetHeadingLevel(OfficeXmlNode paragraph, Dictionary<string, OfficeXmlNode> styles) {
        OfficeXmlNode properties = paragraph.WChild("pPr");
        int? outline = properties.WChild("outlineLvl").WInt32("val");
        string? styleId = properties.WChild("pStyle").WVal();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (outline == null && styleId != null && visited.Add(styleId) && styles.TryGetValue(styleId, out OfficeXmlNode style)) {
            outline = style.WChild("pPr").WChild("outlineLvl").WInt32("val");
            if (outline == null) {
                string name = style.WChild("name").WVal() ?? styleId;
                if (name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) &&
                    int.TryParse(name.Substring(8), NumberStyles.Integer, CultureInfo.InvariantCulture, out int level) && level is >= 1 and <= 9) {
                    return level;
                }
            }
            styleId = style.WChild("basedOn").WVal();
        }
        return outline is >= 0 and <= 8 ? outline.Value + 1 : 0;
    }

    private static string? GetDefaultLanguage(OfficeXmlNode styles) {
        string? language = styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr").WChild("lang").WVal();
        if (!string.IsNullOrWhiteSpace(language)) return language;
        OfficeXmlNode normal = styles.WElements("style").FirstOrDefault(style =>
            WordXml.ParseOnOff(style.WAttr("default")) == true && style.WAttr("type") == "paragraph");
        language = normal.WChild("rPr").WChild("lang").WVal();
        return string.IsNullOrWhiteSpace(language) ? null : language;
    }

    private static void SetDefaultLanguage(OfficeXmlNode styles, string language) {
        OfficeXmlNode defaults = styles.GetOrPrependChild(WordXml.W, "docDefaults");
        OfficeXmlNode runDefaults = defaults.GetOrPrependChild(WordXml.W, "rPrDefault");
        OfficeXmlNode properties = runDefaults.WChild("rPr");
        if (properties.IsNone) {
            OfficeXmlNode extension = runDefaults.Elements().FirstOrDefault(child => child.LocalName == "extLst");
            properties = runDefaults.InsertBefore(runDefaults.CreateElement(WordXml.W, "rPr"), extension);
        }
        properties.GetOrAddChild(WordXml.W, "lang", WRPrView.Order).SetAttribute(WordXml.W, "val", language);
    }

    private static bool IsDecorative(OfficeXmlNode properties) {
        const string decorativeNamespace = "http://schemas.microsoft.com/office/drawing/2017/decorative";
        foreach (OfficeXmlNode extension in properties.Child(WordXml.A, "extLst").Elements(WordXml.A, "ext")) {
            string? value = extension.Elements(decorativeNamespace, "decorative").FirstOrDefault().Attribute("val");
            if (value == "1" || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    private static string DescribeGraphic(string? uri) {
        if (uri == null) return "object";
        if (uri.EndsWith("/picture", StringComparison.Ordinal)) return "image";
        if (uri.IndexOf("chart", StringComparison.OrdinalIgnoreCase) >= 0) return "chart";
        if (uri.EndsWith("/diagram", StringComparison.Ordinal)) return "SmartArt graphic";
        if (uri.EndsWith("wordprocessingShape", StringComparison.Ordinal)) return "shape";
        if (uri.EndsWith("wordprocessingGroup", StringComparison.Ordinal) || uri.EndsWith("wordprocessingCanvas", StringComparison.Ordinal)) return "group";
        return "object";
    }


    private static string ParagraphLocation(int index) => index < 0 ? "Document" : "Paragraph " + (index + 1).ToString(CultureInfo.InvariantCulture);

    private static OfficeColor? TryParseWordColor(string? value) {
        if (string.IsNullOrWhiteSpace(value) || string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase)) return null;
        return OfficeColor.TryParseHex("#" + value, out OfficeColor color) ? color : null;
    }

    // ST_HighlightColor names Word's fixed palette; several names (green, darkBlue, darkMagenta...) differ from CSS.
    private static OfficeColor? TryParseHighlight(string? value) => value switch {
        "black" => OfficeColor.FromRgb(0, 0, 0),
        "blue" => OfficeColor.FromRgb(0, 0, 255),
        "cyan" => OfficeColor.FromRgb(0, 255, 255),
        "green" => OfficeColor.FromRgb(0, 255, 0),
        "magenta" => OfficeColor.FromRgb(255, 0, 255),
        "red" => OfficeColor.FromRgb(255, 0, 0),
        "yellow" => OfficeColor.FromRgb(255, 255, 0),
        "white" => OfficeColor.FromRgb(255, 255, 255),
        "darkBlue" => OfficeColor.FromRgb(0, 0, 128),
        "darkCyan" => OfficeColor.FromRgb(0, 128, 128),
        "darkGreen" => OfficeColor.FromRgb(0, 128, 0),
        "darkMagenta" => OfficeColor.FromRgb(128, 0, 128),
        "darkRed" => OfficeColor.FromRgb(128, 0, 0),
        "darkYellow" => OfficeColor.FromRgb(128, 128, 0),
        "darkGray" => OfficeColor.FromRgb(128, 128, 128),
        "lightGray" => OfficeColor.FromRgb(192, 192, 192),
        _ => null
    };
}
