using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Xml.Linq;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private sealed class NoteMappingStats {
        internal sealed class ImageCopyBudget {
            internal long Limit = 64L * 1024 * 1024;
            internal long Used;
            internal bool Exhausted;

            internal bool TryReserve(int byteCount) {
                if (Exhausted) return false;
                if (byteCount > Limit - Used) {
                    Exhausted = true;
                    return false;
                }
                Used += byteCount;
                Exhausted = Used >= Limit;
                return true;
            }

            internal void Refund(int byteCount) {
                Used -= byteCount;
                Exhausted = Used >= Limit;
            }
        }

        internal NoteMappingStats(WordDocument? source = null) {
            WordSource = source;
            WordPartView? main = source == null ? null : WordPackageView.For(source).Main;
            if (main == null) return;
            OfficeXmlNode styles = main.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default;
            foreach (OfficeXmlNode style in NoteChildren(styles, "style")) {
                string? id = style.WAttr("styleId");
                if (!string.IsNullOrEmpty(id) && !WordStylesById.ContainsKey(id!)) WordStylesById.Add(id!, style);
                if (DefaultWordParagraphStyleId == null && style.WAttr("type") == "paragraph" &&
                    style.WAttr("default") is "1" or "true" or "on") DefaultWordParagraphStyleId = id;
            }

            OfficeXmlNode body = NoteChild(main.Root, "body");
            var firstFootnotes = new HashSet<long>();
            var firstEndnotes = new HashSet<long>();
            foreach (OfficeXmlNode run in NoteDescendants(body, "r")) {
                // The inspection snapshot exposes only the first reference of each kind in a run.
                (int extraFootnotes, int omittedFootnotes) = IndexAnchors(FootnoteAnchors, firstFootnotes, run, "footnoteReference");
                (int extraEndnotes, int omittedEndnotes) = IndexAnchors(EndnoteAnchors, firstEndnotes, run, "endnoteReference");
                UnsupportedFootnotes += omittedFootnotes;
                UnsupportedEndnotes += omittedEndnotes;
                SeenWordFootnotes += extraFootnotes;
                SeenWordEndnotes += extraEndnotes;
            }
            Footnotes = main.FirstPart(WordPackageView.FootnotesRelationshipType)?.Root ?? default;
            Endnotes = main.FirstPart(WordPackageView.EndnotesRelationshipType)?.Root ?? default;
            Settings = main.FirstPart(WordPackageView.SettingsRelationshipType)?.Root ?? default;
            DocumentDefaults = NoteChild(styles, "docDefaults");
            BodyMarkup = body;
            UnreferencedFootnoteDefinitions = IndexBodies(FootnoteBodies, FootnoteAnchors, Footnotes, "footnote");
            UnreferencedEndnoteDefinitions = IndexBodies(EndnoteBodies, EndnoteAnchors, Endnotes, "endnote");
        }

        private static (int Extra, int Omitted) IndexAnchors(SortedDictionary<long, List<OfficeXmlNode>> index,
            HashSet<long> firstReferences, OfficeXmlNode run, string name) {
            int count = 0;
            bool duplicateFirst = false;
            foreach (OfficeXmlNode reference in NoteChildren(run, name)) {
                count++;
                if (NoteId(reference) is not long id) continue;
                if (count == 1) duplicateFirst = !firstReferences.Add(id);
                if (!index.TryGetValue(id, out List<OfficeXmlNode>? anchors)) index.Add(id, anchors = new());
                anchors.Add(run);
            }
            int extra = Math.Max(0, count - 1);
            return (extra, extra + (duplicateFirst ? 1 : 0));
        }

        private static int IndexBodies(SortedDictionary<long, OfficeXmlNode> index,
            SortedDictionary<long, List<OfficeXmlNode>> anchors, OfficeXmlNode root, string name) {
            int unreferenced = 0;
            var seen = new HashSet<long>();
            foreach (OfficeXmlNode note in NoteChildren(root, name)) {
                long? id = NoteId(note);
                if (note.WAttr("type") is null or "normal" &&
                    (!id.HasValue || !anchors.ContainsKey(id.Value) || !seen.Add(id.Value))) unreferenced++;
                if (id.HasValue && !index.ContainsKey(id.Value)) index.Add(id.Value, note);
            }
            return unreferenced;
        }

        internal IReadOnlyList<OfficeXmlNode> Anchors(OdtNoteKind kind, long? id) {
            var index = kind == OdtNoteKind.Footnote ? FootnoteAnchors : EndnoteAnchors;
            return id.HasValue && index.TryGetValue(id.Value, out List<OfficeXmlNode>? runs)
                ? runs : Array.Empty<OfficeXmlNode>();
        }

        internal OfficeXmlNode Body(OdtNoteKind kind, long? id) {
            var index = kind == OdtNoteKind.Footnote ? FootnoteBodies : EndnoteBodies;
            return id.HasValue && index.TryGetValue(id.Value, out OfficeXmlNode note) ? note : default;
        }

        private readonly SortedDictionary<long, List<OfficeXmlNode>> FootnoteAnchors = new();
        private readonly SortedDictionary<long, List<OfficeXmlNode>> EndnoteAnchors = new();
        private readonly SortedDictionary<long, OfficeXmlNode> FootnoteBodies = new();
        private readonly SortedDictionary<long, OfficeXmlNode> EndnoteBodies = new();
        internal readonly OfficeXmlNode Footnotes;
        internal readonly OfficeXmlNode Endnotes;
        internal readonly OfficeXmlNode Settings;
        internal readonly OfficeXmlNode DocumentDefaults;
        internal readonly OfficeXmlNode BodyMarkup;
        internal int SeenWordFootnotes;
        internal int SeenWordEndnotes;
        internal int UnreferencedFootnoteDefinitions;
        internal int UnreferencedEndnoteDefinitions;
        internal int SeenOdtNotes;
        internal int ConvertedFootnotes;
        internal int ConvertedEndnotes;
        internal int UnsupportedFootnotes;
        internal int UnsupportedEndnotes;
        internal int ApproximatedBodies;
        internal int ApproximatedCitations;
        internal int UnsupportedBodyContent;
        internal int ApproximatedReferencePositions;
        internal int ApproximatedReferenceFormatting;
        internal int ApproximatedNumberingAndPlacement;
        internal int ApproximatedSeparators;
        internal int UnsupportedHeaderFooterNotes;
        internal int UnsupportedOdtNoteConfigurations;
        internal bool HasOdtDefaultNoteBodyFormatting;
        internal bool HasOdtDefaultNoteReferenceFormatting;
        internal int CurrentSectionIndex;
        internal WordDocument? WordSource;
        internal ImageCopyBudget Images = new();
        /// <summary>The source's styles by identifier, ignoring case; a style's properties are parsed when first read.</summary>
        internal readonly Dictionary<string, OfficeXmlNode> WordStylesById = new(StringComparer.OrdinalIgnoreCase);
        internal readonly Dictionary<string, bool> InheritedAnchorStyleFormatting = new(StringComparer.OrdinalIgnoreCase);
        internal string? DefaultWordParagraphStyleId;
        internal readonly Dictionary<int, int> FootnotesBySection = new Dictionary<int, int>();
        internal readonly Dictionary<int, int> EndnotesBySection = new Dictionary<int, int>();
        internal readonly SortedSet<long> ProcessedFootnoteIds = new();
        internal readonly SortedSet<long> ProcessedEndnoteIds = new();
    }

    private static void CopyWordNotes(WordRunInfo run, OdtParagraph target, NoteMappingStats notes) {
        if (run.Footnote != null) {
            notes.SeenWordFootnotes++;
            CopyWordNote(run.Footnote.Paragraphs, run.Footnote.ReferenceId, OdtNoteKind.Footnote, target, notes);
            if (HasAmbiguousWordNotePosition(run)) notes.ApproximatedReferencePositions++;
            if (HasCustomWordNoteMark(notes, run.Footnote.ReferenceId, OdtNoteKind.Footnote))
                notes.ApproximatedCitations++;
            if (HasStyledWordNoteAnchor(notes, run.Footnote.ReferenceId, OdtNoteKind.Footnote))
                notes.ApproximatedReferenceFormatting++;
        }
        if (run.Endnote != null) {
            notes.SeenWordEndnotes++;
            CopyWordNote(run.Endnote.Paragraphs, run.Endnote.ReferenceId, OdtNoteKind.Endnote, target, notes);
            if (HasAmbiguousWordNotePosition(run)) notes.ApproximatedReferencePositions++;
            if (HasCustomWordNoteMark(notes, run.Endnote.ReferenceId, OdtNoteKind.Endnote))
                notes.ApproximatedCitations++;
            if (HasStyledWordNoteAnchor(notes, run.Endnote.ReferenceId, OdtNoteKind.Endnote))
                notes.ApproximatedReferenceFormatting++;
        }
    }

    private static bool HasCustomWordNoteMark(NoteMappingStats notes, long? referenceId, OdtNoteKind kind) {
        string name = kind == OdtNoteKind.Footnote ? "footnoteReference" : "endnoteReference";
        return notes.Anchors(kind, referenceId).Any(run => NoteChildren(run, name).Any(reference =>
            NoteId(reference) == referenceId && reference.WAttr("customMarkFollows") is "1" or "true" or "on"));
    }

    private static bool HasStyledWordNoteAnchor(NoteMappingStats notes, long? referenceId, OdtNoteKind kind) {
        string defaultStyle = kind == OdtNoteKind.Footnote ? "FootnoteReference" : "EndnoteReference";
        return notes.Anchors(kind, referenceId).Any(run =>
            NoteChildren(NoteChild(run, "rPr")).Any(child => !child.Is(W, "rStyle") || child.WVal() != defaultStyle) ||
            HasInheritedWordAnchorStyleFormatting(notes, run));
    }

    private static bool HasInheritedWordAnchorStyleFormatting(NoteMappingStats notes, OfficeXmlNode run) {
        if (notes.WordStylesById.Count == 0) return false;
        string? id = NoteChild(NoteChild(run.AncestorOrSelf(W, "p"), "pPr"), "pStyle").WVal() ?? notes.DefaultWordParagraphStyleId;
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        bool hasFormatting = false;
        while (id != null && visited.Add(id)) {
            if (notes.InheritedAnchorStyleFormatting.TryGetValue(id, out hasFormatting)) break;
            if (!notes.WordStylesById.TryGetValue(id, out OfficeXmlNode style)) break;
            if (NoteChildren(NoteChild(style, "rPr")).Any()) {
                hasFormatting = true;
                break;
            }
            id = NoteChild(style, "basedOn").WVal();
        }
        foreach (string visitedId in visited) notes.InheritedAnchorStyleFormatting[visitedId] = hasFormatting;
        return hasFormatting;
    }

    private static bool HasAmbiguousWordNotePosition(WordRunInfo run) =>
        run.Text.Length > 0 || run.PositionedImages.Count > 0 || run.NonTextBreaks?.Count > 0 ||
        run.IsHyperlink || (run.Footnote != null && run.Endnote != null);

    private static bool HasOdtParagraphNoteReferenceFormatting(OdtParagraph paragraph) =>
        paragraph.Bold.HasValue || paragraph.Italic.HasValue || paragraph.Underline.HasValue ||
        paragraph.Strikethrough.HasValue || paragraph.SmallCaps.HasValue ||
        paragraph.FontSizeValue.HasValue || paragraph.Baseline.HasValue ||
        paragraph.TextCase.HasValue || paragraph.Color.HasValue ||
        paragraph.TextBackgroundColor.HasValue || paragraph.FontFamily != null ||
        paragraph.NativeUnderlineStyle.HasValue || paragraph.NativeUnderlineType.HasValue ||
        paragraph.NativeLineThroughStyle.HasValue || paragraph.NativeLineThroughType.HasValue;

    private static void CopyWordNote(IReadOnlyList<WordParagraphInfo> paragraphs, long? referenceId, OdtNoteKind kind,
        OdtParagraph target, NoteMappingStats notes) {
        if (referenceId.HasValue && !(kind == OdtNoteKind.Footnote
            ? notes.ProcessedFootnoteIds : notes.ProcessedEndnoteIds).Add(referenceId.Value)) {
            return;
        }
        if (paragraphs.Count == 0) {
            CountUnsupported(kind, notes);
            return;
        }
        OdtNote result = kind == OdtNoteKind.Footnote
            ? target.AddFootnote(VisibleWordNoteText(paragraphs[0]))
            : target.AddEndnote(VisibleWordNoteText(paragraphs[0]));
        for (int index = 1; index < paragraphs.Count; index++) result.AddParagraph(VisibleWordNoteText(paragraphs[index]));
        if (paragraphs.Any(paragraph => HasNonPlainWordNoteContent(paragraph, kind)) ||
            HasStyledWordNoteBodyRun(notes, referenceId, kind) ||
            HasNonDefaultWordNoteReferenceMark(notes, referenceId, kind))
            notes.ApproximatedBodies++;
        bool unsupportedInline = paragraphs.Any(paragraph => paragraph.Runs.Any(run =>
            run.InlineImage != null || run.Footnote != null || run.Endnote != null)) ||
            HasUnsupportedWordNoteInline(notes, referenceId, kind);
        bool unsupportedBlock = HasUnsupportedWordNoteBlocks(notes, referenceId, kind);
        if (unsupportedInline || unsupportedBlock) notes.UnsupportedBodyContent++;
        if (kind == OdtNoteKind.Footnote) {
            notes.ConvertedFootnotes++;
            Increment(notes.FootnotesBySection, notes.CurrentSectionIndex);
        } else {
            notes.ConvertedEndnotes++;
            Increment(notes.EndnotesBySection, notes.CurrentSectionIndex);
        }
    }

    private static string VisibleWordNoteText(WordParagraphInfo paragraph) {
        if (paragraph.InlineFields.Count == 0) return paragraph.Text;
        var text = new System.Text.StringBuilder();
        WordInlineFieldInfo[] fields = paragraph.InlineFields.OrderBy(field => field.RunIndex).ToArray();
        int fieldIndex = 0;
        for (int runIndex = 0; runIndex <= paragraph.Runs.Count; runIndex++) {
            while (fieldIndex < fields.Length && fields[fieldIndex].RunIndex == runIndex) {
                WordInlineFieldInfo field = fields[fieldIndex++];
                if (!field.IsHiddenInstructionContent) text.Append(field.ResultText);
            }
            if (runIndex < paragraph.Runs.Count) text.Append(paragraph.Runs[runIndex].Text);
        }
        return text.ToString();
    }

    private static void Increment(Dictionary<int, int> counts, int key) =>
        counts[key] = counts.TryGetValue(key, out int count) ? count + 1 : 1;

    private static bool HasUnsupportedWordNoteBlocks(NoteMappingStats notes, long? referenceId, OdtNoteKind kind) =>
        NoteChildren(notes.Body(kind, referenceId)).Any(child => !child.Is(W, "p"));

    private static bool HasUnsupportedWordNoteInline(NoteMappingStats notes, long? referenceId, OdtNoteKind kind) {
        OfficeXmlNode note = notes.Body(kind, referenceId);
        return NoteChildren(note, "p").Any(paragraph =>
            NoteChildren(paragraph).Any(child => !IsWordElement(child, "pPr", "r", "hyperlink"))) ||
            NoteDescendants(note, "r").Any(run => NoteChildren(run).Any(child =>
                !IsWordElement(child, "rPr", "t", "footnoteRef", "endnoteRef", "tab", "cr", "noBreakHyphen", "softHyphen") &&
                (!child.Is(W, "br") || child.WAttr("type") is not (null or "textWrapping"))));
    }

    private static bool HasNonDefaultWordNoteReferenceMark(NoteMappingStats notes, long? referenceId, OdtNoteKind kind) {
        OfficeXmlNode note = notes.Body(kind, referenceId);
        if (note.IsNone) return false;
        string mark = kind == OdtNoteKind.Footnote ? "footnoteRef" : "endnoteRef";
        string defaultStyle = kind == OdtNoteKind.Footnote ? "FootnoteReference" : "EndnoteReference";
        if (NoteDescendants(note, mark).Count() != 1) return true;
        OfficeXmlNode firstVisible = NoteChildren(note, "p")
            .SelectMany(paragraph => NoteDescendants(paragraph, "r")).SelectMany(NoteChildren)
            .FirstOrDefault(child => IsWordElement(child, "footnoteRef", "endnoteRef", "tab", "br") ||
                child.Is(W, "t") && child.InnerText.Length > 0);
        return !firstVisible.Is(W, mark) || NoteDescendants(note, "r").Any(run =>
            NoteChildren(run, mark).Any() &&
            NoteChildren(NoteChild(run, "rPr")).Any(child => !child.Is(W, "rStyle") || child.WVal() != defaultStyle));
    }

    private static bool HasStyledWordNoteBodyRun(NoteMappingStats notes, long? referenceId, OdtNoteKind kind) {
        string mark = kind == OdtNoteKind.Footnote ? "footnoteRef" : "endnoteRef";
        return NoteDescendants(notes.Body(kind, referenceId), "r").Any(run =>
            (!NoteChildren(run, mark).Any() || NoteChildren(run, "t").Any(text => text.InnerText.Length > 0)) &&
            NoteChild(NoteChild(run, "rPr"), "rStyle").Exists);
    }

    private static bool HasNonPlainWordNoteContent(WordParagraphInfo paragraph, OdtNoteKind kind) =>
        HasNonDefaultWordNoteStyle(paragraph, kind) ||
        paragraph.Runs.Any(run => run.NonTextBreaks?.Values.Any(kind => kind != WordBreakType.TextWrapping) == true ||
            run.Text.Length > 0 && (
            run.Bold || run.Italic || run.Underline || run.Strikethrough ||
            run.IsHyperlink ||
            run.FontSize.HasValue || run.FontFamily != null || run.Color.HasValue ||
            run.Highlight != null || run.BackgroundColor?.ToRgbHex() != null ||
            run.RunShadingPattern.HasValue || run.Baseline != null || run.Capitalization != OfficeCapitalization.None)) ||
        paragraph.Alignment != null || paragraph.IndentStart.HasValue ||
        paragraph.IndentEnd.HasValue || paragraph.FirstLineIndent.HasValue || paragraph.HangingIndent.HasValue ||
        paragraph.SpaceAbove.HasValue || paragraph.SpaceBelow.HasValue ||
        paragraph.LineSpacingValue.HasValue || paragraph.LineSpacingRule != null ||
        paragraph.ParagraphFillColor?.ToRgbHex() != null || paragraph.ShadingPattern.HasValue ||
        paragraph.LeftBorder != null || paragraph.RightBorder != null ||
        paragraph.TopBorder != null || paragraph.BottomBorder != null ||
        paragraph.TabStops.Count > 0 || paragraph.IsListItem || paragraph.IsRightToLeft ||
        paragraph.KeepWithNext || paragraph.KeepLinesTogether || paragraph.AvoidWidowAndOrphan ||
        paragraph.PageBreakBefore || paragraph.BookmarkName != null;

    private static bool HasNonDefaultWordNoteStyle(WordParagraphInfo paragraph, OdtNoteKind kind) {
        string defaultId = kind == OdtNoteKind.Footnote ? "FootnoteText" : "EndnoteText";
        if (!string.IsNullOrWhiteSpace(paragraph.StyleId))
            return !string.Equals(paragraph.StyleId, defaultId, StringComparison.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(paragraph.StyleName)) return false;
        string defaultName = kind == OdtNoteKind.Footnote ? "Footnote Text" : "Endnote Text";
        return !string.Equals(paragraph.StyleName, defaultName, StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(paragraph.StyleName, defaultId, StringComparison.OrdinalIgnoreCase);
    }

    private static void CountWordNoteSettingsLoss(WordDocument source, NoteMappingStats notes) {
        int affectedNotes = 0;
        bool documentFootnoteSettings = HasDocumentNoteSettings(notes.Settings, "footnotePr");
        bool documentEndnoteSettings = HasDocumentNoteSettings(notes.Settings, "endnotePr");
        foreach (KeyValuePair<int, int> entry in notes.FootnotesBySection) {
            if (documentFootnoteSettings || HasSectionFootnoteSettings(source.Sections[entry.Key].FootnoteSettings))
                affectedNotes += entry.Value;
        }
        foreach (KeyValuePair<int, int> entry in notes.EndnotesBySection) {
            if (documentEndnoteSettings || HasSectionEndnoteSettings(source.Sections[entry.Key].EndnoteSettings))
                affectedNotes += entry.Value;
        }
        bool hasUnreferencedConfiguration = documentFootnoteSettings || documentEndnoteSettings ||
            source.Sections.Any(section => HasSectionFootnoteSettings(section.FootnoteSettings) ||
                HasSectionEndnoteSettings(section.EndnoteSettings));
        notes.ApproximatedNumberingAndPlacement = hasUnreferencedConfiguration
            ? Math.Max(1, affectedNotes) : affectedNotes;
        notes.ApproximatedSeparators += CountCustomizedWordSeparators(
            NoteChildren(notes.Footnotes, "footnote")) + CountCustomizedWordSeparatorReferences(notes, OdtNoteKind.Footnote);
        notes.ApproximatedSeparators += CountCustomizedWordSeparators(
            NoteChildren(notes.Endnotes, "endnote")) + CountCustomizedWordSeparatorReferences(notes, OdtNoteKind.Endnote);
        if (notes.ConvertedFootnotes > 0 && HasCustomizedDefaultWordNoteStyle(notes, "FootnoteText"))
            notes.ApproximatedBodies += notes.ConvertedFootnotes;
        if (notes.ConvertedFootnotes > 0 && HasCustomizedDefaultWordNoteReferenceStyle(notes, "FootnoteReference"))
            notes.ApproximatedReferenceFormatting += notes.ConvertedFootnotes;
        if (notes.ConvertedEndnotes > 0 && HasCustomizedDefaultWordNoteStyle(notes, "EndnoteText"))
            notes.ApproximatedBodies += notes.ConvertedEndnotes;
        if (notes.ConvertedEndnotes > 0 && HasCustomizedDefaultWordNoteReferenceStyle(notes, "EndnoteReference"))
            notes.ApproximatedReferenceFormatting += notes.ConvertedEndnotes;
        if (HasAuthoredWordDocumentDefaults(notes))
            notes.ApproximatedBodies += notes.ConvertedFootnotes + notes.ConvertedEndnotes;
        if (HasAuthoredWordDocumentRunDefaults(notes))
            notes.ApproximatedReferenceFormatting += notes.ConvertedFootnotes + notes.ConvertedEndnotes;
    }

    private static bool HasAuthoredWordDocumentDefaults(NoteMappingStats notes) {
        OfficeXmlNode paragraph = NoteChild(NoteChild(notes.DocumentDefaults, "pPrDefault"), "pPr");
        OfficeXmlNode spacing = NoteChild(paragraph, "spacing");
        return HasAuthoredWordDocumentRunDefaults(notes) ||
            NoteChildren(paragraph).Any(child => !child.Is(W, "spacing")) ||
            spacing.Exists && !HasNoteSpacing(spacing, "160", "259");
    }

    private static bool HasAuthoredWordDocumentRunDefaults(NoteMappingStats notes) {
        OfficeXmlNode run = NoteChild(NoteChild(notes.DocumentDefaults, "rPrDefault"), "rPr");
        if (NoteChildren(run).Any(child => !IsWordElement(child, "rFonts", "sz", "szCs", "lang"))) return true;
        OfficeXmlNode fonts = NoteChild(run, "rFonts");
        if (fonts.Exists && (fonts.WAttr("asciiTheme") != "minorHAnsi" || fonts.WAttr("hAnsiTheme") != "minorHAnsi" ||
            fonts.WAttr("eastAsiaTheme") != "minorHAnsi" || fonts.WAttr("cstheme") != "minorBidi" ||
            fonts.WAttr("ascii") != null || fonts.WAttr("hAnsi") != null ||
            fonts.WAttr("eastAsia") != null || fonts.WAttr("cs") != null)) return true;
        OfficeXmlNode size = NoteChild(run, "sz");
        OfficeXmlNode complexSize = NoteChild(run, "szCs");
        if (size.Exists && size.WVal() != "22" || complexSize.Exists && complexSize.WVal() != "22") return true;
        OfficeXmlNode languages = NoteChild(run, "lang");
        return languages.Exists && (languages.WVal() != "en-US" ||
            languages.WAttr("eastAsia") != "en-US" || languages.WAttr("bidi") != "ar-SA");
    }

    private static int CountCustomizedWordSeparators(IEnumerable<OfficeXmlNode> candidates) => candidates.Count(note => {
        if (note.WAttr("type") is null or "normal") return false;
        OfficeXmlNode[] blocks = NoteChildren(note).ToArray();
        if (blocks.Length != 1 || !blocks[0].Is(W, "p")) return true;
        OfficeXmlNode paragraph = blocks[0];
        OfficeXmlNode properties = NoteChild(paragraph, "pPr");
        OfficeXmlNode[] runs = NoteChildren(paragraph, "r").ToArray();
        if (runs.Length != 1 || NoteChildren(paragraph).Count() != (properties.Exists ? 2 : 1)) return true;
        OfficeXmlNode[] children = NoteChildren(runs[0]).ToArray();
        if (children.Length != 1 || !IsWordElement(children[0], "separator", "continuationSeparator")) return true;
        return properties.Exists && (NoteChildren(properties).Count() != 1 ||
            !HasNoteSpacing(NoteChild(properties, "spacing"), "0", "240"));
    });

    private static int CountCustomizedWordSeparatorReferences(NoteMappingStats notes, OdtNoteKind kind) {
        string property = kind == OdtNoteKind.Footnote ? "footnotePr" : "endnotePr";
        string reference = kind == OdtNoteKind.Footnote ? "footnote" : "endnote";
        return NoteChildren(notes.Settings, property)
            .Concat(NoteDescendants(notes.BodyMarkup, "sectPr").SelectMany(section => NoteChildren(section, property)))
            .SelectMany(node => NoteChildren(node, reference))
            .Count(node => NoteId(node) is not (-1 or 0));
    }

    private static bool HasSectionFootnoteSettings(WordFootnoteSettings settings) =>
        settings.Position.HasValue || settings.NumberingRestart.HasValue ||
        settings.StartNumber.HasValue || settings.NumberingFormat.HasValue;

    private static bool HasSectionEndnoteSettings(WordEndnoteSettings settings) =>
        // Placement is document-wide and checked from authored settings above.
        // The section view also exposes the effective default when none is stored.
        settings.NumberingRestart.HasValue ||
        settings.StartNumber.HasValue || settings.NumberingFormat.HasValue;

    private static void CountOdtNoteConfigurationLoss(OdtDocument source, NoteMappingStats notes) {
        System.Xml.Linq.XNamespace text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
        System.Xml.Linq.XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        var classes = new HashSet<string>(source.TextBody.Descendants(text + "note").Select(note => (string?)note.Attribute(text + "note-class") ?? "footnote"));
        foreach (string part in new[] { "styles.xml", "content.xml" }) {
            if (!source.Package.ContainsEntry(part)) continue;
            System.Xml.Linq.XDocument document = source.Package.GetXml(part);
            // Writer and Word write their defaults into every document. Only what notes really show differently is lost.
            notes.UnsupportedOdtNoteConfigurations += document.Descendants(text + "notes-configuration").Count(settings =>
                classes.Contains((string?)settings.Attribute(text + "note-class") ?? "footnote") && !IsUsualNoteConfiguration(settings));
            if (classes.Contains("footnote")) notes.UnsupportedOdtNoteConfigurations += document.Descendants(style + "footnote-sep").Count(separator =>
                !Is(separator, style + "line-style", "solid") || !Is(separator, style + "adjustment", "left") ||
                !Is(separator, style + "rel-width", "25%", "33%") || !Is(separator, style + "color", "#000000") ||
                !IsAbout(separator, style + "width", 0.5D) || !IsAbout(separator, style + "distance-before-sep", 2.85D) || !IsAbout(separator, style + "distance-after-sep", 2.85D));
        }
    }

    private static bool IsUsualNoteConfiguration(System.Xml.Linq.XElement settings) {
        System.Xml.Linq.XNamespace text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
        System.Xml.Linq.XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        bool endnotes = (string?)settings.Attribute(text + "note-class") == "endnote";
        return Is(settings, style + "num-format", endnotes ? "i" : "1") && Is(settings, text + "start-value", "0") &&
            Is(settings, text + "start-numbering-at", "document") && Is(settings, text + "footnotes-position", endnotes ? "document" : "page") &&
            Is(settings, style + "num-prefix", string.Empty) && Is(settings, style + "num-suffix", string.Empty) && !settings.HasElements &&
            // The style of a note's text is not checked here, since every paragraph of a note names its own.
            Is(settings, text + "citation-style-name", "Footnote_20_Symbol", "Endnote_20_Symbol", "FootnoteReference", "EndnoteReference") &&
            Is(settings, text + "citation-body-style-name", "Footnote_20_anchor", "Endnote_20_anchor", "FootnoteReference", "EndnoteReference") &&
            Is(settings, text + "master-page-name", "Footnote", "Endnote");
    }

    private static bool IsAbout(System.Xml.Linq.XElement element, System.Xml.Linq.XName attribute, double points) =>
        (string?)element.Attribute(attribute) is not { } value || OfficeLength.TryParse(value, out OfficeLength length) && Math.Abs(length.ToPoints() - points) <= 0.1D;

    private static bool Is(System.Xml.Linq.XElement element, System.Xml.Linq.XName attribute, params string[] usual) =>
        (string?)element.Attribute(attribute) is not { } value || usual.Contains(value);

    private static bool HasCustomizedDefaultWordNoteStyle(NoteMappingStats notes, string styleId) {
        if (!notes.WordStylesById.TryGetValue(styleId, out OfficeXmlNode style)) return false;
        if (notes.WordStylesById.TryGetValue("Normal", out OfficeXmlNode normal) &&
            HasInheritedNoteStyleFormatting(notes, normal)) return true;
        if (style.WAttr("customStyle") is "1" or "true" or "on" || NoteChild(style, "basedOn").WVal() != "Normal") return true;
        OfficeXmlNode paragraph = NoteChild(style, "pPr");
        if (NoteChildren(paragraph).Count() != 1 || !HasNoteSpacing(NoteChild(paragraph, "spacing"), "0", "240")) return true;
        OfficeXmlNode run = NoteChild(style, "rPr");
        return NoteChildren(run).Count() != 2 || NoteChild(run, "sz").WVal() != "20" || NoteChild(run, "szCs").WVal() != "20";
    }

    private static bool HasInheritedNoteStyleFormatting(NoteMappingStats notes, OfficeXmlNode current) {
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (current.Exists) {
            if (NoteChildren(NoteChild(current, "pPr")).Any() || NoteChildren(NoteChild(current, "rPr")).Any()) return true;
            string? baseId = NoteChild(current, "basedOn").WVal();
            if (string.IsNullOrEmpty(baseId)) return false;
            if (!visited.Add(baseId!) || !notes.WordStylesById.TryGetValue(baseId!, out current)) return true;
        }
        return false;
    }

    private static bool HasCustomizedDefaultWordNoteReferenceStyle(NoteMappingStats notes, string styleId) {
        if (!notes.WordStylesById.TryGetValue(styleId, out OfficeXmlNode style)) return false;
        if (style.WAttr("customStyle") is "1" or "true" or "on" ||
            NoteChild(style, "basedOn").WVal() != "DefaultParagraphFont") return true;
        if (notes.WordStylesById.TryGetValue("DefaultParagraphFont", out OfficeXmlNode baseStyle) &&
            (NoteChildren(NoteChild(baseStyle, "rPr")).Any() || NoteChild(baseStyle, "basedOn").Exists)) return true;
        OfficeXmlNode properties = NoteChild(style, "rPr");
        return NoteChildren(properties).Count() != 1 || NoteChild(properties, "vertAlign").WVal() != "superscript";
    }

    private static bool HasDocumentNoteSettings(OfficeXmlNode settings, string name) =>
        NoteChildren(NoteChild(settings, name)).Any(child => IsWordElement(child, "numFmt", "numStart", "numRestart", "pos"));

    private static bool HasNoteSpacing(OfficeXmlNode spacing, string after, string line) =>
        spacing.WAttr("after") == after && spacing.WAttr("line") == line && spacing.WAttr("lineRule") == "auto";

    private static long? NoteId(OfficeXmlNode note) =>
        long.TryParse(note.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) ? id : null;

    private static bool IsWordElement(OfficeXmlNode node, params string[] names) =>
        node.NamespaceId == W && Array.IndexOf(names, node.LocalName) >= 0;

    private static OfficeXmlNode NoteChild(OfficeXmlNode node, string name) =>
        WordMarkupSelection.Child(node, W, name);

    private static IEnumerable<OfficeXmlNode> NoteChildren(OfficeXmlNode node) =>
        WordMarkupSelection.Children(node);

    private static IEnumerable<OfficeXmlNode> NoteChildren(OfficeXmlNode node, string name) =>
        NoteChildren(node).Where(child => child.Is(W, name));

    private static IEnumerable<OfficeXmlNode> NoteDescendants(OfficeXmlNode root, string name) =>
        WordMarkupSelection.Descendants(root).Where(child => child.Is(W, name));

    private static void CopyOdtNote(OdtNote source, WordParagraph target, OdtImportContext context) {
        NoteMappingStats notes = context.Notes;
        notes.SeenOdtNotes++;
        XElement? body = source.Element.Element(OdfNamespaces.Text + "note-body");
        List<OdtParagraph> paragraphs = body == null ? new() : EnumerateStoryParagraphs(context.Document, body).ToList();
        if (!source.Kind.HasValue || paragraphs.Count == 0) {
            if (source.Kind == OdtNoteKind.Endnote) notes.UnsupportedEndnotes++;
            else notes.UnsupportedFootnotes++;
            return;
        }
        if (paragraphs.Any(paragraph => ContainsInlineKind(paragraph.InlineNodes, OdtInlineNodeKind.Note))) {
            CountUnsupported(source.Kind.Value, notes);
            return;
        }
        if (paragraphs.Any(paragraph => ContainsUnsupportedNoteBodyInline(paragraph.InlineNodes)))
            notes.UnsupportedBodyContent++;
        string text = ReadNoteText(body!, context);
        if (source.Kind == OdtNoteKind.Footnote) {
            target.AddFootnote(text);
            notes.ConvertedFootnotes++;
            if (source.HasCustomCitationLabel ||
                source.Citation != notes.ConvertedFootnotes.ToString(System.Globalization.CultureInfo.InvariantCulture))
                notes.ApproximatedCitations++;
        } else {
            target.AddEndnote(text);
            notes.ConvertedEndnotes++;
            if (source.HasCustomCitationLabel ||
                source.Citation != notes.ConvertedEndnotes.ToString(System.Globalization.CultureInfo.InvariantCulture))
                notes.ApproximatedCitations++;
        }
        foreach (XElement comment in body!.Descendants().Where(IsAnnotation)) CopyOdtComment(comment, target, context);
        if (notes.HasOdtDefaultNoteBodyFormatting || !source.HasOnlyParagraphs || paragraphs.Count != 1 || paragraphs.Any(paragraph => paragraph.StyleName != null ||
            paragraph.InlineNodes.Any(node => node.Kind != OdtInlineNodeKind.Text))) notes.ApproximatedBodies++;
    }

    private static bool ContainsInlineKind(IReadOnlyList<OdtInlineNode> nodes, OdtInlineNodeKind kind) =>
        nodes.Any(node => node.Kind == kind || ContainsInlineKind(node.Children, kind));

    private static bool ContainsUnsupportedNoteBodyInline(IReadOnlyList<OdtInlineNode> nodes) =>
        nodes.Any(node => node.Kind == OdtInlineNodeKind.Image || node.Kind == OdtInlineNodeKind.Other && !IsAnnotation(node.Element!) ||
            ContainsUnsupportedNoteBodyInline(node.Children));

    private static bool HasOdtDefaultNoteBodyFormatting(OdtDocument source) {
        if (!source.Package.ContainsEntry("styles.xml")) return false;
        System.Xml.Linq.XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        return source.Package.GetXml("styles.xml").Descendants(style + "default-style")
            .Where(element => (string?)element.Attribute(style + "family") is "paragraph" or "text")
            .SelectMany(element => element.Elements())
            .Any(element => (element.Name == style + "paragraph-properties" ||
                             element.Name == style + "text-properties") &&
                            (element.HasAttributes || element.HasElements));
    }

    private static bool HasOdtDefaultNoteReferenceFormatting(OdtDocument source) {
        if (!source.Package.ContainsEntry("styles.xml")) return false;
        System.Xml.Linq.XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        return source.Package.GetXml("styles.xml").Descendants(style + "default-style")
            .Where(element => (string?)element.Attribute(style + "family") is "paragraph" or "text")
            .SelectMany(element => element.Elements(style + "text-properties"))
            .Any(element => element.HasAttributes || element.HasElements);
    }

    private static void CountUnsupported(OdtNoteKind kind, NoteMappingStats notes) {
        if (kind == OdtNoteKind.Footnote) notes.UnsupportedFootnotes++;
        else notes.UnsupportedEndnotes++;
    }

    private static void CountUnsupportedHeaderFooterNote(NoteMappingStats notes) {
        notes.SeenOdtNotes++;
        notes.UnsupportedHeaderFooterNotes++;
    }

    private static void AddNoteMappings(OdfConversionReport report, NoteMappingStats notes) {
        AddCount(report, "footnotes", notes.ConvertedFootnotes);
        AddCount(report, "endnotes", notes.ConvertedEndnotes);
        if (notes.UnreferencedFootnoteDefinitions > 0) report.Add("source-footnotes",
            OdfConversionMappingStatus.Unsupported, notes.UnreferencedFootnoteDefinitions,
            "Word footnote definitions without a body reference or with duplicate IDs were omitted.");
        if (notes.UnreferencedEndnoteDefinitions > 0) report.Add("source-endnotes",
            OdfConversionMappingStatus.Unsupported, notes.UnreferencedEndnoteDefinitions,
            "Word endnote definitions without a body reference or with duplicate IDs were omitted.");
        if (notes.UnsupportedFootnotes > 0) report.Add("footnotes", OdfConversionMappingStatus.Unsupported,
            notes.UnsupportedFootnotes, "Note references with unsupported bodies, classes, or repeated references to one Word note were omitted.");
        if (notes.UnsupportedEndnotes > 0) report.Add("endnotes", OdfConversionMappingStatus.Unsupported,
            notes.UnsupportedEndnotes, "Note references with unsupported bodies or repeated references to one Word note were omitted.");
        if (notes.ApproximatedBodies > 0) report.Add("note-body-formatting", OdfConversionMappingStatus.Approximated,
            notes.ApproximatedBodies, "Note text was retained, but some body formatting, paragraph structure, or reference mark placement was flattened.");
        if (notes.UnsupportedBodyContent > 0) report.Add("note-body-content", OdfConversionMappingStatus.Unsupported,
            notes.UnsupportedBodyContent, "Note text was retained, but embedded media or unsupported block or inline content was omitted.");
        if (notes.UnsupportedHeaderFooterNotes > 0) report.Add("note-headers-footers", OdfConversionMappingStatus.Unsupported,
            notes.UnsupportedHeaderFooterNotes, "ODT header and footer note references were omitted because Word does not permit them there.");
        if (notes.UnsupportedOdtNoteConfigurations > 0) report.Add("note-configuration", OdfConversionMappingStatus.Unsupported,
            notes.UnsupportedOdtNoteConfigurations, "ODT note numbering, placement, or footnote separator configuration was not carried into Word.");
        if (notes.ApproximatedReferencePositions > 0) report.Add("note-reference-position", OdfConversionMappingStatus.Approximated,
            notes.ApproximatedReferencePositions,
            "A Word run contained a note reference with text, another note, a break, an image, or a hyperlink; inline context or order may have changed.");
        if (notes.ApproximatedReferenceFormatting > 0) report.Add("note-reference-formatting", OdfConversionMappingStatus.Approximated,
            notes.ApproximatedReferenceFormatting, "Direct or inherited note-reference formatting was replaced by the destination's default note reference.");
        if (notes.ApproximatedCitations > 0) report.Add("note-citations", OdfConversionMappingStatus.Approximated,
            notes.ApproximatedCitations, "Custom Word or ODT note marks were replaced with automatic numbering.");
        if (notes.ApproximatedSeparators > 0) report.Add("note-separators", OdfConversionMappingStatus.Approximated,
            notes.ApproximatedSeparators, "Customized Word note separators were not carried into ODT.");
        if (notes.ApproximatedNumberingAndPlacement > 0) report.Add("note-numbering-placement", OdfConversionMappingStatus.Approximated,
            notes.ApproximatedNumberingAndPlacement,
            "Word note numbering format, start, restart, or placement settings were not carried into ODT.");
    }
}
