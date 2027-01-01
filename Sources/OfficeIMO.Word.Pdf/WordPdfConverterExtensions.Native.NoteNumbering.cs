using OfficeIMO.Core;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Keeps reference identity distinct from labels that can repeat between note kinds or sections.</summary>
    private enum NativeNoteKind { Footnote, Endnote }
    private readonly record struct NativeNoteKey(NativeNoteKind Kind, long Id);

    private sealed partial class NativeNoteNumbering {
        private const int MaximumGeneratedLabelCharacters = 100_000;
        private readonly Dictionary<NativeNoteKey, int> tokensById = new();
        private readonly Dictionary<int, string> labelsByToken = new();
        private int generatedLabelCharacters;
        private int? chicagoLimit;
        private readonly WordDocument document;
        private readonly WordPdfExportOptions? options;
        private readonly WordNoteLabels labels;
        private bool pageRestartReported;
        private bool placementFallbackReported;
        private bool separatorMarkOmissionReported;
        private bool separatorDecorationOmissionReported;
        private WordSection? currentSection;
        private readonly Dictionary<NativeNoteKey, NativePageFootnoteSource> pageFootnotes = new();
        internal bool EndnotesAtDocumentEnd { get; }
        internal bool TryGetPageFootnote(NativeNoteKey key, out OfficeIMO.Pdf.PdfFootnoteDefinition? definition) =>
            TryGetPageFootnoteDefinition(key, out definition);
        private bool TryGetPageFootnoteDefinition(NativeNoteKey key, out OfficeIMO.Pdf.PdfFootnoteDefinition? definition) {
            bool found = pageFootnotes.TryGetValue(key, out NativePageFootnoteSource? source);
            definition = found && ReferenceEquals(source!.Section, currentSection) ? source.Definition : null;
            return definition != null;
        }
        internal void SetPageFootnote(NativePageFootnoteSource source) => pageFootnotes[source.Key] = source;

        internal NativeNoteNumbering(WordDocument document, WordPdfExportOptions? options) {
            this.document = document;
            labels = new WordNoteLabels(document) { StartsPagesAtOne = UsesModernNativeWordLayout(document) };
            this.options = options;
            EndnotesAtDocumentEnd = document.EndnoteSettings.Position == WordEndnotePosition.DocumentEnd;
        }

        internal NativeNoteNumbering CreateRunningReferenceSnapshot(WordSection section) {
            var snapshot = new NativeNoteNumbering(document, null);
            snapshot.BeginSection(section);
            foreach (var pair in tokensById) snapshot.tokensById.Add(pair.Key, pair.Value);
            foreach (var pair in labelsByToken) snapshot.labelsByToken.Add(pair.Key, pair.Value);
            snapshot.customMarkTokens.UnionWith(customMarkTokens);
            snapshot.generatedLabelCharacters = generatedLabelCharacters;
            return snapshot;
        }

        internal void BeginSection(WordSection section) {
            currentSection = section;
            labels.BeginSection(section);
        }

        internal void ReportSeparatorMarkOmission() {
            if (separatorMarkOmissionReported || options == null) return;
            separatorMarkOmissionReported = true;
            AddNativeExportWarning(options, "native-footnote-separator-mark-omitted", "footnote separator",
                "The separator paragraph and its spacing are retained, but its rule mark is not painted because the selected font does not provide usable strike-band metrics.");
        }

        internal void ReportSeparatorDecorationOmission(string reason) {
            if (separatorDecorationOmissionReported || options == null) return;
            separatorDecorationOmissionReported = true;
            AddNativeExportWarning(options, "native-footnote-separator-decoration-omitted", "footnote separator",
                "The separator rule is retained, but an additional authored decoration is not painted. " + reason);
        }

        private void ReportPageRestart() {
            if (pageRestartReported || options == null) return;
            pageRestartReported = true;
            AddNativeExportWarning(options, "native-note-page-restart-approximated", "notes",
                "Page-based note numbering restart is not applied; note labels continue through the section.");
        }

        internal void ReportPlacementFallback(string? reason = null) {
            if (labels.RestartsFootnotesOnPage) ReportPageRestart();
            if (placementFallbackReported || options == null) return;
            placementFallbackReported = true;
            AddNativeExportWarning(options, "native-footnote-placement-approximated", "footnotes",
                "This footnote profile is placed in document flow after its section. Supported paragraph formatting is retained; page placement is approximated, and unsupported content is reported separately." +
                (reason == null ? string.Empty : " " + reason));
        }

        internal bool ContainsKey(NativeNoteKey key) => tokensById.ContainsKey(key);
        internal bool TryGetValue(NativeNoteKey key, out int token) => tokensById.TryGetValue(key, out token);
        internal string GetLabel(int token) => labelsByToken[token];

        // A reference with w:customMarkFollows shows the mark typed after it instead of a
        // generated number, and Word does not count it when numbering the other notes.
        private HashSet<NativeNoteKey>? customMarkReferences;

        private bool HasCustomMark(NativeNoteKey key) {
            if (customMarkReferences == null) {
                customMarkReferences = new HashSet<NativeNoteKey>();
                foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
                    foreach (OfficeXmlNode reference in root.DescendantElements()) {
                        bool footnote = reference.IsW("footnoteReference");
                        if (!footnote && !reference.IsW("endnoteReference")) continue;
                        if (!WordNoteLabels.HasCustomMark(reference)) continue;
                        if (WordXml.ParseInt64(reference.WAttr("id")) is not long id) continue;
                        customMarkReferences.Add(footnote ? GetNativeFootnoteKey(id) : GetNativeEndnoteKey(id));
                    }
                }
            }
            return customMarkReferences.Contains(key);
        }

        // A later Roman or repeated-letter label can be much longer than its decimal
        // ordinal. Reserve the formatter's full allowance for any note that can use one.
        // Never shorten those labels to make room for a Chicago symbol sequence.
        private int ChicagoExpansionLimit() {
            int foot = document.FootnotesNode().WElements("footnote").Count(WordConverterNodes.IsOrdinaryNote);
            int end = document.EndnotesNode().WElements("endnote").Count(WordConverterNodes.IsOrdinaryNote);
            var formats = new WordNoteLabels(document);
            bool footOnlyChicago = true, endOnlyChicago = true;
            foreach (WordSection section in document.Sections) {
                formats.BeginSection(section);
                footOnlyChicago &= formats.UsesChicago(false);
                endOnlyChicago &= formats.UsesChicago(true);
            }
            const int maximumExpandedLabel = 4096;
            long other = (footOnlyChicago ? 0L : foot) + (endOnlyChicago ? 0L : end);
            long available = MaximumGeneratedLabelCharacters - other * maximumExpandedLabel;
            long symbols = (long)foot + end - other;
            return (int)Math.Max(0, available / Math.Max(1, symbols));
        }

        internal string Add(NativeNoteKey key, bool endnote) {
            if (HasCustomMark(key)) {
                int customToken = tokensById.Count + 1;
                tokensById.Add(key, customToken);
                labelsByToken.Add(customToken, string.Empty);
                customMarkTokens.Add(customToken);
                return string.Empty;
            }
            if (labels.UsesChicago(endnote)) chicagoLimit ??= ChicagoExpansionLimit();
            string label = labels.Next(endnote, chicagoLimit ?? int.MaxValue);
            if (labels.LastUsedUnsupportedFormat && options != null)
                AddNativeExportWarning(options, "native-note-number-format-unsupported", endnote ? "endnote" : "footnote",
                    "The note format is unsupported or its label would exceed the available space. A decimal label was used.");
            if (endnote && labels.RestartsEndnotesOnPage) ReportPageRestart();
            if (label.Length > MaximumGeneratedLabelCharacters - generatedLabelCharacters)
                throw new InvalidDataException("The document's note labels exceed the cumulative character limit.");
            int token = tokensById.Count + 1;
            tokensById.Add(key, token);
            labelsByToken.Add(token, label);
            generatedLabelCharacters += label.Length;
            if (!endnote && currentSection != null) numberedFootnotes.Add((currentSection, key, token));
            return label;
        }
    }
}
