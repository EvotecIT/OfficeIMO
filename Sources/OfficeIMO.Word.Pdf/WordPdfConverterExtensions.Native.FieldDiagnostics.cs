namespace OfficeIMO.Word.Pdf;


/// <summary>Source-only field metadata scoped to one PDF conversion operation.</summary>
internal sealed class NativeFieldResultDiagnosticIndex {
    internal NativeFieldResultDiagnosticIndex(WordDocument document) {
        FieldsByParagraph = WordFieldInventory.InspectWithSource(document)
            .Where(field => !field.HasStoredResult && field.SourceNode().Ancestor(WordXml.W, "p").Exists)
            .ToLookup(field => field.SourceNode().Ancestor(WordXml.W, "p"));
    }

    internal ILookup<OfficeXmlNode, WordFieldInventory.FieldInfoCandidate> FieldsByParagraph { get; }
    internal HashSet<OfficeXmlNode> DiagnosedSources { get; } = new();
}

public static partial class WordPdfConverterExtensions {
    private static void RecordNativeFieldResultDiagnostics(WordParagraph paragraph, WordPdfExportOptions options,
        string source, bool runningStory) {
        OfficeXmlNode paragraphNode = paragraph.Node();
        if (paragraphNode.IsNone) return;
        // A note's paragraphs reach this check through the flow of the page they are drawn on.
        if (paragraphNode.Ancestor(WordXml.W, "footnote").Exists) source = "footnote";
        else if (paragraphNode.Ancestor(WordXml.W, "endnote").Exists) source = "endnote";
        NativeFieldResultDiagnosticIndex index = options.FieldResultDiagnostics ??=
            new NativeFieldResultDiagnosticIndex(paragraph._document);
        foreach (WordFieldInventory.FieldInfoCandidate field in index.FieldsByParagraph[paragraphNode]) {
            if (!index.DiagnosedSources.Add(field.SourceNode()) || !IsNativeDisplayResultField(paragraph._document, field) ||
                !WordConverterNodes.IsFieldVisibleBefore(field.SourceNode())) continue;
            // These running counters are calculated by the pagination owner even
            // when the source has no result separator or display cache.
            if (runningStory && TryGetNativeHeaderFooterFieldToken(field.Info.InstructionText, out _, out _)) continue;
            OfficeXmlNode formattingRun = field.SourceNode().Ancestor(WordXml.W, "r");
            if (formattingRun.IsNone) formattingRun = paragraphNode.CreateElement(WordXml.W, "r");
            if (IsNativeHiddenTextRun(paragraph._document.RunView(paragraphNode, formattingRun), paragraph)) continue;
            AddNativeExportWarning(options, "native-field-result-unavailable",
                source + " " + field.Info.PartUri + " field " + field.Info.Index.ToString(System.Globalization.CultureInfo.InvariantCulture),
                "The visible " + field.Info.FieldType + " field has no stored display result. PDF conversion does not evaluate this field here, so its display result is omitted; the Word source is unchanged.");
        }
    }

    // Fields that show nothing in Word (prompts, bookmarks, index and table entries,
    // mail-merge record control) need no cached result. Every other field, an
    // unknown or unparsed instruction included, has a visible result that the PDF
    // only shows when the source stores it.
    private static bool IsNativeDisplayResultField(WordDocument document, WordFieldInventory.FieldInfoCandidate field) =>
        !IsNativeNonDisplayField(field.Info.FieldType) && !IsNativeRenderedLegacyFormField(document, field.SourceNode());

    private static bool IsNativeNonDisplayField(WordFieldType? type) => type is
        WordFieldType.Advance or WordFieldType.Ask or WordFieldType.Next or WordFieldType.NextIf or
        WordFieldType.Print or WordFieldType.Private or WordFieldType.RD or WordFieldType.Set or
        WordFieldType.SkipIf or WordFieldType.TA or WordFieldType.TC or WordFieldType.XE;
}
