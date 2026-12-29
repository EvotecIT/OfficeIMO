using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    internal static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions options,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) {
        ReaderInputLimits.EnforceFileSize(path, options.MaxInputBytes);
        token.ThrowIfCancellationRequested();
        OdfDocument document = OdfReaderAdmission.Run(() => LoadSource(path, options, formatOptions, token));
        return ProjectDocument(document, Path.GetFullPath(path), options, formatOptions, token);
    }

    internal static OfficeDocumentReadResult ReadDocument(Stream stream, string? name, ReaderOptions options,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) {
        Stream input = ReaderInputLimits.EnsureSeekableReadStream(stream, options.MaxInputBytes, out bool owns, token);
        try {
            token.ThrowIfCancellationRequested();
            string source = string.IsNullOrWhiteSpace(name) ? "document.odf" : name!;
            OdfDocument document = OdfReaderAdmission.Run(() => LoadSource(input, source, options, formatOptions, token));
            return ProjectDocument(document, source, options, formatOptions, token);
        } finally { if (owns) input.Dispose(); }
    }

    internal static OfficeDocumentReadResult ProjectDocument(OdfDocument document, string path, ReaderOptions options,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) =>
        OdfReaderAdmission.Run(() => ProjectDocumentCore(document, path, options, formatOptions, token));

    private static OfficeDocumentReadResult ProjectDocumentCore(OdfDocument document, string path, ReaderOptions options,
        ReaderOpenDocumentOptions formatOptions, CancellationToken token) {
        var budget = new ProjectionBudget(formatOptions.MaxExtractedCharacters);
        ReaderChunk[] chunks = ReadDocument(document, path, options, formatOptions, token, budget).ToArray();
        var result = DocumentReaderEngine.CreateDocumentResult(chunks, ReaderInputKind.OpenDocument,
            capabilities: new[] { "officeimo.reader.opendocument.native-rich-v1" });
        result.Source.Title = document.Properties.Title;
        result.Source.Author = document.Properties.Author;
        result.Source.Subject = document.Properties.Subject;
        result.Diagnostics = result.Diagnostics.Concat(document.Diagnostics.Select(diagnostic => new OfficeDocumentDiagnostic {
            Code = diagnostic.Id, Message = diagnostic.Message, Source = "officeimo.opendocument",
            Category = OfficeDocumentDiagnosticCategory.Parsing,
            Severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error ? OfficeDiagnosticSeverity.Error : OfficeDiagnosticSeverity.Warning,
            Location = new ReaderLocation { Path = path, StartLine = diagnostic.LineNumber },
            Attributes = ReaderInspectionMetadataBuilder.Attributes(("partPath", diagnostic.PartPath), ("linePosition", diagnostic.LinePosition?.ToString(CultureInfo.InvariantCulture)))
        })).ToArray();
        if (options.Projection == ReaderProjection.TextAndMetadata)
            return CompleteTextAndMetadata(document, path, options, formatOptions, result, token);
        var resources = new OpenDocumentRichResources(document, formatOptions, result, token);
        var rich = new OpenDocumentRichBlocks(formatOptions, token);
        if (document is OdtDocument text) {
            // Notes, headers and footers follow as native blocks with their own locations.
            rich.Retain(result.Blocks.Where(static block => block.Location.SourceBlockKind is not (NotesKind or HeadersKind)));
            // The chunks have used their allowance for the same headers and footers, so the blocks count their own characters.
            budget.RestoreCharacters();
            ProjectTextRich(text, path, options, resources, rich, result, budget, token);
        } else if (document is OdpDocument presentation) {
            ProjectPresentationRich(presentation, path, options, formatOptions, resources, rich, result, token);
        } else if (document is OdgDocument drawing) {
            ProjectDrawingRich(drawing, path, resources, rich, result, token);
        } else {
            rich.Retain(result.Blocks);
            if (document is OdsDocument spreadsheet) ProjectSheetLinks(spreadsheet, path, formatOptions, resources, token);
        }
        result.Blocks = rich.Blocks;
        foreach (OfficeDocumentPage page in result.Pages) page.Blocks = result.Blocks.Where(block =>
            page.Location.Slide.HasValue ? block.Location.Slide == page.Location.Slide :
            page.Location.PageNumber.HasValue ? block.Location.PageNumber == page.Location.PageNumber : block.Location.Sheet == page.Location.Sheet).ToArray();
        resources.Complete();
        DocumentReaderEngine.EnrichDocumentResult(result, Array.Empty<string>(), result.Blocks, result.Tables,
            result.Links, result.Visuals, result.Pages);
        if (options.Inspection != null) return OpenDocumentInspectionProjection.Apply(document, path, options, formatOptions, result, token);
        return result;
    }

}
