using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    // The rich result keeps these two as native blocks with their own location.
    private const string NotesKind = "notes";
    private const string HeadersKind = "headers-footers";

    private static IEnumerable<ReaderChunk> ReadTextOutsideParagraphs(OdtDocument document, string sourceName, int blockIndex,
        ReaderOptions options, ProjectionBudget budget, CancellationToken token) {
        var lines = new List<string>();
        var notes = new List<string>();
        foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadTextStory(document, document.TextBody, token))
            (item.Kind == OdfOutsideTextKind.Note ? notes : lines).Add(BuildLine(item, budget));
        var headers = new List<string>();
        foreach (XElement story in document.HeaderFooters.Where(static story => story.IsDisplayed).Select(static story => story.Element))
            AddHeaderFooter(document, story, headers, budget, token);

        if (lines.Count > 0) yield return Build(lines, "document-text");
        if (notes.Count > 0) yield return Build(notes, NotesKind);
        if (headers.Count > 0) yield return Build(headers, HeadersKind);

        ReaderChunk Build(List<string> source, string kind) => BuildLinesChunk(source, "text", blockIndex++, options,
            new ReaderLocation { Path = sourceName, SourceBlockKind = kind });
    }

    private static ReaderChunk? ReadTextOutsideCells(OdsDocument document, OdsSheet sheet, OdsUsedRange? selected, HashSet<XElement> readMasters,
        string sourceName, int blockIndex, ReaderOptions options, ProjectionBudget budget, CancellationToken token) {
        var lines = new List<string>();
        foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadSheet(document, sheet.Element, token)) {
            if (selected is OdsUsedRange range && (item.Row < range.FirstRow || item.Row > range.LastRow ||
                item.Column < range.FirstColumn || item.Column > range.LastColumn)) continue;
            lines.Add(BuildLine(item, budget));
        }
        // Sheets usually share one master page, whose header and footer are read once.
        if (!selected.HasValue && OdfTextOutsideBlocks.FindMasterPage(document, sheet.Element) is XElement master && readMasters.Add(master))
            foreach (XElement story in master.Elements().Where(static story => IsHeaderFooter(story) &&
                OdfBoolean.ReadCompatible((string?)story.Attribute(OdfNamespaces.Style + "display"), true)))
                AddHeaderFooter(document, story, lines, budget, token);
        return lines.Count == 0 ? null : BuildLinesChunk(lines, "sheet-text", blockIndex, options,
            new ReaderLocation { Path = sourceName, SourceBlockKind = "sheet-text", Sheet = sheet.Name });
    }

    /// <summary>Reads the text of a slide or page in drawing order, with the footer and master text it is the first to use.</summary>
    private static void ReadDrawingPageText(OdfDocument document, XElement page, XElement? master, ICollection<XElement> readTables,
        HashSet<XElement> readShared, List<string> lines, ProjectionBudget budget, CancellationToken token) {
        foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadDrawingPage(document, page, readTables, token)) lines.Add(BuildLine(item, budget));
        foreach ((XElement value, string text) in ReadDeclarations(page))
            if (readShared.Add(value)) lines.Add(budget.Read(text));
        if (master != null && readShared.Add(master))
            foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadDrawingPage(document, master, Array.Empty<XElement>(), token))
                lines.Add(budget.Read("Master " + (item.Label == null ? "text" : item.Label.ToLowerInvariant()) + ": " + item.Text));
    }

    /// <summary>The header, footer and date that a slide takes from the declarations of the presentation.</summary>
    private static IEnumerable<(XElement Source, string Text)> ReadDeclarations(XElement page) {
        foreach ((string label, string reference, string declaration) in new[] {
            ("Header", "use-header-name", "header-decl"), ("Footer", "use-footer-name", "footer-decl"), ("Date", "use-date-time-name", "date-time-decl") }) {
            string? name = (string?)page.Attribute(OdfNamespaces.Presentation + reference);
            XElement? value = name == null ? null : page.Parent?.Elements(OdfNamespaces.Presentation + declaration)
                .FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Presentation + "name") == name);
            if (value != null && !string.IsNullOrWhiteSpace(value.Value)) yield return (value, label + ": " + value.Value.Trim());
        }
    }

    private static bool IsHeaderFooter(XElement element) => element.Name.Namespace == OdfNamespaces.Style &&
        element.Name.LocalName is "header" or "footer" or "header-first" or "footer-first" or "header-left" or "footer-left";

    private static void AddHeaderFooter(OdfDocument document, XElement story, List<string> lines, ProjectionBudget budget, CancellationToken token) {
        // A page number or sheet name on its own says nothing about the document.
        if (!story.DescendantNodes().OfType<XText>().Any(text => text.Value.Any(char.IsLetterOrDigit) &&
            !text.Ancestors().TakeWhile(ancestor => ancestor != story).Any(static ancestor => OdfTextField.IsField(ancestor.Name)))) return;
        string label = story.Name.LocalName switch {
            "header-first" => "First page header",
            "footer-first" => "First page footer",
            "header-left" => "Left page header",
            "footer-left" => "Left page footer",
            "footer" => "Footer",
            _ => "Header"
        };
        foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadAll(document, story, label, token)) {
            string line = BuildLine(item, budget);
            if (!lines.Contains(line)) lines.Add(line);
        }
    }

    private static string BuildLine(OdfOutsideText item, ProjectionBudget budget) =>
        budget.Read(item.Label == null ? item.Text : item.Label + ": " + item.Text);

    private static ReaderChunk BuildLinesChunk(List<string> lines, string id, int blockIndex, ReaderOptions options, ReaderLocation location) {
        location.BlockIndex = location.SourceBlockIndex = blockIndex;
        return new ReaderChunk {
            Id = BuildId(location.Path!, id, blockIndex), Kind = ReaderInputKind.OpenDocument, Location = location,
            Text = string.Join(Environment.NewLine, lines),
            Markdown = options.Projection == ReaderProjection.TextAndMetadata ? null
                : string.Join(Environment.NewLine, lines.Select(static line => "- " + line.Replace("\n", "\n  ")))
        };
    }
}
