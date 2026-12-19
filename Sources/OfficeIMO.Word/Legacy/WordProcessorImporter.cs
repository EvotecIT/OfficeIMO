using System.Collections.ObjectModel;
using System.Globalization;
using System.Text;
using OfficeIMO.Legacy;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Legacy;

// Reads WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write and Word for DOS documents without
// executing source content. WordDocument.Load routes these sources here; readers and tests use the richer result.
internal static partial class WordProcessorImporter {
    private static readonly ILegacyWordAdapter[] Adapters = {
        new WordPerfectAdapter(),
        new WordStarAdapter(),
        new AmiProAdapter(),
        new LotusWordProAdapter(),
        new MicrosoftWorksWordAdapter(),
        new MicrosoftWriteAdapter(),
        new WordForDosAdapter()
    };

    internal static WordProcessorDetection Detect(string path, WordProcessorImportOptions? options = null, CancellationToken cancellationToken = default) {
        WordProcessorImportOptions effective = Prepare(options, path);
        byte[] data = OfficeLegacyImportBuffer.ReadAll(path, effective.Limits, cancellationToken);
        return Detect(data, effective, cancellationToken);
    }

    internal static WordProcessorDetection Detect(Stream stream, WordProcessorImportOptions? options = null, CancellationToken cancellationToken = default) {
        WordProcessorImportOptions effective = Prepare(options, options?.SourceName);
        byte[] data = OfficeLegacyImportBuffer.ReadAll(stream, effective.Limits, cancellationToken);
        return Detect(data, effective, cancellationToken);
    }

    internal static WordProcessorDetection Detect(byte[] data, WordProcessorImportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        WordProcessorImportOptions effective = Prepare(options, options?.SourceName);
        if (data.Length > effective.Limits.MaxInputBytes) throw new OfficeLimitExceededException("legacy-import", "MaxInputBytes", effective.Limits.MaxInputBytes, message: "Legacy word input exceeds the configured byte limit.");
        cancellationToken.ThrowIfCancellationRequested();
        return SelectAdapter(data, effective, cancellationToken).Detection;
    }

    internal static WordProcessorImportResult Import(string path, WordProcessorImportOptions? options = null, CancellationToken cancellationToken = default) {
        WordProcessorImportOptions effective = Prepare(options, path);
        byte[] data = OfficeLegacyImportBuffer.ReadAll(path, effective.Limits, cancellationToken);
        return Import(data, effective, cancellationToken);
    }

    internal static WordProcessorImportResult Import(Stream stream, WordProcessorImportOptions? options = null, CancellationToken cancellationToken = default) {
        WordProcessorImportOptions effective = Prepare(options, options?.SourceName);
        byte[] data = OfficeLegacyImportBuffer.ReadAll(stream, effective.Limits, cancellationToken);
        return Import(data, effective, cancellationToken);
    }

    internal static WordProcessorImportResult Import(byte[] data, WordProcessorImportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        WordProcessorImportOptions effective = Prepare(options, options?.SourceName);
        if (data.Length > effective.Limits.MaxInputBytes) throw new OfficeLimitExceededException("legacy-import", "MaxInputBytes", effective.Limits.MaxInputBytes, message: "Legacy word input exceeds the configured byte limit.");
        (ILegacyWordAdapter adapter, WordProcessorDetection detection) = SelectAdapter(data, effective, cancellationToken);
        LegacyWordModel model = adapter.Parse(data, effective.Limits, cancellationToken);
        if (effective.RequireStructured && model.Quality != LegacyImportQuality.Structured) {
            throw new InvalidDataException($"The {detection.ProfileId} adapter produced salvage quality while structured import was required.");
        }

        string text = BuildPlainText(model, effective.Limits, cancellationToken);
        ValidateProjectedRunningStories(model, effective.Limits, text.Length, cancellationToken);
        int blockCount = Sections(model).Sum(section => section.Blocks.Sum(block => block is LegacyWordTable table ?
            1 + table.Rows.Sum(row => row.Cells.Sum(cell => cell.Paragraphs.Count)) : 1));
        var report = new LegacyImportReport(detection.ProfileId, model.Quality, model.Findings, model.InertContent, blockCount + model.Styles.Count + model.Notes.Count + model.Resources.Count);
        var metadata = new ReadOnlyDictionary<string, string>(new Dictionary<string, string>(model.Metadata, StringComparer.OrdinalIgnoreCase));
        var content = new WordProcessorContent(model);
        WordDocument? document = null;
        try {
            document = Project(model, cancellationToken);
            return new WordProcessorImportResult(document, detection, report, text, metadata, content);
        } catch {
            document?.Dispose();
            throw;
        }
    }

    // WordDocument.Load calls this for input that is not a Word package, Word XML or binary DOC. Returns null when no
    // legacy word-processor profile matches, so the load keeps its own diagnostics for unrecognized input.
    internal static WordProcessorImportResult? TryImport(byte[] data, WordProcessorImportOptions? options, string? sourceName,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(data);
        WordProcessorImportOptions effective = Prepare(options, sourceName);
        if (!effective.FormatHint.HasValue && !Adapters.Any(adapter =>
                adapter.Probe(data, effective.SourceName, effective.Limits, cancellationToken, out _) >= 50)) {
            return null;
        }
        return Import(data, effective, cancellationToken);
    }

    private static string BuildPlainText(LegacyWordModel model, LegacyImportLimits limits, CancellationToken cancellationToken) {
        var text = new StringBuilder(Math.Min(limits.MaxTextCharacters, 4096));
        bool hasEntry = false;
        foreach (LegacyWordSection section in Sections(model)) {
            foreach (LegacyWordBlock block in section.Blocks) {
                cancellationToken.ThrowIfCancellationRequested();
                if (block is LegacyWordParagraph paragraph) AppendPlainTextEntry(text, paragraph.Text, ref hasEntry, limits.MaxTextCharacters);
                else if (block is LegacyWordTable table) {
                    foreach (LegacyWordTableRow row in table.Rows) {
                        cancellationToken.ThrowIfCancellationRequested();
                        foreach (LegacyWordTableCell cell in row.Cells) {
                            foreach (LegacyWordParagraph cellParagraph in cell.Paragraphs)
                                AppendPlainTextEntry(text, cellParagraph.Text, ref hasEntry, limits.MaxTextCharacters);
                        }
                    }
                }
            }
        }
        foreach (LegacyWordNote note in model.Notes) {
            cancellationToken.ThrowIfCancellationRequested();
            AppendPlainTextEntry(text, "[" + note.Kind + "] " + note.Text, ref hasEntry, limits.MaxTextCharacters);
        }
        return text.ToString();
    }

    private static void AppendPlainTextEntry(StringBuilder target, string value, ref bool hasEntry, int maxCharacters) {
        int separatorLength = hasEntry ? 1 : 0;
        if (value.Length > maxCharacters - target.Length - separatorLength) {
            throw new OfficeLimitExceededException("legacy-import", "MaxTextCharacters", maxCharacters, message: "Legacy word plain-text projection exceeds the configured character limit.");
        }
        if (hasEntry) target.Append('\n');
        target.Append(value);
        hasEntry = true;
    }

    private static WordDocument Project(LegacyWordModel model, CancellationToken cancellationToken) {
        WordDocument document = WordDocument.Create();
        try {
            var styleIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var usedStyleIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            OfficeXmlNode existingStyles = StylesRoot(document);
            foreach (OfficeXmlNode style in existingStyles.Children(W, "style")) {
                string? styleId = style.WAttr("styleId");
                if (!string.IsNullOrWhiteSpace(styleId)) usedStyleIds.Add(styleId!);
            }
            var recoveredStyles = new Dictionary<string, LegacyWordStyle>(StringComparer.OrdinalIgnoreCase);
            foreach (LegacyWordStyle sourceStyle in model.Styles) {
                cancellationToken.ThrowIfCancellationRequested();
                string styleId = GetOrCreateLegacyStyleId(sourceStyle.Name, styleIds, usedStyleIds);
                recoveredStyles[sourceStyle.Name] = sourceStyle;
                EnsureLegacyParagraphStyle(document, styleId, sourceStyle.Name, sourceStyle);
            }
            ProjectSections(model, document, styleIds, usedStyleIds, recoveredStyles, cancellationToken);
            foreach (LegacyWordNote note in model.Notes) {
                cancellationToken.ThrowIfCancellationRequested();
                if (note.IsAnchored) continue;
                WordParagraph paragraph = document.AddParagraph("[Recovered " + note.Kind + "] " + note.Text);
                paragraph.AddComment(note.Kind + " recovered without its original source anchor.", "Legacy source", "LS");
            }
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    private static void ProjectParagraph(LegacyWordParagraph source, WordParagraph paragraph, WordDocument document,
        IDictionary<string, string> styleIds, ISet<string> usedStyleIds, IReadOnlyDictionary<string, LegacyWordStyle> recoveredStyles,
        CancellationToken cancellationToken, LegacyWordModel model) {
        LegacyWordStyle? recoveredStyle = null;
        if (!string.IsNullOrWhiteSpace(source.StyleName)) {
            recoveredStyles.TryGetValue(source.StyleName!, out recoveredStyle);
        }
        int runIndex = 0;
        foreach (LegacyWordRun sourceRun in source.Runs) {
            if ((runIndex++ & 0xFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (sourceRun.NoteIndex.HasValue) ProjectNote(model, sourceRun.NoteIndex.Value, paragraph, document, styleIds, usedStyleIds, recoveredStyles, cancellationToken);
            else if (sourceRun.Image != null) {
                using var stream = new MemoryStream(sourceRun.Image.PngBytes, writable: false);
                paragraph.AddText(string.Empty).AddImage(stream, OfficeLength.Points(sourceRun.Image.WidthPoints), OfficeLength.Points(sourceRun.Image.HeightPoints), new WordImageOptions { FileName = "recovered.png" });
            }
            else ProjectRun(sourceRun, paragraph, recoveredStyle, document, cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (source.Alignment.HasValue) paragraph.SetAlignment(source.Alignment.Value);
        paragraph.PageBreakBefore = source.PageBreakBefore;
        paragraph.KeepWithNext = source.KeepWithNext;
        paragraph.KeepLinesTogether = source.KeepLinesTogether;
        paragraph.LineSpacing = source.LineSpacingPoints.HasValue
            ? OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(source.LineSpacingPoints.Value)) : null;
        if ((source.SpacingBeforePoints) is { } wordLength11132) { paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Points(wordLength11132); }
        if ((source.SpacingAfterPoints) is { } wordLength11203) { paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Points(wordLength11203); }
        if (!string.IsNullOrWhiteSpace(source.StyleName)) {
            string styleId = GetOrCreateLegacyStyleId(source.StyleName!, styleIds, usedStyleIds);
            paragraph.SetStyleId(styleId);
            EnsureLegacyParagraphStyle(document, styleId, source.StyleName!, recoveredStyle);
        }
    }

    private static void ProjectRun(
        LegacyWordRun sourceRun,
        WordParagraph paragraph,
        LegacyWordStyle? recoveredStyle,
        WordDocument document,
        CancellationToken cancellationToken) {
        string normalized = sourceRun.Text.Replace("\r\n", "\n").Replace('\r', '\n');
        for (int segmentStart = 0; segmentStart <= normalized.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int segmentEnd = normalized.IndexOf('\n', segmentStart);
            if (segmentEnd < 0) segmentEnd = normalized.Length;
            if (segmentStart > 0) paragraph.AddBreak();
            int segmentLength = segmentEnd - segmentStart;
            if (segmentLength > 0 || normalized.Length == 0) {
                WordParagraph run = paragraph.AddFormattedText(
                    normalized.Substring(segmentStart, segmentLength),
                    sourceRun.Bold, sourceRun.Italic, sourceRun.Underline is { } underline ? WordTextFormattingMaps.ToOffice(underline) : null);
                if (sourceRun.Strike) run.SetStrikethrough();
                if (sourceRun.VerticalPosition.HasValue) run.SetVerticalTextAlignment(sourceRun.VerticalPosition);
                if (sourceRun.FontSizePoints.HasValue) run.FontSize = global::OfficeIMO.OfficeLength.Points(sourceRun.FontSizePoints.Value);
                if (!string.IsNullOrWhiteSpace(sourceRun.FontFamily)) run.SetFontFamily(sourceRun.FontFamily!);
                if (!string.IsNullOrWhiteSpace(sourceRun.ColorHex)) run.RunColorValue = sourceRun.ColorHex!;
                ApplyRecoveredStyleRunOverrides(run, sourceRun, recoveredStyle, document);
            }
            if (segmentEnd == normalized.Length) break;
            segmentStart = segmentEnd + 1;
        }
    }

    private static void ApplyRecoveredStyleRunOverrides(
        WordParagraph run,
        LegacyWordRun sourceRun,
        LegacyWordStyle? recoveredStyle,
        WordDocument document) {
        if (recoveredStyle == null) return;
        bool resetBold = recoveredStyle.Bold && !sourceRun.Bold;
        bool resetItalic = recoveredStyle.Italic && !sourceRun.Italic;
        bool resetUnderline = recoveredStyle.Underline.HasValue && !sourceRun.Underline.HasValue;
        bool resetFontFamily = recoveredStyle.FontFamily != null && sourceRun.FontFamily == null;
        bool resetFontSize = recoveredStyle.FontSizePoints.HasValue && !sourceRun.FontSizePoints.HasValue;
        bool resetColor = recoveredStyle.ColorHex != null && sourceRun.ColorHex == null;
        if (!resetBold && !resetItalic && !resetUnderline && !resetFontFamily && !resetFontSize && !resetColor) return;

        OfficeXmlNode properties = run.EditRunProperties();
        if (resetBold) {
            WordXmlEdits.ReplaceChild(properties, "b", WRPrView.Order, "false");
            WordXmlEdits.ReplaceChild(properties, "bCs", WRPrView.Order, "false");
        }
        if (resetItalic) {
            WordXmlEdits.ReplaceChild(properties, "i", WRPrView.Order, "false");
            WordXmlEdits.ReplaceChild(properties, "iCs", WRPrView.Order, "false");
        }
        if (resetUnderline) WordXmlEdits.ReplaceChild(properties, "u", WRPrView.Order, "none");

        if (resetFontFamily || resetFontSize) {
            OfficeXmlNode defaults = StylesRoot(document).WChild("docDefaults").WChild("rPrDefault").WChild("rPr");
            if (resetFontFamily) {
                if (!CopyDefault("rFonts")) {
                    OfficeXmlNode fonts = WordXmlEdits.ReplaceChild(properties, "rFonts", WRPrView.Order);
                    fonts.SetAttribute(W, "asciiTheme", "minorHAnsi");
                    fonts.SetAttribute(W, "hAnsiTheme", "minorHAnsi");
                    fonts.SetAttribute(W, "eastAsiaTheme", "minorHAnsi");
                    fonts.SetAttribute(W, "cstheme", "minorBidi");
                }
            }
            if (resetFontSize) {
                if (!CopyDefault("sz")) WordXmlEdits.ReplaceChild(properties, "sz", WRPrView.Order, "22");
                if (!CopyDefault("szCs")) WordXmlEdits.ReplaceChild(properties, "szCs", WRPrView.Order, "22");
            }

            bool CopyDefault(string name) {
                OfficeXmlNode source = defaults.WChild(name);
                if (source.IsNone) return false;
                OfficeXmlNode placeholder = WordXmlEdits.ReplaceChild(properties, name, WRPrView.Order);
                properties.InsertBefore(source.Clone(), placeholder);
                placeholder.Remove();
                return true;
            }
        }
        if (resetColor) WordXmlEdits.ReplaceChild(properties, "color", WRPrView.Order, "auto");
    }

    private static string GetOrCreateLegacyStyleId(string styleName, IDictionary<string, string> styleIds, ISet<string> usedStyleIds) {
        if (styleIds.TryGetValue(styleName, out string? existing)) return existing;
        var identifier = new StringBuilder("Legacy");
        foreach (char value in styleName) {
            if (identifier.Length >= 56) break;
            if ((value >= 'A' && value <= 'Z') || (value >= 'a' && value <= 'z') || (value >= '0' && value <= '9')) identifier.Append(value);
        }
        if (identifier.Length == 6) identifier.Append("Style");
        string basis = identifier.ToString();
        string candidate = basis;
        for (int suffix = 2; !usedStyleIds.Add(candidate); suffix++) candidate = basis + suffix.ToString(CultureInfo.InvariantCulture);
        styleIds.Add(styleName, candidate);
        return candidate;
    }

    private static OfficeXmlNode StylesRoot(WordDocument document) =>
        WordPackageView.For(document).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default;

    private static void EnsureLegacyParagraphStyle(WordDocument document, string styleId, string styleName, LegacyWordStyle? recoveredStyle) {
        OfficeXmlNode styles = StylesRoot(document);
        if (styles.IsNone) throw new InvalidDataException("The projected Word document has no style definitions part.");
        if (styles.WElements("style").Any(style => string.Equals(style.WAttr("styleId"), styleId, StringComparison.OrdinalIgnoreCase))) return;

        OfficeXmlNode projected = styles.CreateElement(W, "style");
        projected.SetAttribute(W, "type", "paragraph");
        projected.SetAttribute(W, "styleId", styleId);
        projected.SetAttribute(W, "customStyle", "true");
        AppendValue(projected, "name", styleName);
        AppendValue(projected, "basedOn", "Normal");
        AppendValue(projected, "next", "Normal");
        if (recoveredStyle != null) {
            OfficeXmlNode paragraphProperties = projected.CreateElement(W, "pPr");
            if (recoveredStyle.KeepWithNext) paragraphProperties.Append(paragraphProperties.CreateElement(W, "keepNext"));
            if (recoveredStyle.KeepLinesTogether) paragraphProperties.Append(paragraphProperties.CreateElement(W, "keepLines"));
            if (recoveredStyle.PageBreakBefore) paragraphProperties.Append(paragraphProperties.CreateElement(W, "pageBreakBefore"));
            if (recoveredStyle.LineSpacingPoints.HasValue || recoveredStyle.SpacingBeforePoints.HasValue || recoveredStyle.SpacingAfterPoints.HasValue) {
                OfficeXmlNode spacing = paragraphProperties.Append(paragraphProperties.CreateElement(W, "spacing"));
                spacing.SetAttribute(W, "line", ToTwips(recoveredStyle.LineSpacingPoints));
                spacing.SetAttribute(W, "before", ToTwips(recoveredStyle.SpacingBeforePoints));
                spacing.SetAttribute(W, "after", ToTwips(recoveredStyle.SpacingAfterPoints));
            }
            if (recoveredStyle.Alignment.HasValue) AppendValue(paragraphProperties, "jc", AlignmentToken(recoveredStyle.Alignment.Value));
            if (!paragraphProperties.FirstChild.IsNone) projected.Append(paragraphProperties);

            OfficeXmlNode runProperties = projected.Append(projected.CreateElement(W, "rPr"));
            if (!string.IsNullOrWhiteSpace(recoveredStyle.FontFamily)) {
                OfficeXmlNode fonts = runProperties.Append(runProperties.CreateElement(W, "rFonts"));
                fonts.SetAttribute(W, "ascii", recoveredStyle.FontFamily);
                fonts.SetAttribute(W, "hAnsi", recoveredStyle.FontFamily);
                fonts.SetAttribute(W, "eastAsia", recoveredStyle.FontFamily);
                fonts.SetAttribute(W, "cs", recoveredStyle.FontFamily);
            }
            AppendValue(runProperties, "b", recoveredStyle.Bold ? "true" : "false");
            AppendValue(runProperties, "i", recoveredStyle.Italic ? "true" : "false");
            if (!string.IsNullOrWhiteSpace(recoveredStyle.ColorHex)) AppendValue(runProperties, "color", recoveredStyle.ColorHex!);
            if (recoveredStyle.FontSizePoints.HasValue) {
                string halfPoints = Math.Round(recoveredStyle.FontSizePoints.Value * 2d, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture);
                AppendValue(runProperties, "sz", halfPoints);
                AppendValue(runProperties, "szCs", halfPoints);
            }
            if (recoveredStyle.Underline.HasValue) AppendValue(runProperties, "u", UnderlineToken(recoveredStyle.Underline.Value));
        }
        OfficeXmlNode last = styles.LastChild;
        styles.InsertBefore(projected, last.LocalName == "extLst" ? last : default);
        document._ownedModel?.MarkChanged();

        static void AppendValue(OfficeXmlNode parent, string name, string value) {
            OfficeXmlNode node = parent.Append(parent.CreateElement(W, name));
            node.SetAttribute(W, "val", value);
        }
    }

    private static string? ToTwips(double? points) => points.HasValue
        ? Math.Round(points.Value * 20d, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture)
        : null;

    private static string UnderlineToken(WordUnderlineStyle value) => value switch {
        WordUnderlineStyle.Double => "double",
        WordUnderlineStyle.Words => "words",
        WordUnderlineStyle.Single => "single",
        _ => throw new InvalidDataException($"Recovered underline style {value} is outside the DOCX projection profile.")
    };

    private static string AlignmentToken(WordParagraphAlignment value) => value switch {
        WordParagraphAlignment.Center => "center",
        WordParagraphAlignment.Right => "right",
        WordParagraphAlignment.Both => "both",
        WordParagraphAlignment.Left => "left",
        _ => throw new InvalidDataException($"Recovered paragraph alignment {value} is outside the DOCX projection profile.")
    };

    private static (ILegacyWordAdapter Adapter, WordProcessorDetection Detection) SelectAdapter(byte[] data, WordProcessorImportOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FormatHint.HasValue) {
            ILegacyWordAdapter hinted = Adapters.Single(adapter => adapter.Format == options.FormatHint.Value);
            int confidence = hinted.Probe(data, options.SourceName, options.Limits, cancellationToken, out string evidence);
            return (hinted, new WordProcessorDetection(hinted.Format, hinted.GetProfileId(data, options.Limits, cancellationToken), Math.Max(1, confidence),
                confidence == 0 ? "Explicit caller format hint." : evidence + " Explicit caller format hint confirmed the family."));
        }

        ILegacyWordAdapter? selected = null;
        string selectedReason = string.Empty;
        int selectedConfidence = 0;
        foreach (ILegacyWordAdapter adapter in Adapters) {
            cancellationToken.ThrowIfCancellationRequested();
            int confidence = adapter.Probe(data, options.SourceName, options.Limits, cancellationToken, out string reason);
            if (confidence > selectedConfidence) {
                selected = adapter;
                selectedConfidence = confidence;
                selectedReason = reason;
            }
        }
        if (selected == null || selectedConfidence < 50) {
            throw new InvalidDataException("The source does not match a supported bounded legacy-word profile. Supply FormatHint only when the family is known.");
        }
        return (selected, new WordProcessorDetection(selected.Format, selected.GetProfileId(data, options.Limits, cancellationToken), selectedConfidence, selectedReason));
    }

    private static WordProcessorImportOptions Prepare(WordProcessorImportOptions? source, string? fallbackName) {
        var options = new WordProcessorImportOptions {
            MaxInputBytes = source?.MaxInputBytes ?? LegacyImportLimits.DefaultMaxInputBytes,
            Limits = (source?.Limits ?? new LegacyImportLimits()).Clone(),
            FormatHint = source?.FormatHint,
            SourceName = string.IsNullOrWhiteSpace(source?.SourceName) ? fallbackName : source!.SourceName,
            RequireStructured = source?.RequireStructured ?? false
        };
        ArgumentOutOfRangeException.ThrowIfLessThan(options.MaxInputBytes, 1);
        options.Limits.MaxInputBytes = options.MaxInputBytes;
        options.Limits.Validate();
        return options;
    }
}
