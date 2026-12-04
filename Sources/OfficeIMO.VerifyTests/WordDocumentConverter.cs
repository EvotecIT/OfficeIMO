using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml;
using OfficeIMO.Word;
using VerifyTests;
using Formatting = System.Xml.Formatting;
using Hyperlink = DocumentFormat.OpenXml.Wordprocessing.Hyperlink;

namespace OfficeIMO.VerifyTests;

/// <summary>
/// Verify file converter that snapshots a <see cref="WordDocument"/> as its package properties followed by
/// the normalized XML of every part.
/// </summary>
public static class WordDocumentConverter {
    private const string RowDelimiter = "<!--------------------------------------------------------------------------------------------------------------------->";

    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private static readonly string LastTime =
        DateTimeOffset.MaxValue.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);

    public static async Task<ConversionResult> Convert(WordDocument document, IReadOnlyDictionary<string, object> context) {
        var savedPackage = new MemoryStream();
        byte[] saved = document.ToBytes();
        savedPackage.Write(saved, 0, saved.Length);
        savedPackage.Position = 0;
        using var wordprocessingDocument = WordprocessingDocument.Open(savedPackage, true);
        NormalizeWord(wordprocessingDocument);

        var result = new StringBuilder();

        result.AppendLine(nameof(wordprocessingDocument.PackageProperties));
        result.AppendLine(RowDelimiter);
        var packageProperties = JsonSerializer.Serialize(wordprocessingDocument.PackageProperties, JsonOptions);
        result.AppendLine(packageProperties);
        result.AppendLine(RowDelimiter);

        foreach (var pair in wordprocessingDocument.Parts) {
            var partResult = await GetVerifyResult(pair);
            if (string.IsNullOrEmpty(partResult)) continue;
            result.Append(partResult);
        }

        return new ConversionResult(null, [new Target("txt", result)]);
    }

    private static async Task<string> GetVerifyResult(IdPartPair pair) {
        var result = new StringBuilder();
        var content = await GetPartContent(pair.OpenXmlPart);
        if (string.IsNullOrEmpty(content)) {
            return "";
        }

        result.AppendLine(pair.OpenXmlPart.Uri.ToString());
        result.AppendLine(RowDelimiter);
        result.AppendLine(content);
        result.AppendLine(RowDelimiter);

        foreach (var part in pair.OpenXmlPart.Parts) {
            var partResult = await GetVerifyResult(part);
            if (string.IsNullOrEmpty(partResult)) continue;
            result.Append(partResult);
        }

        return result.ToString();
    }

    private static async Task<string> GetPartContent(OpenXmlPart part) {
        if (part.RootElement != null) {
            return FormatXml(part.RootElement.OuterXml);
        }

        if (part is AlternativeFormatImportPart altPart && IsTextContent(altPart.ContentType)) {
            using var stream = altPart.GetStream();
            using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            var text = await reader.ReadToEndAsync();

            var result = new StringBuilder();
            result.AppendLine($"ContentType: {altPart.ContentType}");
            result.Append(NormalizeText(text));
            return result.ToString();
        }

        return "";
    }

    private static void NormalizeWord(WordprocessingDocument document) {
        NormalizeGeneratedPlaceholderNames(document);
        NormalizePart(document.MainDocumentPart);
        NormalizeCustomFilePropertiesPart(document.CustomFilePropertiesPart);
    }

    private static void NormalizeGeneratedPlaceholderNames(WordprocessingDocument document) {
        var names = document.MainDocumentPart?.GlossaryDocumentPart?.GlossaryDocument?
            .Descendants<DocPartName>() ?? Enumerable.Empty<DocPartName>();
        var replacements = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var name in names) {
            string? value = name.Val?.Value;
            const string prefix = "OfficeIMO_TocPlaceholder_";
            if (value == null || !value.StartsWith(prefix, StringComparison.Ordinal)
                || !Guid.TryParseExact(value.Substring(prefix.Length), "N", out _)) continue;
            if (!replacements.TryGetValue(value, out string? replacement)) {
                replacement = prefix + (replacements.Count + 1).ToString(CultureInfo.InvariantCulture);
                replacements.Add(value, replacement);
            }
            name.Val = replacement;
        }
        foreach (var reference in document.MainDocumentPart?.Document.Descendants<DocPartReference>()
                     ?? Enumerable.Empty<DocPartReference>()) {
            if (reference.Val?.Value is string value && replacements.TryGetValue(value, out string? replacement)) {
                reference.Val = replacement;
            }
        }
    }

    private static string FormatXml(string value) {
        var xDoc = new XmlDocument();
        xDoc.LoadXml(value);
        xDoc.Normalize();
        xDoc.PreserveWhitespace = true;
        RemoveRedundantGalleryNamespaces(xDoc);

        var sb = new StringBuilder();
        using var writer = new StringWriter(sb, CultureInfo.InvariantCulture);
        using var xTarget = new XmlTextWriter(writer);
        xTarget.Formatting = Formatting.Indented;
        xTarget.Indentation = 2;
        xDoc.WriteContentTo(xTarget);

        return sb.ToString();
    }

    private static void RemoveRedundantGalleryNamespaces(XmlDocument document) {
        const string xmlns = "http://www.w3.org/2000/xmlns/";
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XmlElement? body = document.DocumentElement?["body", word];
        if (body == null) return;
        foreach (XmlElement element in body.ChildNodes.OfType<XmlElement>()) {
            if (element.LocalName != "sdt" || element.NamespaceURI != word) continue;
            string? gallery = element["sdtPr", word]?["docPartObj", word]?["docPartGallery", word]?.GetAttribute("val", word);
            if (gallery is not ("Cover Pages" or "Table of Contents")) continue;
            foreach (XmlAttribute declaration in element.Attributes.Cast<XmlAttribute>().ToArray()) {
                if (declaration.NamespaceURI != xmlns) continue;
                string prefix = declaration.Prefix == "xmlns" ? declaration.LocalName : string.Empty;
                if (body.GetNamespaceOfPrefix(prefix) == declaration.Value) element.RemoveAttributeNode(declaration);
            }
        }
    }

    private static void NormalizePart(OpenXmlPart? part) {
        if (part is null) {
            return;
        }

        NormalizeRootElement(part.RootElement);

        if (part is WordprocessingCommentsPart commentsPart && commentsPart.RootElement != null) {
            foreach (var comment in commentsPart.RootElement.Descendants<Comment>()) {
                comment.Date = DateTime.MaxValue;
            }

            foreach (var paragraph in commentsPart.RootElement.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>()) {
                paragraph.ParagraphId = null;
                paragraph.TextId = null;
            }
        }

        if (part is NumberingDefinitionsPart numberingPart && numberingPart.RootElement != null) {
            var i = 1;
            foreach (var nsid in numberingPart.RootElement.Descendants<Nsid>()) {
                nsid.Val = i.ToString("X8");
                i++;
            }
        }

        foreach (var childPart in part.Parts) {
            NormalizePart(childPart.OpenXmlPart);
        }
    }

    private static void NormalizeRootElement(DocumentFormat.OpenXml.OpenXmlElement? rootElement) {
        if (rootElement is null) {
            return;
        }

        if (rootElement is Document document) {
            NormalizeDocumentReferences(document);
        } else {
            NormalizeRelationshipReferences(rootElement);
        }

        NormalizeDrawingReferences(rootElement);
        NormalizeSectionProperties(rootElement);
        NormalizeRevisionMetadata(rootElement);
        NormalizeStructuredDocumentTagIds(rootElement);
        NormalizeEmptyRunProperties(rootElement);
        NormalizeTableGrid(rootElement);
        NormalizeSettings(rootElement);
    }

    private static void NormalizeDocumentReferences(Document document) {
        NormalizeRelationshipReferences(document);

        var i = 1;
        foreach (var headerReference in document.Descendants<HeaderReference>()) {
            headerReference.Id = "R" + i.ToString("X8");
            i++;
        }

        i = 1;
        foreach (var footerReference in document.Descendants<FooterReference>()) {
            footerReference.Id = "R" + i.ToString("X8");
            i++;
        }
    }

    private static void NormalizeRelationshipReferences(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        var i = 1;
        foreach (var hyperlink in rootElement.Descendants<Hyperlink>()) {
            hyperlink.Id = "R" + i.ToString("X8");
            i++;
        }

        i = 1;
        foreach (var chartReference in rootElement.Descendants<ChartReference>()) {
            chartReference.Id = "R" + i.ToString("X8");
            i++;
        }

        i = 1;
        foreach (var altChunk in rootElement.Descendants<AltChunk>()) {
            altChunk.Id = "R" + i.ToString("X8");
            i++;
        }

        i = 1;
        foreach (var blip in rootElement.Descendants<Blip>()) {
            if (blip.Embed != null) {
                blip.Embed = "R" + i.ToString("X8");
                i++;
            }

            if (blip.Link != null) {
                blip.Link = "R" + i.ToString("X8");
                i++;
            }
        }
    }

    private static void NormalizeDrawingReferences(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        var i = 1;
        foreach (var docProperties in rootElement.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>()) {
            docProperties.Id = (UInt32Value)(uint)i;
            i++;
        }

        i = 1;
        foreach (var anchor in rootElement.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>()) {
            anchor.AnchorId = i.ToString("X8");
            anchor.EditId = "E" + i.ToString("X8");
            i++;
        }

        i = 1;
        foreach (var inline in rootElement.Descendants<Inline>()) {
            inline.AnchorId = i.ToString("X8");
            inline.EditId = "E" + i.ToString("X8");
            i++;
        }

        i = 1;
        foreach (var sdtId in rootElement.Descendants<SdtId>()) {
            sdtId.Val = new Int32Value(i);
            i++;
        }
    }

    private static void NormalizeStructuredDocumentTagIds(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        var i = 1;
        foreach (var element in rootElement
                     .Descendants()
                     .Where(x => x.LocalName == "id"
                                 && x.NamespaceUri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                                 && x.Parent?.LocalName == "sdtPr")) {
            element.SetAttribute(new OpenXmlAttribute("w", "val",
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                i.ToString(CultureInfo.InvariantCulture)));
            i++;
        }
    }

    private static void NormalizeSectionProperties(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        var i = 1;
        foreach (var sectionProperties in rootElement.Descendants<SectionProperties>()) {
            if (sectionProperties.RsidRPr != null) {
                sectionProperties.RsidRPr = "R" + i.ToString("X8");
                i++;
            }
            if (sectionProperties.RsidR != null) {
                sectionProperties.RsidR = "R" + i.ToString("X8");
                i++;
            }
            if (sectionProperties.RsidDel != null) {
                sectionProperties.RsidDel = "R" + i.ToString("X8");
                i++;
            }

            EnsureDefaultSectionLayout(sectionProperties);
        }
    }

    private static void NormalizeRevisionMetadata(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        var revisionDate = new DateTime(9999, 12, 31, 23, 59, 59, DateTimeKind.Utc);

        var i = 1;
        foreach (var inserted in rootElement.Descendants<InsertedRun>()) {
            inserted.Id = i.ToString(CultureInfo.InvariantCulture);
            inserted.Author = "Comparer";
            inserted.Date = revisionDate;
            i++;
        }

        i = 1;
        foreach (var deleted in rootElement.Descendants<DeletedRun>()) {
            deleted.Id = i.ToString(CultureInfo.InvariantCulture);
            deleted.Author = "Comparer";
            deleted.Date = revisionDate;
            i++;
        }

        i = 1;
        foreach (var change in rootElement.Descendants<RunPropertiesChange>()) {
            change.Id = i.ToString(CultureInfo.InvariantCulture);
            change.Author = "Comparer";
            change.Date = revisionDate;
            i++;
        }

        i = 1;
        foreach (var run in rootElement.Descendants<DocumentFormat.OpenXml.Wordprocessing.Run>()) {
            if (run.RsidRunAddition != null) {
                run.RsidRunAddition = "R" + i.ToString("X8");
                i++;
            }

            if (run.RsidRunDeletion != null) {
                run.RsidRunDeletion = "R" + i.ToString("X8");
                i++;
            }
        }
    }

    private static void NormalizeEmptyRunProperties(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        foreach (var runProperties in rootElement.Descendants<DocumentFormat.OpenXml.Wordprocessing.RunProperties>().ToList()) {
            if (!runProperties.HasChildren && !runProperties.GetAttributes().Any()) {
                runProperties.Remove();
            }
        }
    }

    private static void NormalizeTableGrid(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        foreach (var tableGrid in rootElement.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableGrid>()) {
            var columns = tableGrid.Elements<DocumentFormat.OpenXml.Wordprocessing.GridColumn>().ToList();
            if (columns.Count == 0) {
                continue;
            }

            var widths = columns
                .Select(static column => column.Width?.Value)
                .Where(static width => !string.IsNullOrWhiteSpace(width))
                .Distinct(StringComparer.Ordinal)
                .ToList();

            if (widths.Count == 0 && TryGetGridWidthsFromFirstRow(tableGrid, columns.Count, out var inferredWidths)) {
                for (var index = 0; index < columns.Count; index++) {
                    columns[index].Width = inferredWidths[index];
                }
                continue;
            }

            if (widths.Count == 1) {
                foreach (var column in columns) {
                    column.Width = widths[0];
                }
            }
        }
    }

    private static void NormalizeSettings(DocumentFormat.OpenXml.OpenXmlElement rootElement) {
        if (rootElement is not Settings settings) {
            return;
        }

        var updateFields = settings.Elements<UpdateFieldsOnOpen>().FirstOrDefault();
        var zoom = settings.Elements<Zoom>().FirstOrDefault();

        if (updateFields != null && zoom != null && !ReferenceEquals(updateFields.NextSibling<DocumentFormat.OpenXml.OpenXmlElement>(), zoom)) {
            updateFields.Remove();
            settings.InsertBefore(updateFields, zoom);
        }
    }

    private static void EnsureDefaultSectionLayout(SectionProperties sectionProperties) {
        var pageSize = sectionProperties.Elements<PageSize>().FirstOrDefault();
        if (pageSize == null) {
            pageSize = new PageSize {
                Width = 12240U,
                Height = 15840U,
                Code = (UInt16Value)1U
            };

            var anchor = sectionProperties.Elements<FooterReference>().Cast<DocumentFormat.OpenXml.OpenXmlElement>().LastOrDefault()
                         ?? sectionProperties.Elements<HeaderReference>().Cast<DocumentFormat.OpenXml.OpenXmlElement>().LastOrDefault();

            if (anchor != null) {
                sectionProperties.InsertAfter(pageSize, anchor);
            } else {
                sectionProperties.PrependChild(pageSize);
            }
        }

        var pageMargin = sectionProperties.Elements<PageMargin>().FirstOrDefault();
        if (pageMargin == null) {
            pageMargin = new PageMargin {
                Top = 1440,
                Right = 1440U,
                Bottom = 1440,
                Left = 1440U,
                Header = 720U,
                Footer = 720U,
                Gutter = 0U
            };

            sectionProperties.InsertAfter(pageMargin, pageSize);
        }
    }

    private static bool TryGetGridWidthsFromFirstRow(
        DocumentFormat.OpenXml.Wordprocessing.TableGrid tableGrid,
        int expectedColumns,
        out string[] widths) {
        widths = Array.Empty<string>();

        if (tableGrid.Parent is not DocumentFormat.OpenXml.Wordprocessing.Table table) {
            return false;
        }

        var firstRow = table.Elements<DocumentFormat.OpenXml.Wordprocessing.TableRow>().FirstOrDefault();
        if (firstRow == null) {
            return false;
        }

        var cellWidths = firstRow.Elements<DocumentFormat.OpenXml.Wordprocessing.TableCell>()
            .Select(static cell => cell.Elements<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>().FirstOrDefault()?.Elements<TableCellWidth>().FirstOrDefault()?.Width?.Value)
            .ToList();

        if (cellWidths.Count != expectedColumns || cellWidths.Any(string.IsNullOrWhiteSpace)) {
            return false;
        }

        widths = cellWidths.Select(static width => width!).ToArray();
        return true;
    }

    private static void NormalizeCustomFilePropertiesPart(CustomFilePropertiesPart? part) {
        var fileTime = part?.Properties?
            .Elements<CustomDocumentProperty>()
            .FirstOrDefault(x => x.VTFileTime != null);
        if (fileTime is CustomDocumentProperty property) {
            property.VTFileTime!.Text = LastTime;
        }
    }

    private static bool IsTextContent(string contentType) {
        return string.Equals(contentType, AlternativeFormatImportPartType.Html.ContentType, StringComparison.OrdinalIgnoreCase)
            || string.Equals(contentType, AlternativeFormatImportPartType.Rtf.ContentType, StringComparison.OrdinalIgnoreCase)
            || string.Equals(contentType, AlternativeFormatImportPartType.TextPlain.ContentType, StringComparison.OrdinalIgnoreCase);
    }

    private static string NormalizeText(string value) {
        return value.Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace("\r", "\n", StringComparison.Ordinal);
    }
}
