using OfficeIMO.Drawing;
using OfficeIMO.Yaml;
using PdfCore = OfficeIMO.Pdf;
using PdfTextRun = OfficeIMO.Pdf.PdfTextRun;
using OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

// First-party Markdown to PDF conversion helpers.
public static partial class MarkdownPdfConverterExtensions {
    private static void RenderFrontMatter(PdfCore.PdfDocument pdf, FrontMatterBlock frontMatter, MarkdownDocument document, MarkdownPdfExportOptions options, MarkdownPdfStyle visualTheme) {
        if (frontMatter.Entries.Count == 0) {
            return;
        }

        switch (options.FrontMatterRenderMode) {
            case MarkdownPdfFrontMatterRenderMode.Hidden:
                return;
            case MarkdownPdfFrontMatterRenderMode.DocumentHeader:
                if (RenderFrontMatterDocumentHeader(pdf, frontMatter, document, options, visualTheme)) {
                    return;
                }

                break;
            case MarkdownPdfFrontMatterRenderMode.Table:
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(options.FrontMatterRenderMode), options.FrontMatterRenderMode, "Unsupported Markdown PDF front matter render mode.");
        }

        RenderFrontMatterTable(pdf, frontMatter, visualTheme);
    }

    private static bool RenderFrontMatterDocumentHeader(PdfCore.PdfDocument pdf, FrontMatterBlock frontMatter, MarkdownDocument document, MarkdownPdfExportOptions options, MarkdownPdfStyle visualTheme) {
        string? title = GetFrontMatterMetadata(frontMatter, "title");
        if (title == null) {
            return false;
        }

        string? anchor = FindMatchingFirstHeadingAnchor(document, title);
        if (!string.IsNullOrWhiteSpace(anchor)) {
            options.Anchors?.RegisterNamed(pdf, anchor!);
        }

        OfficeTheme? source = visualTheme.SourceTheme;
        var titleStyle = new PdfCore.PdfHeadingStyle {
            FontSize = visualTheme.DocumentHeaderTitleFontSizeSnapshot,
            LineHeight = 1.12,
            SpacingBefore = source?.TextStyle.TitleSpacing.Before ?? global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = source?.TextStyle.TitleSpacing.After ?? global::OfficeIMO.OfficeLength.Points(3),
            Bold = source?.TextStyle.HeadingBold ?? true,
            Color = visualTheme.DocumentHeaderTitleColorSnapshot,
            KeepWithNext = true
        };
        if (source != null) {
            if (options.PdfOptions?.HasExplicitDefaultFont != true) PdfCore.PdfTheme.ApplyThemeHeadingFont(source, titleStyle);
            pdf.Title(title, global::OfficeIMO.OfficeAlignment.Left, visualTheme.DocumentHeaderTitleColorSnapshot, titleStyle);
        } else {
            pdf.H1(title, global::OfficeIMO.OfficeAlignment.Left, visualTheme.DocumentHeaderTitleColorSnapshot, style: titleStyle);
        }

        string? subtitle = GetFrontMatterMetadata(frontMatter, "subtitle")
            ?? GetFrontMatterMetadata(frontMatter, "description")
            ?? GetFrontMatterMetadata(frontMatter, "summary")
            ?? GetFrontMatterMetadata(frontMatter, "subject");
        if (subtitle != null) {
            pdf.Paragraph(builder => builder.AddText(subtitle).Color(visualTheme.DocumentHeaderSubtitleColorSnapshot).FontSize(visualTheme.DocumentHeaderSubtitleFontSizeSnapshot),
                color: visualTheme.DocumentHeaderSubtitleColorSnapshot,
                style: new PdfCore.PdfParagraphStyle {
                    LineHeight = source?.TextStyle.LineSpacing ?? 1.25,
                    SpacingAfter = source?.Spacing.ParagraphAfter ?? global::OfficeIMO.OfficeLength.Points(4),
                    KeepWithNext = true
                });
        }

        string? metadataLine = BuildFrontMatterMetadataLine(frontMatter);
        if (metadataLine != null) {
            pdf.Paragraph(builder => builder.AddText(metadataLine).Color(visualTheme.DocumentHeaderMetadataColorSnapshot).FontSize(visualTheme.DocumentHeaderMetadataFontSizeSnapshot),
                color: visualTheme.DocumentHeaderMetadataColorSnapshot,
                style: new PdfCore.PdfParagraphStyle {
                    LineHeight = source?.TextStyle.LineSpacing ?? 1.2,
                    SpacingAfter = source?.Spacing.ParagraphAfter ?? global::OfficeIMO.OfficeLength.Points(6),
                    KeepWithNext = true
                });
        }

        if (source == null || source.TextStyle.TitleRule.IsVisible) pdf.HR(style: new PdfCore.PdfHorizontalRuleStyle {
            Color = visualTheme.DocumentHeaderRuleColorSnapshot,
            Thickness = source?.TextStyle.TitleRule.Width ?? global::OfficeIMO.OfficeLength.Points(0.8),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(2),
            SpacingAfter = source?.Spacing.ParagraphAfter ?? global::OfficeIMO.OfficeLength.Points(12),
            KeepWithNext = false
        });
        return true;
    }

    private static void RenderFrontMatterTable(PdfCore.PdfDocument pdf, FrontMatterBlock frontMatter, MarkdownPdfStyle visualTheme) {
        var rows = new List<PdfCore.PdfKeyValueRow>();
        for (int i = 0; i < frontMatter.Entries.Count; i++) {
            AddFrontMatterRows(rows, frontMatter.Entries[i].Key, frontMatter.Entries[i].Value);
        }

        PdfCore.PdfTableStyle style = visualTheme.FrontMatterTableStyleSnapshot;
        pdf.KeyValueTable(rows, style: style, includeHeaderRow: true);
    }

    /// <summary>Lists nested mappings as dotted keys (<c>author.name</c>) so each scalar gets its own row.</summary>
    private static void AddFrontMatterRows(List<PdfCore.PdfKeyValueRow> rows, string key, YamlNode value) {
        if (((value as YamlAlias)?.Target ?? value) is YamlMapping mapping && mapping.Count > 0) {
            for (int i = 0; i < mapping.Count; i++) {
                YamlMappingEntry entry = mapping[i];
                AddFrontMatterRows(rows, key + "." + FrontMatterBlock.KeyText(entry.Key), entry.Value);
            }

            return;
        }

        rows.Add(new PdfCore.PdfKeyValueRow(key, FrontMatterBlock.FormatValue(value)));
    }

    private static string? BuildFrontMatterMetadataLine(FrontMatterBlock frontMatter) {
        var parts = new List<string>();
        AddMetadataPart(parts, GetFrontMatterMetadata(frontMatter, "author"));
        AddMetadataPart(parts, GetFrontMatterMetadata(frontMatter, "date") ?? GetFrontMatterMetadata(frontMatter, "published") ?? GetFrontMatterMetadata(frontMatter, "updated"));
        string? tags = GetFrontMatterMetadata(frontMatter, "tags") ?? GetFrontMatterMetadata(frontMatter, "keywords");
        if (tags != null) {
            AddMetadataPart(parts, "Tags: " + tags);
        }

        return parts.Count == 0 ? null : string.Join(" | ", parts);
    }

    private static void AddMetadataPart(List<string> parts, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) {
            parts.Add(value!.Trim());
        }
    }
}
