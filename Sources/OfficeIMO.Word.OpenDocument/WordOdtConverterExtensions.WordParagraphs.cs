using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static void CopyParagraph(WordParagraphInfo source, OdtParagraph target,
        OdtExportContext context,
        ref int hyperlinks, ref int images, ref int unsupportedImages,
        ref int bookmarks, NoteMappingStats notes) {
        bool wrote = false;
        OdtParagraph first = target;
        context.Styles.Write(source, target);
        IReadOnlyDictionary<int, WordComplexField> complexFields = FindComplexFields(source);
        WordInlineFieldInfo[] fields = source.InlineFields.OrderBy(field => field.RunIndex).ToArray();
        int fieldIndex = 0;
        for (int runIndex = 0; runIndex <= source.Runs.Count; runIndex++) {
            while (fieldIndex < fields.Length && fields[fieldIndex].RunIndex == runIndex) {
                WordInlineFieldInfo field = fields[fieldIndex++];
                if (field.IsHiddenInstructionContent) continue;
                if (TryMapWordField(field, out OdtFieldKind kind, out string? format)) {
                    AddField(target, kind, format, field.ResultText, field.IsLocked, field.ResultRuns.FirstOrDefault(), context);
                    if (HasMixedFormatting(field.ResultRuns)) context.MixedFieldResults++;
                    wrote = true;
                } else if (field.ResultRuns.Count > 0 && string.Concat(field.ResultRuns.Select(run => run.Text)) == field.ResultText) {
                    foreach (WordRunInfo result in field.ResultRuns) AppendText(result, result.Text, target, context, ref hyperlinks, ref wrote);
                } else if (field.ResultText.Length > 0) {
                    if (!string.IsNullOrWhiteSpace(field.HyperlinkUri) || !string.IsNullOrWhiteSpace(field.HyperlinkAnchor)) {
                        target.AddHyperlink(field.ResultText, field.HyperlinkUri ?? "#" + field.HyperlinkAnchor);
                        hyperlinks++;
                    } else target.AddText(field.ResultText);
                    wrote = true;
                }
            }
            if (runIndex == source.Runs.Count) break;
            WordRunInfo run = source.Runs[runIndex];
            if (complexFields.TryGetValue(runIndex, out WordComplexField? complex)) {
                // One field stands for all runs of its result.
                if (complex.Run != runIndex) {
                    if (complex.Runs[complex.Runs.Count - 1] == runIndex && HasMixedFormatting(complex.Runs.Select(index => source.Runs[index]))) context.MixedFieldResults++;
                } else AddField(target, complex.Kind, complex.Format, complex.Text, complex.IsLocked, run, context);
                wrote = true;
                continue;
            }
            int start = 0;
            int imageIndex = 0;
            if (run.NonTextBreaks != null) {
                foreach (var boundary in run.NonTextBreaks.OrderBy(item => item.Key)) {
                    AppendRunSegment(run, ref start, boundary.Key, ref imageIndex, target, context, ref hyperlinks, ref images, ref unsupportedImages, ref wrote);
                    if (boundary.Value == WordBreakType.Page) {
                        if (target.InlineNodes.Count > 0 || target.PageBreakBefore) {
                            target = target.InsertParagraphAfter();
                            context.Styles.Write(source, target);
                            target.EnsureStyle().BreakBefore = "page";
                        } else {
                            target.PageBreakBefore = true;
                        }
                    } else AppendText(run, "\n", target, context, ref hyperlinks, ref wrote);
                    start = boundary.Key + 1;
                }
            }
            AppendRunSegment(run, ref start, run.Text.Length, ref imageIndex, target, context, ref hyperlinks, ref images, ref unsupportedImages, ref wrote);
            CopyChartsAndComments(run, target, context, ref wrote);
            CopyWordNotes(run, target, notes);
        }
        if (!wrote && source.Text.Length > 0 && source.Runs.All(run => run.NonTextBreaks == null)) target.Text = source.Text;
        if (!string.IsNullOrWhiteSpace(source.BookmarkName)) { first.AddBookmark(source.BookmarkName!); bookmarks++; }
    }

    private static void AppendRunSegment(WordRunInfo run, ref int start, int end, ref int imageIndex,
        OdtParagraph target, OdtExportContext context,
        ref int hyperlinks, ref int images, ref int unsupportedImages, ref bool wrote) {
        while (imageIndex < run.PositionedImages.Count && run.PositionedImages[imageIndex].Offset <= end) {
            WordPositionedImageSnapshot positioned = run.PositionedImages[imageIndex++];
            AppendText(run, run.Text.Substring(start, positioned.Offset - start), target, context, ref hyperlinks, ref wrote);
            start = positioned.Offset;
            WordInlineImageInfo image = positioned.Image;
            if (context.Options.IncludeImages && image.Bytes is { Length: > 0 } bytes) {
                try {
                    string fileName = image.FileName ?? "image.png";
                    if (!OdfImagePayloadValidator.TryResolvePreservedFileName(
                        bytes,
                        fileName,
                        out string storedFileName,
                        context.ImageBudget)) {
                        throw new NotSupportedException("The Word image payload is incomplete or unsupported.");
                    }
                    OdtImage picture = target.AddImage(bytes, image.Width ?? OfficeIMO.OfficeLength.Points(72D), image.Height ?? OfficeIMO.OfficeLength.Points(72D), new OdtImageOptions { FileName = storedFileName, Anchor = image.IsInline ? OdtImageAnchor.Inline : OdtImageAnchor.Paragraph });
                    if (!image.IsInline && image.Source is { } floating) WriteImageLayout(floating, picture, context);
                    Describe(picture, image.AltTextTitle, image.AltText);
                    images++;
                    wrote = true;
                } catch (NotSupportedException) {
                    unsupportedImages++;
                }
            }
        }
        AppendText(run, run.Text.Substring(start, end - start), target, context, ref hyperlinks, ref wrote);
        start = end;
    }

    private static void AppendText(WordRunInfo run, string text, OdtParagraph target, OdtExportContext context, ref int hyperlinks, ref bool wrote) {
        if (text.Length == 0) return;
        if (run.IsHyperlink && (!string.IsNullOrWhiteSpace(run.HyperlinkUri) || !string.IsNullOrWhiteSpace(run.HyperlinkAnchor))) {
            OdtHyperlink link = target.AddHyperlink(text, run.HyperlinkUri ?? "#" + run.HyperlinkAnchor);
            if (OdtStyleWriter.HasFormatting(run)) {
                OdfStyle style = link.EnsureStyle();
                context.Styles.Write(run, style);
                // Word reads the formatting of a link from the text inside it.
                XElement element = link.Element, inner = new(OdfNamespaces.Text + "span", new XAttribute(OdfNamespaces.Text + "style-name", style.Name), element.Nodes());
                element.ReplaceNodes(inner);
            } else {
                // A style of its own keeps a plain link, as in a table of contents, from being shown blue and underlined.
                link.EnsureStyle();
            }
            hyperlinks++;
        } else {
            OdtSpan span = target.AddRun(text);
            if (OdtStyleWriter.HasFormatting(run)) context.Styles.Write(run, span.EnsureStyle());
        }
        wrote = true;
    }
}
