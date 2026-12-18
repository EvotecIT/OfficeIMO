using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PdfTextRun = OfficeIMO.Pdf.PdfTextRun;

namespace OfficeIMO.Markdown.Pdf;

// First-party Markdown to PDF conversion helpers.
public static partial class MarkdownPdfConverterExtensions {
    private static InlineStyle CreateInlineStyle(MarkdownPdfStyle visualTheme, AnchorContext? anchors = null) =>
        InlineStyle.Default.With(linkColor: visualTheme.LinkColorSnapshot, underlineLinks: visualTheme.UnderlineLinksSnapshot, anchors: anchors);

    private static void AppendInlines(PdfCore.PdfParagraph builder, InlineSequence sequence, InlineStyle style) {
        foreach (IMarkdownInline inline in sequence.Nodes) {
            AppendInline(builder, inline, style);
        }
    }

    private static void AppendInline(PdfCore.PdfParagraph builder, IMarkdownInline inline, InlineStyle style) {
        switch (inline) {
            case OfficeIMO.Markdown.MarkdownTextRun text:
                ApplyStyle(builder, style).AddText(text.Text);
                break;
            case BoldInline bold:
                ApplyStyle(builder, style.With(bold: true)).AddText(bold.Text);
                break;
            case ItalicInline italic:
                ApplyStyle(builder, style.With(italic: true)).AddText(italic.Text);
                break;
            case BoldItalicInline boldItalic:
                ApplyStyle(builder, style.With(bold: true, italic: true)).AddText(boldItalic.Text);
                break;
            case UnderlineInline underline:
                ApplyStyle(builder, style.With(underline: true)).AddText(underline.Text);
                break;
            case InsertedInline inserted:
                ApplyStyle(builder, style.With(underline: true)).AddText(inserted.Text);
                break;
            case SuperscriptInline superscript:
                ApplyStyle(builder, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript)).AddText(superscript.Text);
                break;
            case SubscriptInline subscript:
                ApplyStyle(builder, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Subscript)).AddText(subscript.Text);
                break;
            case StrikethroughInline strike:
                ApplyStyle(builder, style.With(strike: true)).AddText(strike.Text);
                break;
            case HighlightInline highlight:
                ApplyStyle(builder, style.With(background: global::OfficeIMO.OfficeColor.FromRgb(254, 243, 199))).AddText(highlight.Text);
                break;
            case MathInline math when TryCreateInlineMathRun(math, style, out PdfTextRun mathRun):
                builder.AddRuns(new[] { mathRun });
                break;
            case MathInline math:
                builder.AddRuns(new[] { CreateMathSourceRun(math, style) });
                break;
            case CodeSpanInline code:
                ApplyStyle(builder, style.With(font: PdfCore.PdfStandardFont.Courier, background: global::OfficeIMO.OfficeColor.FromRgb(241, 245, 249), color: global::OfficeIMO.OfficeColor.FromRgb(30, 41, 59))).AddText(code.Text);
                break;
            case FootnoteRefInline reference:
                AppendLinkInline(builder, new LinkInline(reference.Label, "#fn:" + reference.Label, null), style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript));
                break;
            case LinkInline link:
                AppendLinkInline(builder, link, style);
                break;
            case BoldSequenceInline boldSequence:
                AppendInlines(builder, boldSequence.Inlines, style.With(bold: true));
                break;
            case ItalicSequenceInline italicSequence:
                AppendInlines(builder, italicSequence.Inlines, style.With(italic: true));
                break;
            case BoldItalicSequenceInline boldItalicSequence:
                AppendInlines(builder, boldItalicSequence.Inlines, style.With(bold: true, italic: true));
                break;
            case StrikethroughSequenceInline strikethroughSequence:
                AppendInlines(builder, strikethroughSequence.Inlines, style.With(strike: true));
                break;
            case HighlightSequenceInline highlightSequence:
                AppendInlines(builder, highlightSequence.Inlines, style.With(background: global::OfficeIMO.OfficeColor.FromRgb(254, 243, 199)));
                break;
            case InsertedSequenceInline insertedSequence:
                AppendInlines(builder, insertedSequence.Inlines, style.With(underline: true));
                break;
            case SuperscriptSequenceInline superscriptSequence:
                AppendInlines(builder, superscriptSequence.Inlines, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript));
                break;
            case SubscriptSequenceInline subscriptSequence:
                AppendInlines(builder, subscriptSequence.Inlines, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Subscript));
                break;
            case ImageInline image when TryAppendInlineImage(builder, image.Src, image.PlainAltText, linkUrl: null, style):
                break;
            case ImageLinkInline imageLink when TryAppendInlineImage(builder, imageLink.ImageUrl, imageLink.PlainAltText, imageLink.Hyperlink, style):
                break;
            case ImageInline image:
                style.Anchors?.ReportInlineImageAsText(image.Src);
                ApplyStyle(builder, style.With(italic: true)).AddText("[Image: " + (image.PlainAltText.Length == 0 ? image.Src : image.PlainAltText) + "]");
                break;
            case ImageLinkInline imageLink:
                // A linked inline image, such as a status badge, keeps its link and reads as its alternative text.
                style.Anchors?.ReportInlineImageAsText(imageLink.ImageUrl);
                AppendLinkInline(builder, new LinkInline(imageLink.PlainAltText.Length == 0 ? imageLink.Hyperlink : imageLink.PlainAltText,
                    imageLink.Hyperlink, imageLink.LinkTitle), style);
                break;
            case HardBreakInline:
                builder.AddLineBreak();
                break;
            case SoftBreakInline:
                ApplyStyle(builder, style).AddText(" ");
                break;
            case HtmlTagSequenceInline htmlTag:
                AppendHtmlTagInline(builder, htmlTag, style);
                break;
            case IInlineContainerMarkdownInline container when container.NestedInlines != null:
                AppendInlines(builder, container.NestedInlines!, style);
                break;
            case IPlainTextMarkdownInline plain:
                ReportSkippedRawHtml(inline, style);
                var textBuilder = new StringBuilder();
                plain.AppendPlainText(textBuilder);
                ApplyStyle(builder, style).AddText(textBuilder.ToString());
                break;
        }
    }

    // An image inside a line of text, such as a status badge, is drawn at the height of the text around it.
    // Links on such images keep their target through the following link text, so only unlinked images are drawn.
    private static bool TryAppendInlineImage(PdfCore.PdfParagraph builder, string source, string altText, string? linkUrl, InlineStyle style) {
        MarkdownPdfExportOptions? options = style.Anchors?.Options;
        if (options == null || !options.IncludeImages || linkUrl != null) return false;
        if (!TryReadImageBytes(source, options, out byte[] bytes, out _, out _, out _) ||
            // SVG, such as a status badge, stays vector; raster formats are normalized for the PDF writer.
            !PdfCore.PdfDocument.TryPrepareImageKeepingSvg(bytes, default, out byte[] prepared, out OfficeImageInfo? info, out _) ||
            info == null || info.Width <= 0 || info.Height <= 0) {
            return false;
        }

        double height = (style.FontSize ?? 11D) * 1.15D;
        double width = height * info.Width / info.Height;
        builder.AddInlineImage(prepared, OfficeLength.Points(width), OfficeLength.Points(height), altText.Length == 0 ? null : altText, baselineOffset: OfficeLength.Points(-(style.FontSize ?? 11D) * 0.2D));
        return true;
    }

    private static void AppendLinkInline(PdfCore.PdfParagraph builder, LinkInline link, InlineStyle style) {
        string label = string.IsNullOrEmpty(link.Text) ? link.Url : link.Text;
        bool underline = style.UnderlineLinks ?? true;
        InlineStyle linkStyle = style.With(underline: underline, color: style.LinkColor ?? global::OfficeIMO.OfficeColor.FromRgb(37, 99, 235));
        if (TryGetBookmarkTarget(link.Url, out string? bookmark)) {
            if (style.Anchors != null && !style.Anchors.CanLink(bookmark!)) { ApplyStyle(builder, style).AddText(label); return; }
            ApplyStyle(builder, linkStyle).AddBookmarkLink(label, bookmark!, color: linkStyle.Color, underline: underline, contents: link.Title ?? label);
            return;
        }

        string? absolute = NormalizeAbsoluteLink(link.Url);
        if (absolute != null) {
            ApplyStyle(builder, linkStyle).AddHyperlink(label, absolute, color: linkStyle.Color, underline: underline, contents: link.Title ?? label);
            return;
        }

        ApplyStyle(builder, style).AddText(label);
    }

    // Raw inline HTML carries no Markdown text, so an embedded element such as <img> or <iframe> would vanish unnoticed.
    private static void ReportSkippedRawHtml(IMarkdownInline inline, InlineStyle style) {
        if (inline is HtmlRawInline raw && MarkdownHtmlEmbeddedContent.TryGetOpeningEmbeddedContentTag(raw.Html, out string tagName))
            style.Anchors?.ReportEmbeddedHtmlSkipped(tagName);
    }

    private static void ReportSkippedHtmlTag(HtmlTagSequenceInline htmlTag, InlineStyle style) {
        if (MarkdownHtmlEmbeddedContent.IsEmbeddedContentTag(htmlTag.TagName)) style.Anchors?.ReportEmbeddedHtmlSkipped(htmlTag.TagName);
    }

    private static void AppendHtmlTagInline(PdfCore.PdfParagraph builder, HtmlTagSequenceInline htmlTag, InlineStyle style) {
        ReportSkippedHtmlTag(htmlTag, style);
        InlineStyle tagStyle = htmlTag.TagName switch {
            "strong" or "b" => style.With(bold: true),
            "em" or "i" => style.With(italic: true),
            "u" or "ins" => style.With(underline: true),
            "del" or "s" => style.With(strike: true),
            "sup" => style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript),
            "sub" => style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Subscript),
            "mark" => style.With(background: global::OfficeIMO.OfficeColor.FromRgb(254, 243, 199)),
            _ => style
        };
        AppendInlines(builder, htmlTag.Inlines, tagStyle);
    }

    private static IReadOnlyList<PdfTextRun> ToTextRuns(InlineSequence sequence, InlineStyle style) {
        var runs = new List<PdfTextRun>();
        foreach (IMarkdownInline inline in sequence.Nodes) {
            AddTextRuns(runs, inline, style);
        }

        return runs;
    }

    private static void AddTextRuns(List<PdfTextRun> runs, IMarkdownInline inline, InlineStyle style) {
        switch (inline) {
            case OfficeIMO.Markdown.MarkdownTextRun text:
                runs.Add(CreateRun(text.Text, style));
                break;
            case BoldInline bold:
                runs.Add(CreateRun(bold.Text, style.With(bold: true)));
                break;
            case ItalicInline italic:
                runs.Add(CreateRun(italic.Text, style.With(italic: true)));
                break;
            case BoldItalicInline boldItalic:
                runs.Add(CreateRun(boldItalic.Text, style.With(bold: true, italic: true)));
                break;
            case UnderlineInline underline:
                runs.Add(CreateRun(underline.Text, style.With(underline: true)));
                break;
            case InsertedInline inserted:
                runs.Add(CreateRun(inserted.Text, style.With(underline: true)));
                break;
            case SuperscriptInline superscript:
                runs.Add(CreateRun(superscript.Text, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript)));
                break;
            case SubscriptInline subscript:
                runs.Add(CreateRun(subscript.Text, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Subscript)));
                break;
            case StrikethroughInline strike:
                runs.Add(CreateRun(strike.Text, style.With(strike: true)));
                break;
            case HighlightInline highlight:
                runs.Add(CreateRun(highlight.Text, style.With(background: global::OfficeIMO.OfficeColor.FromRgb(254, 243, 199))));
                break;
            case MathInline math:
                runs.Add(TryCreateInlineMathRun(math, style, out PdfTextRun mathRun) ? mathRun : CreateMathSourceRun(math, style));
                break;
            case CodeSpanInline code:
                runs.Add(CreateRun(code.Text, style.With(font: PdfCore.PdfStandardFont.Courier, background: global::OfficeIMO.OfficeColor.FromRgb(241, 245, 249), color: global::OfficeIMO.OfficeColor.FromRgb(30, 41, 59))));
                break;
            case FootnoteRefInline reference:
                AddLinkRun(runs, new LinkInline(reference.Label, "#fn:" + reference.Label, null), style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript));
                break;
            case LinkInline link:
                AddLinkRun(runs, link, style);
                break;
            case BoldSequenceInline boldSequence:
                foreach (IMarkdownInline nested in boldSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(bold: true));
                }
                break;
            case ItalicSequenceInline italicSequence:
                foreach (IMarkdownInline nested in italicSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(italic: true));
                }
                break;
            case BoldItalicSequenceInline boldItalicSequence:
                foreach (IMarkdownInline nested in boldItalicSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(bold: true, italic: true));
                }
                break;
            case StrikethroughSequenceInline strikethroughSequence:
                foreach (IMarkdownInline nested in strikethroughSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(strike: true));
                }
                break;
            case HighlightSequenceInline highlightSequence:
                foreach (IMarkdownInline nested in highlightSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(background: global::OfficeIMO.OfficeColor.FromRgb(254, 243, 199)));
                }
                break;
            case InsertedSequenceInline insertedSequence:
                foreach (IMarkdownInline nested in insertedSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(underline: true));
                }
                break;
            case SuperscriptSequenceInline superscriptSequence:
                foreach (IMarkdownInline nested in superscriptSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript));
                }
                break;
            case SubscriptSequenceInline subscriptSequence:
                foreach (IMarkdownInline nested in subscriptSequence.Inlines.Nodes) {
                    AddTextRuns(runs, nested, style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Subscript));
                }
                break;
            case HardBreakInline:
                runs.Add(PdfTextRun.LineBreak());
                break;
            case SoftBreakInline:
                runs.Add(CreateRun(" ", style));
                break;
            case HtmlTagSequenceInline htmlTag:
                ReportSkippedHtmlTag(htmlTag, style);
                InlineStyle tagStyle = htmlTag.TagName switch {
                    "strong" or "b" => style.With(bold: true),
                    "em" or "i" => style.With(italic: true),
                    "u" or "ins" => style.With(underline: true),
                    "del" or "s" => style.With(strike: true),
                    "sup" => style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Superscript),
                    "sub" => style.With(baseline: global::OfficeIMO.OfficeTextBaseline.Subscript),
                    "mark" => style.With(background: global::OfficeIMO.OfficeColor.FromRgb(254, 243, 199)),
                    _ => style
                };
                foreach (IMarkdownInline nested in htmlTag.Inlines.Nodes) {
                    AddTextRuns(runs, nested, tagStyle);
                }
                break;
            case IInlineContainerMarkdownInline container when container.NestedInlines != null:
                foreach (IMarkdownInline nested in container.NestedInlines!.Nodes) {
                    AddTextRuns(runs, nested, style);
                }
                break;
            case IPlainTextMarkdownInline plain:
                ReportSkippedRawHtml(inline, style);
                if (inline is ImageInline image) style.Anchors?.ReportTextRunImageAsText(image.Src);
                else if (inline is ImageLinkInline imageLink) style.Anchors?.ReportTextRunImageAsText(imageLink.ImageUrl);
                var textBuilder = new StringBuilder();
                plain.AppendPlainText(textBuilder);
                runs.Add(CreateRun(textBuilder.ToString(), style));
                break;
        }
    }

    private static void AddLinkRun(List<PdfTextRun> runs, LinkInline link, InlineStyle style) {
        string label = string.IsNullOrEmpty(link.Text) ? link.Url : link.Text;
        global::OfficeIMO.OfficeColor linkColor = style.LinkColor ?? global::OfficeIMO.OfficeColor.FromRgb(37, 99, 235);
        bool underline = style.UnderlineLinks ?? true;
        if (TryGetBookmarkTarget(link.Url, out string? bookmark)) {
            if (style.Anchors != null && !style.Anchors.CanLink(bookmark!)) { runs.Add(CreateRun(label, style)); return; }
            runs.Add(CreateLinkRun(label, style, linkColor, underline, link.Title ?? label, uri: null, bookmark: bookmark));
            return;
        }

        string? absolute = NormalizeAbsoluteLink(link.Url);
        if (absolute != null) {
            runs.Add(CreateLinkRun(label, style, linkColor, underline, link.Title ?? label, uri: absolute, bookmark: null));
            return;
        }

        runs.Add(CreateRun(label, style));
    }

    private static PdfTextRun CreateLinkRun(string text, InlineStyle style, global::OfficeIMO.OfficeColor color, bool underline, string contents, string? uri, string? bookmark) =>
        new PdfTextRun(
            text,
            bold: style.Bold,
            underline: underline,
            color: color,
            italic: style.Italic,
            strikethrough: style.Strike,
            fontSize: ((double?)(style.FontSize) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null),
            standardFont: style.Font,
            linkUri: uri,
            linkContents: contents,
            baseline: style.Baseline,
            linkDestinationName: bookmark,
            backgroundColor: style.Background,
            fontFamily: style.FontFamily);

    private static PdfTextRun CreateRun(string text, InlineStyle style) {
        return new PdfTextRun(
            text,
            bold: style.Bold,
            underline: style.Underline,
            color: style.Color,
            italic: style.Italic,
            strikethrough: style.Strike,
            fontSize: ((double?)(style.FontSize) is double physicalLength2 ? global::OfficeIMO.OfficeLength.Points(physicalLength2) : (global::OfficeIMO.OfficeLength?)null),
            standardFont: style.Font,
            baseline: style.Baseline,
            backgroundColor: style.Background,
            fontFamily: style.FontFamily);
    }

    private static PdfCore.PdfParagraph ApplyStyle(PdfCore.PdfParagraph builder, InlineStyle style) {
        builder.RunDefaults.Bold = style.Bold;
        builder.RunDefaults.Italic = style.Italic;
        builder.RunDefaults.UnderlineStyle = (style.Underline) ? global::OfficeIMO.OfficeTextDecorationStyle.Single : global::OfficeIMO.OfficeTextDecorationStyle.None;
        builder.RunDefaults.StrikethroughStyle = (style.Strike) ? global::OfficeIMO.OfficeTextDecorationStyle.Single : global::OfficeIMO.OfficeTextDecorationStyle.None;
        builder.RunDefaults.Baseline = style.Baseline;

        if (style.FontSize.HasValue) {
            builder.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(style.FontSize.Value);
        } else {
            builder.RunDefaults.FontSize = null;
        }

        if (style.Font.HasValue) {
            builder.RunDefaults.StandardFont = style.Font.Value; builder.RunDefaults.FontFamily = null;
        } else {
            builder.RunDefaults.StandardFont = null; builder.RunDefaults.FontFamily = null;
        }

        if (style.FontFamily != null) builder.RunDefaults.FontFamily = style.FontFamily;

        if (style.Color.HasValue) {
            builder.RunDefaults.Color = style.Color.Value;
        } else {
            builder.RunDefaults.Color = null;
        }

        if (style.Background.HasValue) {
            builder.RunDefaults.BackgroundColor = style.Background.Value;
        } else {
            builder.RunDefaults.BackgroundColor = null;
        }

        return builder;
    }

    private static void AppendTextWithLineBreaks(PdfCore.PdfParagraph builder, string text) {
        string[] lines = (text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        for (int i = 0; i < lines.Length; i++) {
            if (i > 0) {
                builder.AddLineBreak();
            }

            builder.AddText(lines[i]);
        }
    }

    private static bool IsEmpty(InlineSequence sequence) {
        if (sequence.Nodes.Count == 0) {
            return true;
        }

        var builder = new StringBuilder();
        foreach (IMarkdownInline inline in sequence.Nodes) {
            if (inline is IPlainTextMarkdownInline plain) {
                plain.AppendPlainText(builder);
            }
        }

        return string.IsNullOrWhiteSpace(builder.ToString());
    }


    private readonly struct InlineStyle {
        public InlineStyle(
            bool bold,
            bool italic,
            bool underline,
            bool strike,
            global::OfficeIMO.OfficeTextBaseline baseline,
            global::OfficeIMO.OfficeColor? color,
            global::OfficeIMO.OfficeColor? background,
            double? fontSize,
            PdfCore.PdfStandardFont? font,
            global::OfficeIMO.OfficeColor? linkColor,
            bool? underlineLinks, AnchorContext? anchors = null, string? fontFamily = null) {
            Bold = bold;
            Italic = italic;
            Underline = underline;
            Strike = strike;
            Baseline = baseline;
            Color = color;
            Background = background;
            FontSize = fontSize;
            Font = font;
            FontFamily = fontFamily;
            LinkColor = linkColor;
            UnderlineLinks = underlineLinks;
            Anchors = anchors;
        }

        public static InlineStyle Default { get; } = new InlineStyle(false, false, false, false, global::OfficeIMO.OfficeTextBaseline.Normal, null, null, null, null, null, null);

        public bool Bold { get; }

        public bool Italic { get; }

        public bool Underline { get; }

        public bool Strike { get; }

        public global::OfficeIMO.OfficeTextBaseline Baseline { get; }

        public global::OfficeIMO.OfficeColor? Color { get; }

        public global::OfficeIMO.OfficeColor? Background { get; }

        public double? FontSize { get; }

        public PdfCore.PdfStandardFont? Font { get; }

        public string? FontFamily { get; }

        public global::OfficeIMO.OfficeColor? LinkColor { get; }

        public bool? UnderlineLinks { get; }

        public AnchorContext? Anchors { get; }

        public InlineStyle With(
            bool? bold = null,
            bool? italic = null,
            bool? underline = null,
            bool? strike = null,
            global::OfficeIMO.OfficeTextBaseline? baseline = null,
            global::OfficeIMO.OfficeColor? color = null,
            global::OfficeIMO.OfficeColor? background = null,
            double? fontSize = null,
            PdfCore.PdfStandardFont? font = null,
            global::OfficeIMO.OfficeColor? linkColor = null,
            bool? underlineLinks = null, AnchorContext? anchors = null, string? fontFamily = null) =>
            new InlineStyle(
                bold ?? Bold,
                italic ?? Italic,
                underline ?? Underline,
                strike ?? Strike,
                baseline ?? Baseline,
                color ?? Color,
                background ?? Background,
                fontSize ?? FontSize,
                font ?? Font,
                linkColor ?? LinkColor,
                underlineLinks ?? UnderlineLinks, anchors ?? Anchors, font.HasValue ? fontFamily : fontFamily ?? FontFamily);
    }
}
