using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlWriter {
    internal static string Write(RtfDocument document, RtfHtmlExportOptions options) {
        RtfTableTraversalGuard.ValidateDocument(document);
        document.BindColors();
        string newline = options.DocumentOutput.NewLine;
        var builder = new StringBuilder();

        if (options.DocumentOutput.Shell == OfficeHtmlShell.Document) {
            AppendDocumentStart(builder, document, options, newline);
        }

        bool keepsHeaders = options.IncludeRoundTripMetadata && options.DocumentOutput.Shell == OfficeHtmlShell.Document;
        if (!keepsHeaders && (document.HeaderFooters.Any(HasContent) || document.Sections.Any(static section => section.HeaderFooters.Any(HasContent)))) {
            options.AddDiagnostic("RtfHtmlHeaderFooterOmitted", "RTF headers and footers were omitted from HTML, which has no pages.", action: RtfConversionAction.Omitted);
        }

        if (document.Sections.Count > 0) {
            AppendSections(builder, document, options, newline);
        } else {
            AppendBlocks(builder, document.Blocks, options, document, newline);
        }

        if (options.DocumentOutput.Shell == OfficeHtmlShell.Document) {
            builder.Append(newline);
            builder.Append("</body>");
            builder.Append(newline);
            builder.Append("</html>");
        }

        return builder.ToString();
    }

    private static bool HasContent(RtfHeaderFooter story) => story.ToPlainText().Trim().Length > 0 ||
        story.Paragraphs.Any(static paragraph => paragraph.Inlines.Any(static inline => inline is RtfImage or RtfShape or RtfObject or RtfGeneratedText));

    private static void AppendBlocks(StringBuilder builder, IReadOnlyList<IRtfBlock> blocks, RtfHtmlExportOptions options, RtfDocument document, string newline, RtfListNumbering? numbering = null) {
        var lists = new List<HtmlListFrame>();
        numbering ??= new RtfListNumbering(document);
        for (int i = 0; i < blocks.Count; i++) {
            IRtfBlock block = blocks[i];
            RtfListMarker? marker = block is RtfParagraph numbered ? numbering.Next(numbered) : null;
            if (block is RtfParagraph paragraph && marker != null) {
                AppendListParagraph(builder, paragraph, marker, lists, options, document);
            } else {
                CloseLists(builder, lists);
                AppendBlock(builder, block, options, document, numbering);
            }

            if (i + 1 < blocks.Count && lists.Count == 0) {
                builder.Append(newline);
            }
        }

        CloseLists(builder, lists);
    }

    private static void AppendDocumentStart(StringBuilder builder, RtfDocument document, RtfHtmlExportOptions options, string newline) {
        builder.Append("<!doctype html>");
        builder.Append(newline);
        builder.Append("<html");
        if (options.DocumentOutput.Language == null) {
            AppendLanguageDirectionAttributes(builder, document.Settings.DefaultLanguageId, document.Settings.Direction);
        } else {
            builder.Append(" lang=\"");
            builder.Append(EncodeAttribute(options.DocumentOutput.Language));
            builder.Append('"');
            AppendLanguageDirectionAttributes(builder, null, document.Settings.Direction);
        }
        AppendLanguageDirectionStyleAttribute(builder, document.Settings.DefaultLanguageId, document.Settings.Direction);
        builder.Append('>');
        builder.Append(newline);
        builder.Append("<head>");
        builder.Append(newline);
        builder.Append("<meta charset=\"utf-8\">");
        builder.Append(newline);
        builder.Append("<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">");
        string? title = !string.IsNullOrWhiteSpace(options.DocumentOutput.Title) ? options.DocumentOutput.Title
            : options.IncludeMetadata && !string.IsNullOrWhiteSpace(document.Properties.Title) ? document.Properties.Title
            : options.DocumentOutput.TitleFallback;
        if (!string.IsNullOrWhiteSpace(title)) {
            builder.Append(newline);
            builder.Append("<title>");
            builder.Append(Encode(title!));
            builder.Append("</title>");
        }
        if (options.IncludeMetadata) AppendDocumentMetadata(builder, document, newline);

        if (options.IncludeRoundTripMetadata) {
            AppendHeaderFooterMetadata(builder, document, options, newline);
            AppendDocumentLayoutMetadata(builder, document, newline);
            AppendDocumentSettingsMetadata(builder, document, newline);
            AppendFontTableMetadata(builder, document, newline);
            AppendStylesheetMetadata(builder, document, newline);
            AppendListTableMetadata(builder, document, newline);
            AppendUserPropertiesMetadata(builder, document, newline);
            AppendDocumentVariablesMetadata(builder, document, newline);
            AppendRevisionTablesMetadata(builder, document, newline);
            AppendFileReferencesMetadata(builder, document, newline);
            AppendXmlNamespacesMetadata(builder, document, newline);
        }
        string styles = OfficeHtmlDocumentShell.GetStylesheetMarkup(options.DocumentOutput, () => options.Theme == null
            ? OfficeHtmlDocumentShell.GetThemeCss(options.Style, newline)
            : OfficeHtmlDocumentShell.GetThemeCss(options.Theme, newline));
        if (styles.Length > 0) builder.Append(newline).Append(styles);
        builder.Append(newline);
        builder.Append("</head>");
        builder.Append(newline);
        builder.Append("<body class=\"");
        builder.Append(EncodeAttribute(OfficeHtmlDocumentShell.MergeBodyClasses(
            "officeimo-html officeimo-rtf-html",
            options.DocumentOutput.BodyClass)));
        builder.Append("\" data-officeimo-profile=\"");
        builder.Append(EncodeAttribute(GetProfileName(options)));
        builder.Append("\">");
        builder.Append(newline);
    }

    private static void AppendBlock(StringBuilder builder, IRtfBlock block, RtfHtmlExportOptions options, RtfDocument document, RtfListNumbering numbering) {
        switch (block) {
            case RtfParagraph paragraph:
                AppendParagraph(builder, paragraph, options, document);
                break;
            case RtfTable table:
                AppendTable(builder, table, options, document, numbering);
                break;
            case RtfImage image:
                AppendImage(builder, image, options);
                break;
            case RtfObject rtfObject:
                AppendObject(builder, rtfObject, options, document, blockTag: true);
                break;
            case RtfShape shape:
                AppendShape(builder, shape, options, document, blockTag: true);
                break;
            default:
                break;
        }
    }

    private static void AppendParagraph(StringBuilder builder, RtfParagraph paragraph, RtfHtmlExportOptions options, RtfDocument document, RtfListMarker? marker = null, bool closeListItem = true) {
        RtfParagraph effective = document.GetParagraphFormatting(paragraph);
        if (paragraph.UseParsedParagraphDefaults && !paragraph.LineSpacingTwips.HasValue) {
            // Let the browser choose its natural line box when the source has no \sl control.
            effective.LineSpacingTwips = null;
        }
        bool writesDirectFormatting = options.IncludeRoundTripMetadata && (document.Styles.Count > 0 || paragraph.UseParsedParagraphDefaults);
        if (marker != null) {
            effective = effective.CopyFormattingView();
            effective.ListKind = marker.Formatting.Level.Kind;
            if (!options.IncludeRoundTripMetadata || writesDirectFormatting) {
                // The browser indents nested lists and hangs their markers itself. The RTF indents on top of that
                // would move the text of each item over its marker.
                effective.LeftIndentTwips = null;
                effective.FirstLineIndentTwips = null;
            }
        }
        string tagName = GetParagraphTagName(effective);
        builder.Append('<');
        builder.Append(tagName);
        AppendLanguageDirectionAttributes(builder, null, paragraph.Direction);
        if (options.IncludeRoundTripMetadata) {
            AppendListAttributes(builder, paragraph);
            AppendParagraphStyleAttributes(builder, paragraph);
            AppendParagraphRevisionAttributes(builder, paragraph);
            AppendParagraphControlAttributes(builder, paragraph);
            AppendParagraphFrameAttributes(builder, paragraph);
        }
        if (writesDirectFormatting)
            AppendParagraphDirectFormatting(builder, paragraph);
        RtfRun? markerFormat = marker == null ? null : ResolveMarkerFormat(document, paragraph, marker);
        bool explicitMarker = marker != null && RequiresExplicitMarker(paragraph, marker, markerFormat!);
        AppendParagraphStyle(builder, effective, document, explicitMarker);
        builder.Append('>');
        if (explicitMarker) {
            builder.Append("<span data-officeimo-rtf-list-marker=\"true\" style=\"position:absolute;inset-inline-end:100%;white-space:pre");
            AppendMarkerStyle(builder, markerFormat!, document);
            builder.Append("\">");
            string separator = marker!.Separator.Length > 0 ? "\u00A0\u00A0" : string.Empty;
            builder.Append(Encode(AppendMarkerPicture(builder, marker.Formatting.Level, markerFormat!, options) ? separator : markerFormat!.Text + separator));
            builder.Append("</span>");
        }
        AppendInlines(builder, paragraph.Inlines, options, document, paragraph);
        if (!closeListItem && tagName == "li") return;
        builder.Append("</");
        builder.Append(tagName);
        builder.Append('>');
    }

    private static string GetParagraphTagName(RtfParagraph paragraph) {
        if (paragraph.ListKind != RtfListKind.None) {
            return "li";
        }

        if (paragraph.OutlineLevel.HasValue && paragraph.OutlineLevel.Value >= 0 && paragraph.OutlineLevel.Value <= 5) {
            return "h" + (paragraph.OutlineLevel.Value + 1).ToString(CultureInfo.InvariantCulture);
        }

        return "p";
    }

    private static void AppendParagraphStyle(StringBuilder builder, RtfParagraph paragraph, RtfDocument document, bool explicitMarker = false) {
        if (!TryGetParagraphStyle(paragraph, document, out string? style) && !explicitMarker) {
            return;
        }
        if (explicitMarker) style = (style ?? string.Empty) + "position:relative;list-style-type:none;";

        builder.Append(" style=\"");
        builder.Append(EncodeAttribute(style!));
        builder.Append("\"");
    }

    private static bool TryGetParagraphStyle(RtfParagraph paragraph, RtfDocument document, out string? style) {
        var builder = new StringBuilder();
        if (TryGetColor(document, paragraph.BackgroundColorIndex, out RtfColor? background)) {
            builder.Append("background-color:");
            builder.Append(FormatColor(background!));
            builder.Append(';');
        }

        AppendParagraphShadingStyle(builder, paragraph, document);

        string? align = paragraph.Alignment == OfficeAlignment.Left ? null : paragraph.Alignment.ToString().ToLowerInvariant();
        if (align != null) {
            builder.Append("text-align:");
            builder.Append(align);
            builder.Append(';');
        }

        if (paragraph.PageBreakBefore) {
            builder.Append("page-break-before:always;break-before:page;");
        }

        AppendTwipStyle(builder, "margin-left", paragraph.LeftIndentTwips);
        AppendTwipStyle(builder, "margin-right", paragraph.RightIndentTwips);
        AppendTwipStyle(builder, "text-indent", paragraph.FirstLineIndentTwips);
        AppendTwipStyle(builder, "margin-top", paragraph.SpaceBeforeTwips);
        AppendTwipStyle(builder, "margin-bottom", paragraph.SpaceAfterTwips);
        AppendLineHeightStyle(builder, paragraph);
        AppendParagraphBorderStyle(builder, "border-top", paragraph.TopBorder, document);
        AppendParagraphBorderStyle(builder, "border-left", paragraph.LeftBorder, document);
        AppendParagraphBorderStyle(builder, "border-bottom", paragraph.BottomBorder, document);
        AppendParagraphBorderStyle(builder, "border-right", paragraph.RightBorder, document);
        AppendLanguageDirectionStyle(builder, null, paragraph.Direction);

        style = builder.Length == 0 ? null : builder.ToString();
        return style != null;
    }

    private static void AppendTwipStyle(StringBuilder builder, string name, int? twips) {
        if (!twips.HasValue || twips.Value == 0) {
            return;
        }

        builder.Append(name);
        builder.Append(':');
        builder.Append(FormatPoints(twips.Value / 20d));
        builder.Append("pt;");
    }

    private static void AppendLineHeightStyle(StringBuilder builder, RtfParagraph paragraph) {
        if (!paragraph.LineSpacingTwips.HasValue || paragraph.LineSpacingTwips.Value == 0) {
            return;
        }

        builder.Append("line-height:");
        if (paragraph.LineSpacingMultiple == true) {
            builder.Append(FormatPoints(paragraph.LineSpacingTwips.Value / 240d));
        } else {
            builder.Append(FormatPoints(paragraph.LineSpacingTwips.Value / 20d));
            builder.Append("pt");
        }

        builder.Append(';');
    }

    private static void AppendParagraphBorderStyle(StringBuilder builder, string name, RtfParagraphBorder border, RtfDocument document) {
        if (!border.HasAnyValue) {
            return;
        }

        builder.Append(name);
        builder.Append(':');
        if (border.WidthTwips.HasValue) {
            builder.Append(FormatPoints(border.WidthTwips.Value / 20d));
            builder.Append("pt ");
        }

        builder.Append(FormatParagraphBorderStyle(border.Style));
        if (TryGetColor(document, border.ColorIndex, out RtfColor? color)) {
            builder.Append(' ');
            builder.Append(FormatColor(color!));
        }

        builder.Append(';');
        if (border.Style != RtfBorderStyle.None && border.SpaceTwips is > 0) {
            AppendTwipStyle(builder, name.Replace("border", "padding"), border.SpaceTwips);
        }
    }

    private static void AppendInlines(StringBuilder builder, IReadOnlyList<IRtfInline> inlines, RtfHtmlExportOptions options, RtfDocument document, RtfParagraph? paragraph = null) {
        for (int index = 0; index < inlines.Count; index++) {
            IRtfInline inline = inlines[index];
            switch (inline) {
                case RtfRun run:
                    AppendRun(builder, run, inlines, ref index, options, document, paragraph);
                    break;
                case RtfBreak rtfBreak:
                    AppendBreak(builder, rtfBreak.Kind, options.IncludeRoundTripMetadata);
                    break;
                case RtfField field:
                    AppendField(builder, field, options, document);
                    break;
                case RtfGeneratedText generatedText:
                    AppendGeneratedText(builder, generatedText, options.IncludeRoundTripMetadata);
                    AppendNote(builder, generatedText.Note, options, document);
                    break;
                case RtfImage image:
                    AppendImage(builder, image, options);
                    break;
                case RtfObject rtfObject:
                    AppendObject(builder, rtfObject, options, document, blockTag: false);
                    break;
                case RtfShape shape:
                    AppendShape(builder, shape, options, document, blockTag: false);
                    break;
                case RtfBookmarkMarker marker:
                    AppendBookmarkMarker(builder, marker, options.IncludeRoundTripMetadata);
                    break;
            }
        }
    }

    private static void AppendRun(
        StringBuilder builder,
        RtfRun run,
        IReadOnlyList<IRtfInline> inlines,
        ref int index,
        RtfHtmlExportOptions options,
        RtfDocument document,
        RtfParagraph? paragraph) {
        RtfRun authored = run;
        if (document.Styles.Count > 0) run = document.GetRunFormatting(paragraph ?? new RtfParagraph(), run);
        bool directWrapper = options.IncludeRoundTripMetadata && document.Styles.Count > 0;
        if (directWrapper) {
            builder.Append("<span");
            AppendRunDirectFormatting(builder, authored);
            builder.Append('>');
        }
        bool revisionOpened = AppendRevisionStart(builder, run, document, options.IncludeRoundTripMetadata);
        int opened = 0;
        string? hyperlink = ResolveHtmlUrl(run.Hyperlink?.ToString(), options, "RtfHtmlHyperlinkRejected", "run.Hyperlink");
        if (hyperlink != null) {
            builder.Append("<a href=\"");
            builder.Append(EncodeAttribute(hyperlink));
            builder.Append("\">");
            opened++;
        }

        OpenRunStyle(builder, run, document, options.IncludeRoundTripMetadata, ref opened);
        OpenTag(builder, "strong", run.Bold, ref opened);
        OpenTag(builder, "em", run.Italic, ref opened);
        bool plainUnderline = run.Underline && !HasRichUnderline(run);
        OpenTag(builder, "u", plainUnderline, ref opened);
        bool plainStrike = (run.Strikethrough) && !HasRichStrike(run);
        OpenTag(builder, "s", plainStrike, ref opened);
        OpenTag(builder, "sup", run.VerticalPosition == RtfVerticalPosition.Superscript, ref opened);
        OpenTag(builder, "sub", run.VerticalPosition == RtfVerticalPosition.Subscript, ref opened);

        builder.Append(Encode(run.Text));
        while (!options.IncludeRoundTripMetadata &&
               index + 1 < inlines.Count &&
               inlines[index + 1] is RtfRun nextRun &&
               HaveEquivalentHtmlFormatting(run, document.Styles.Count > 0 ? document.GetRunFormatting(paragraph ?? new RtfParagraph(), nextRun) : nextRun)) {
            builder.Append(Encode(nextRun.Text));
            index++;
        }

        CloseTag(builder, "sub", run.VerticalPosition == RtfVerticalPosition.Subscript);
        CloseTag(builder, "sup", run.VerticalPosition == RtfVerticalPosition.Superscript);
        CloseTag(builder, "s", plainStrike);
        CloseTag(builder, "u", plainUnderline);
        CloseTag(builder, "em", run.Italic);
        CloseTag(builder, "strong", run.Bold);
        CloseRunStyle(builder, run, document);
        if (hyperlink != null) {
            builder.Append("</a>");
        }

        AppendNote(builder, run.Note, options, document);
        AppendRevisionEnd(builder, run, revisionOpened);
        if (directWrapper) builder.Append("</span>");
    }

    private static void OpenTag(StringBuilder builder, string tag, bool condition, ref int opened) {
        if (!condition) {
            return;
        }

        builder.Append('<');
        builder.Append(tag);
        builder.Append('>');
        opened++;
    }

    private static void CloseTag(StringBuilder builder, string tag, bool condition) {
        if (!condition) {
            return;
        }

        builder.Append("</");
        builder.Append(tag);
        builder.Append('>');
    }

    /// <summary>The profile name written to the body; HTML importers recognize it.</summary>
    private static string GetProfileName(RtfHtmlExportOptions options) => (options.ExportProfile switch {
        RtfHtmlExportProfile.DocumentRoundTrip => OfficeHtmlConversionProfile.RtfDocumentRoundTrip,
        RtfHtmlExportProfile.PrintReview => OfficeHtmlConversionProfile.RtfPrintReview,
        _ => OfficeHtmlConversionProfile.RtfSemanticDocument
    }).ToString();

    private static void AppendImage(StringBuilder builder, RtfImage image, RtfHtmlExportOptions options) {
        string? source = ResolveImageSource(image, options);
        if (source == null) {
            return;
        }
        RtfImageLayout layout;
        try {
            OfficeImageReader.TryValidateContent(image.Data, null, out OfficeImageInfo? info);
            layout = image.ResolveLayoutTwips(info?.Width > 0 ? info.Width * 15d : null, info?.Height > 0 ? info.Height * 15d : null);
        } catch (InvalidDataException exception) {
            options.AddDiagnostic("RtfHtmlImageLayoutInvalid", exception.Message, "Image", action: RtfConversionAction.Blocked);
            return;
        }
        bool crop = HasImageCrop(image) && layout.WidthTwips.HasValue && layout.HeightTwips.HasValue;
        if (crop) {
            builder.Append("<span style=\"display:inline-block;position:relative;overflow:hidden;vertical-align:bottom;width:")
                .Append(FormatPoints(layout.VisibleWidthTwips!.Value / 20d)).Append("pt;height:")
                .Append(FormatPoints(layout.VisibleHeightTwips!.Value / 20d)).Append("pt\">");
        } else if (HasImageCrop(image)) {
            options.AddDiagnostic("RtfHtmlImageCropUnresolved", "Picture cropping requires known source or goal dimensions.", "Image", action: RtfConversionAction.Flattened);
        }
        builder.Append("<img src=\"");
        builder.Append(EncodeAttribute(source));
        builder.Append('"');
        if (!string.IsNullOrWhiteSpace(image.AltText)) {
            builder.Append(" alt=\"");
            builder.Append(EncodeAttribute(image.AltText!));
            builder.Append('"');
        }

        if (options.IncludeRoundTripMetadata) AppendImageMetadata(builder, image);
        if (crop) {
            builder.Append(" style=\"position:absolute;max-width:none;left:").Append(FormatPoints(-(image.CropLeftTwips ?? 0) * layout.ScaleX / 20d))
                .Append("pt;top:").Append(FormatPoints(-(image.CropTopTwips ?? 0) * layout.ScaleY / 20d))
                .Append("pt;width:").Append(FormatPoints(layout.WidthTwips!.Value * layout.ScaleX / 20d))
                .Append("pt;height:").Append(FormatPoints(layout.HeightTwips!.Value * layout.ScaleY / 20d)).Append("pt\"");
        } else AppendImageSize(builder, image, layout);
        builder.Append('>');
        if (crop) builder.Append("</span>");
    }

    private static string? ResolveImageSource(RtfImage image, RtfHtmlExportOptions options) {
        if (options.ImageSourceResolver != null) {
            string? resolved;
            try {
                resolved = options.ImageSourceResolver(image);
            } catch (Exception exception) {
                options.AddDiagnostic(
                    "RtfHtmlImageSourceResolverFailed",
                    "RTF image source resolution failed.",
                    image.Format.ToString(),
                    exception);
                return null;
            }

            string? safeSource = ResolveHtmlUrl(resolved, options, "RtfHtmlImageSourceRejected", "ImageSourceResolver");
            if (safeSource != null) {
                return safeSource;
            }
        }

        if (options.ImageExportMode == OfficeImageExportMode.None) {
            options.AddDiagnostic(
                "RtfHtmlImageEmbeddingDisabled",
                "RTF image was skipped because no accepted image source was returned and data URI embedding is disabled.",
                image.Format.ToString());
            return null;
        }

        if (image.Data.Length == 0) {
            options.AddDiagnostic(
                "RtfHtmlImageDataMissing",
                "RTF image was skipped because it does not contain image data.",
                image.Format.ToString());
            return null;
        }

        if (image.Data.Length > options.MaxEmbeddedImageBytes) {
            options.AddDiagnostic(
                "RtfHtmlImageEmbeddingLimitExceeded",
                "RTF image was skipped because it exceeds the configured data URI embedding limit.",
                image.Data.Length.ToString(CultureInfo.InvariantCulture),
                action: RtfConversionAction.Blocked);
            return null;
        }

        if (!TryGetImageMediaType(image.Format, out string? mediaType)) {
            options.AddDiagnostic(
                "RtfHtmlImageFormatUnsupported",
                "RTF image was skipped because the image format is not supported by the HTML writer.",
                image.Format.ToString());
            return null;
        }

        return "data:" + mediaType + ";base64," + Convert.ToBase64String(image.Data);
    }

    private static void AppendImageSize(StringBuilder builder, RtfImage image, RtfImageLayout layout) {
        if (image.SourceWidth.HasValue) {
            builder.Append(" width=\"");
            builder.Append(image.SourceWidth.Value.ToString(CultureInfo.InvariantCulture));
            builder.Append('"');
        }

        if (image.SourceHeight.HasValue) {
            builder.Append(" height=\"");
            builder.Append(image.SourceHeight.Value.ToString(CultureInfo.InvariantCulture));
            builder.Append('"');
        }

        if (layout.VisibleWidthTwips.HasValue || layout.VisibleHeightTwips.HasValue) {
            builder.Append(" style=\"");
            if (layout.VisibleWidthTwips.HasValue) {
                builder.Append("width:");
                builder.Append(FormatPoints(layout.VisibleWidthTwips.Value / 20d));
                builder.Append("pt;");
            }

            if (layout.VisibleHeightTwips.HasValue) {
                builder.Append("height:");
                builder.Append(FormatPoints(layout.VisibleHeightTwips.Value / 20d));
                builder.Append("pt;");
            }

            builder.Append('"');
        }
    }

    private static void CloseList(StringBuilder builder, RtfListKind kind) {
        if (kind == RtfListKind.None) {
            return;
        }

        builder.Append(kind == RtfListKind.Decimal ? "</ol>" : "</ul>");
    }

    private static bool TryGetImageMediaType(OfficeImageFormat format, out string? mediaType) {
        switch (format) {
            case OfficeImageFormat.Png:
                mediaType = "image/png";
                return true;
            case OfficeImageFormat.Jpeg:
                mediaType = "image/jpeg";
                return true;
            default:
                mediaType = null;
                return false;
        }
    }

    private static void OpenRunStyle(StringBuilder builder, RtfRun run, RtfDocument document, bool includeRoundTripMetadata, ref int opened) {
        bool hasStyle = TryGetRunStyle(run, document, out string? style);
        if (!hasStyle && !run.StyleId.HasValue && FormatLanguageTag(run.LanguageId) == null && FormatTextDirection(run.Direction) == null) {
            return;
        }

        builder.Append("<span");
        if (includeRoundTripMetadata) {
            AppendRunStyleAttributes(builder, run);
        }
        AppendLanguageDirectionAttributes(builder, run.LanguageId, run.Direction);
        if (hasStyle) {
            builder.Append(" style=\"");
            builder.Append(EncodeAttribute(style!));
            builder.Append('"');
        }

        builder.Append('>');
        opened++;
    }

    private static void CloseRunStyle(StringBuilder builder, RtfRun run, RtfDocument document) {
        if (HasRunSpan(run, document)) {
            builder.Append("</span>");
        }
    }

    private static bool TryGetRunStyle(RtfRun run, RtfDocument document, out string? style) {
        var builder = new StringBuilder();
        if (TryGetFont(document, run.FontId, out RtfFont? font)) {
            builder.Append("font-family:");
            builder.Append(FormatFontFamily(font!.Name));
            builder.Append(';');
        }

        if (run.FontSizePoints.HasValue) {
            builder.Append("font-size:");
            builder.Append(FormatPoints(run.FontSizePoints.Value));
            builder.Append("pt;");
        }

        if (TryGetColor(document, run.ForegroundColorIndex, out RtfColor? foreground)) {
            builder.Append("color:");
            builder.Append(FormatColor(foreground!));
            builder.Append(';');
        }

        int? backgroundIndex = run.CharacterBackgroundColorIndex ?? run.HighlightColorIndex;
        if (TryGetColor(document, backgroundIndex, out RtfColor? background)) {
            builder.Append("background-color:");
            builder.Append(FormatColor(background!));
            builder.Append(';');
        }

        AppendCharacterShadingStyle(builder, run, document);

        AppendCharacterBorderStyle(builder, run.CharacterBorder, document);
        AppendTextDecorationStyle(builder, run, document);
        AppendCapsStyle(builder, run.CapsStyle);
        AppendCharacterEffectsStyle(builder, run);
        AppendCharacterMetricsStyle(builder, run);
        AppendLanguageDirectionStyle(builder, run);

        style = builder.Length == 0 ? null : builder.ToString();
        return style != null;
    }

    private static bool TryGetColor(RtfDocument document, int? index, out RtfColor? color) {
        color = index.HasValue ? document.GetColor(index.Value) : null;
        return color != null;
    }

    private static bool TryGetFont(RtfDocument document, int? id, out RtfFont? font) {
        if (!id.HasValue) {
            font = null;
            return false;
        }

        font = document.Fonts.FirstOrDefault(item => item.Id == id.Value);
        return font != null;
    }

    private static string FormatFontFamily(string fontFamily) {
        return "\"" + fontFamily.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
    }

    private static string FormatPoints(double points) {
        return points.ToString("0.###", CultureInfo.InvariantCulture);
    }

    private static string FormatTableWidth(int width, RtfTableWidthUnit unit) {
        switch (unit) {
            case RtfTableWidthUnit.Percent:
                return FormatPoints(width / 50d) + "%";
            case RtfTableWidthUnit.Auto:
                return "auto";
            default:
                return FormatPoints(width / 20d) + "pt";
        }
    }

    private static string FormatCellVerticalAlignment(OfficeTextVerticalAlignment alignment) {
        switch (alignment) {
            case OfficeTextVerticalAlignment.Center:
                return "middle";
            case OfficeTextVerticalAlignment.Bottom:
                return "bottom";
            default:
                return "top";
        }
    }

    private static string FormatTableAlignment(OfficeHorizontalAlignment alignment) {
        switch (alignment) {
            case OfficeHorizontalAlignment.Center:
                return "center";
            case OfficeHorizontalAlignment.Right:
                return "right";
            default:
                return "left";
        }
    }

    private static string FormatCellBorderStyle(RtfBorderStyle style) {
        switch (style) {
            case RtfBorderStyle.Double:
                return "double";
            case RtfBorderStyle.Dotted:
                return "dotted";
            case RtfBorderStyle.Dashed:
                return "dashed";
            case RtfBorderStyle.None:
                return "none";
            default:
                return "solid";
        }
    }

    private static string FormatParagraphBorderStyle(RtfBorderStyle style) {
        switch (style) {
            case RtfBorderStyle.Double:
                return "double";
            case RtfBorderStyle.Dotted:
                return "dotted";
            case RtfBorderStyle.Dashed:
                return "dashed";
            case RtfBorderStyle.None:
                return "none";
            default:
                return "solid";
        }
    }

    private static string FormatColor(RtfColor color) {
        return "#" + color.Red.ToString("X2", CultureInfo.InvariantCulture) +
               color.Green.ToString("X2", CultureInfo.InvariantCulture) +
               color.Blue.ToString("X2", CultureInfo.InvariantCulture);
    }

    private static string Encode(string value) => WebUtility.HtmlEncode(value);

    private static string EncodeAttribute(string value) => WebUtility.HtmlEncode(value);

    private static string? ResolveHtmlUrl(string? rawUrl, RtfHtmlExportOptions options, string diagnosticCode, string source) {
        if (string.IsNullOrWhiteSpace(rawUrl)) {
            return null;
        }

        string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(rawUrl, null, options.UrlPolicy);
        if (resolved.Length > 0) {
            return resolved;
        }

        options.AddDiagnostic(diagnosticCode, "URL was omitted because it was rejected by the configured HTML URL policy.", source, action: RtfConversionAction.Blocked);
        return null;
    }
}
