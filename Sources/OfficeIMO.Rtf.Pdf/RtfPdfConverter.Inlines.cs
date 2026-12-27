using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    private static void RenderParagraph(RtfDocument document, RtfParagraph paragraph, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state,
        IRtfBlock? previous = null, IRtfBlock? next = null) {
        RecordParagraphFrameDiagnostic(document, paragraph, options, "Paragraph/Frame");
        RecordParagraphBarTabDiagnostic(document, paragraph, options);
        if (RtfPdfMapping.HasPageBreakBefore(document, paragraph)) {
            pdf.PageBreak();
        }

        global::OfficeIMO.OfficeAlignment align = RtfPdfMapping.ToPdfAlign(document.GetParagraphFormatting(paragraph).Alignment);
        List<PdfCore.PdfTextRun> pendingRuns = new List<PdfCore.PdfTextRun>();
        bool emitted = false;
        IRtfBlock? above = EndsApart(previous) ? null : previous;
        AppendListMarker(document, paragraph, pendingRuns, state, options);

        foreach (IRtfInline inline in paragraph.Inlines) {
            switch (inline) {
                case RtfRun run:
                    AppendRun(document, document.Styles.Count > 0 || run.UseDefaultCharacterFormatting
                        ? document.GetRunFormatting(paragraph, run) : run, pendingRuns, options, state);
                    break;
                case RtfBreak rtfBreak when rtfBreak.Kind == RtfBreakKind.Page || rtfBreak.Kind == RtfBreakKind.SoftPage:
                    Flush();
                    emitted = true;
                    pdf.PageBreak();
                    break;
                case RtfBreak rtfBreak when rtfBreak.Kind == RtfBreakKind.Column:
                    Flush();
                    emitted = true;
                    if (state.InColumns) pdf.AddColumnBreak();
                    else pdf.PageBreak();
                    break;
                case RtfBreak:
                    pendingRuns.Add(PdfCore.PdfTextRun.LineBreak());
                    break;
                case RtfField field:
                    AppendParagraphRuns(
                        document,
                        field.Result,
                        pendingRuns,
                        options,
                        state,
                        inheritedLinkUri: field.Hyperlink?.ToString(),
                        inheritedLinkDestinationName: GetFieldLinkDestinationName(field),
                        inheritedLinkContents: field.HyperlinkField?.ScreenTip);
                    break;
                case RtfGeneratedText generatedText:
                    AppendGeneratedText(document, paragraph, generatedText, pendingRuns, options, state);
                    break;
                case RtfImage image:
                    if (pendingRuns.Count > 0) Flush();
                    above = null;
                    emitted = true;
                    RenderImage(image, pdf, options, align);
                    break;
                case RtfObject rtfObject:
                    AddConversionWarning(options, "ObjectFlattened", "Paragraph/Object", "RTF object was flattened to its visible text result.", RtfConversionAction.Flattened);
                    AppendPlainText(rtfObject.ToPlainText(), pendingRuns, state);
                    break;
                case RtfShape shape:
                    AddConversionWarning(options, "ShapeFlattened", "Paragraph/Shape", "RTF shape was flattened to its visible text result.", RtfConversionAction.Flattened);
                    AppendPlainText(shape.ToPlainText(), pendingRuns, state);
                    break;
                case RtfBookmarkMarker marker when marker.Kind == RtfBookmarkMarkerKind.Start:
                    // A destination is a place in the flow, so it goes above the paragraph and leaves its text whole.
                    pdf.Bookmark(marker.Name);
                    break;
            }
        }

        if (pendingRuns.Count > 0 || !emitted) {
            Flush(StartsWithPicture(document, next) ? null : next);
        }

        // Only the first piece of a paragraph parted by breaks or pictures meets the paragraph above, only the last one the paragraph below.
        void Flush(IRtfBlock? below = null) {
            var snapshot = new List<PdfCore.PdfTextRun>(pendingRuns);
            EnsureParagraphLineBoxStrut(document, paragraph, snapshot, state);
            pendingRuns.Clear();
            AddParagraph(document, paragraph, pdf, snapshot, state.FontOptions, options, above, below);
            above = null;
        }
    }

    /// <summary>Keeps empty and control-only source lines' available character boxes without introducing visible text.</summary>
    private static void EnsureParagraphLineBoxStrut(RtfDocument document, RtfParagraph source,
        List<PdfCore.PdfTextRun> runs, PdfRenderState state, int bodyStartIndex = 0) {
        if (!TryGetParagraphLineBoxControlStyle(runs, bodyStartIndex, out PdfCore.PdfTextRun? controlStyle)) return;

        PdfCore.PdfTextRun strut;
        if (controlStyle != null) {
            // Tabs retain their source character formatting. Keep that known
            // box even when wrapping discards their unpainted trailing advance.
            strut = new PdfCore.PdfTextRun(string.Empty, bold: controlStyle.Bold, italic: controlStyle.Italic,
                fontSize: controlStyle.FontSize, standardFont: controlStyle.StandardFont, fontFamily: controlStyle.FontFamily,
                baseline: controlStyle.Baseline);
        } else {
            strut = CreateInheritedStrut();
        }
        strut.IsLineBoxStrut = true;

        // A break sizes its line only when no text precedes it there. A generated note label is
        // not body text, so the controls on the body's first source line size the label's line,
        // read before unsized controls take the trailing control's size below.
        PdfCore.PdfTextRun? labelStrut = null;
        if (bodyStartIndex > 0) {
            PdfCore.PdfTextRun first = GetFirstSourceLineControlStyle(runs, bodyStartIndex) ?? CreateInheritedStrut();
            labelStrut = new PdfCore.PdfTextRun(string.Empty, bold: first.Bold, italic: first.Italic,
                fontSize: first.FontSize, standardFont: first.StandardFont, fontFamily: first.FontFamily,
                baseline: first.Baseline) { IsLineBoxStrut = true };
        }

        // RtfBreak carries no character state. Use only the source defaults
        // or inherited style the existing semantic model can resolve.
        PdfCore.PdfTextRun CreateInheritedStrut() {
            RtfRun inherited = GetParagraphCharacterDefaults(document, source, string.Empty);
            return new PdfCore.PdfTextRun(string.Empty, bold: inherited.Bold, italic: inherited.Italic,
                fontSize: inherited.FontSize, standardFont: state.ResolveFont(inherited.FontId, inherited.Bold, inherited.Italic),
                fontFamily: state.ResolveFontFamily(inherited.FontId));
        }
        if ((strut.FontSize?.ToPoints()) is double sourceSize && sourceSize > 0D &&
            !double.IsNaN(sourceSize) && !double.IsInfinity(sourceSize)) {
            for (int index = bodyStartIndex; index < runs.Count; index++) {
                PdfCore.PdfTextRun control = runs[index];
                if ((control.FontSize?.ToPoints()).HasValue || control.Text.Length == 0) continue;
                // Every blank source line needs its own known font box. A note
                // label before the body must not become a break's fallback size.
                runs[index] = new PdfCore.PdfTextRun(control.Text, bold: strut.Bold,
                    underline: control.Underline, color: control.Color, italic: strut.Italic,
                    strikethrough: control.Strikethrough, fontSize: global::OfficeIMO.OfficeLength.Points(sourceSize), standardFont: strut.StandardFont,
                    linkUri: control.LinkUri, linkContents: control.LinkContents,
                    baseline: strut.Baseline, linkDestinationName: control.LinkDestinationName,
                    tabLeader: control.TabLeader, tabAlignment: control.TabAlignment,
                    backgroundColor: control.BackgroundColor, fontFamily: strut.FontFamily,
                    underlineStyle: control.UnderlineStyle, strikethroughStyle: control.StrikethroughStyle,
                    decorationColor: control.DecorationColor).WithSpacingFrom(control);
            }
        }
        if (labelStrut != null) runs.Insert(bodyStartIndex, labelStrut);
        runs.Add(strut);
    }

    /// <summary>
    /// The largest explicitly sized control on the first source line, up to and including the
    /// control that ends it. Resource admission and painting share it, and it follows the
    /// writer's line-end rule. Null when the first line holds only unsized controls.
    /// </summary>
    private static PdfCore.PdfTextRun? GetFirstSourceLineControlStyle(IReadOnlyList<PdfCore.PdfTextRun> runs, int bodyStartIndex) {
        PdfCore.PdfTextRun? first = null;
        for (int index = bodyStartIndex; index < runs.Count; index++) {
            PdfCore.PdfTextRun control = runs[index];
            if (control.FontSize?.ToPoints() is double size && size > 0D && !double.IsNaN(size) && !double.IsInfinity(size) &&
                size > (first?.FontSize?.ToPoints() ?? 0D)) first = control;
            if (PdfCore.PdfTextLineEnds.Contains(control.Text)) break;
        }
        return first;
    }

    /// <summary>Shares blank-line font selection between resource admission and actual paragraph painting.</summary>
    private static bool TryGetParagraphLineBoxControlStyle(IReadOnlyList<PdfCore.PdfTextRun> runs,
        int bodyStartIndex, out PdfCore.PdfTextRun? controlStyle) {
        controlStyle = null;
        for (int index = bodyStartIndex; index < runs.Count; index++) {
            PdfCore.PdfTextRun run = runs[index];
            if (run.IsLineBoxStrut || run.InlineElement != null ||
                run.Text.Any(character => character is not ('\r' or '\n' or '\t'))) return false;
            if (run.Text.Length > 0 && run.FontSize?.ToPoints() is double size && size > 0D &&
                !double.IsNaN(size) && !double.IsInfinity(size)) controlStyle = run;
        }
        return true;
    }

    private enum PdfInlineProjectionContext { Text, InlinePictures }

    private static void AppendParagraphRuns(RtfDocument document, RtfParagraph paragraph, List<PdfCore.PdfTextRun> runs, RtfPdfExportOptions options, PdfRenderState state, bool collectNotes = true, string? inheritedLinkUri = null, string? inheritedLinkDestinationName = null, string? inheritedLinkContents = null, PdfInlineProjectionContext context = PdfInlineProjectionContext.Text) {
        RecordParagraphFrameDiagnostic(document, paragraph, options, "Paragraph/Frame");
        AppendListMarker(document, paragraph, runs, state, options);
        for (int inlineIndex = 0; inlineIndex < paragraph.Inlines.Count; inlineIndex++) {
            IRtfInline inline = paragraph.Inlines[inlineIndex];
            switch (inline) {
                case RtfRun run:
                    AppendRun(document, document.Styles.Count > 0 || run.UseDefaultCharacterFormatting
                        ? document.GetRunFormatting(paragraph, run) : run, runs, options, state, collectNotes,
                        inheritedLinkUri, inheritedLinkDestinationName, inheritedLinkContents);
                    break;
                case RtfBreak:
                    runs.Add(PdfCore.PdfTextRun.LineBreak());
                    break;
                case RtfField field:
                    string? fieldLinkUri = field.Hyperlink?.ToString();
                    AppendParagraphRuns(
                        document,
                        field.Result,
                        runs,
                        options,
                        state,
                        collectNotes,
                        fieldLinkUri ?? inheritedLinkUri,
                        fieldLinkUri == null ? GetFieldLinkDestinationName(field) ?? inheritedLinkDestinationName : null,
                        field.HyperlinkField?.ScreenTip ?? inheritedLinkContents,
                        context);
                    break;
                case RtfGeneratedText generatedText:
                    AppendGeneratedText(document, paragraph, generatedText, runs, options, state, collectNotes);
                    break;
                case RtfImage image when context == PdfInlineProjectionContext.InlinePictures:
                    AppendInlineImage(image, runs, options, paragraph, inlineIndex);
                    break;
                case RtfObject rtfObject:
                    AddConversionWarning(options, "ObjectFlattened", "Inline/Object", "RTF object was flattened to its visible text result.", RtfConversionAction.Flattened);
                    AppendPlainText(rtfObject.ToPlainText(), runs, state);
                    break;
                case RtfShape shape:
                    AddConversionWarning(options, "ShapeFlattened", "Inline/Shape", "RTF shape was flattened to its visible text result.", RtfConversionAction.Flattened);
                    AppendPlainText(shape.ToPlainText(), runs, state);
                    break;
            }
        }
    }

    private static void AppendRun(RtfDocument document, RtfRun run, List<PdfCore.PdfTextRun> runs, RtfPdfExportOptions options, PdfRenderState state, bool collectNotes = true, string? inheritedLinkUri = null, string? inheritedLinkDestinationName = null, string? inheritedLinkContents = null) {
        if (run.Hidden && !options.Includes(RtfPdfContent.HiddenText)) {
            AddConversionWarning(
                options,
                "HiddenTextSkipped",
                "Run",
                "An RTF hidden text run was skipped because IncludeHiddenText is false.",
                new Dictionary<string, string> {
                    ["Length"] = (run.Text ?? string.Empty).Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                });
            return;
        }

        ReportUnsupportedRunFormatting(run, options);

        string text = run.Text ?? string.Empty;
        if (collectNotes && run.Note != null) {
            state.AddNote(run.Note, text);
        }

        if (text.Length == 0) {
            return;
        }

        global::OfficeIMO.OfficeColor? foreground = RtfPdfMapping.ToPdfColor(document, run.ForegroundColorIndex);
        global::OfficeIMO.OfficeColor? background = RtfPdfMapping.ToPdfColor(document, run.HighlightColorIndex)
            ?? RtfPdfMapping.ToPdfColor(document, run.CharacterBackgroundColorIndex);
        PdfCore.PdfStandardFont? font = state.ResolveFont(run.FontId, run.Bold, run.Italic);
        string? linkUri = run.Hyperlink?.ToString() ?? inheritedLinkUri;
        string? linkDestinationName = run.Hyperlink == null && linkUri == null ? inheritedLinkDestinationName : null;
        string? linkContents = (linkUri != null || linkDestinationName != null) && run.Hyperlink == null ? inheritedLinkContents : null;

        PdfCore.PdfRunEffects? effects = CreateRunEffects(document, run);
        foreach ((string segment, OfficeLength? size) in GetCasedSegments(text, run, state.FontOptions.DefaultFontSize)) {
            // Spaces alone cannot carry a link.
            bool linked = !string.IsNullOrWhiteSpace(segment);
            var pdfRun = new PdfCore.PdfTextRun(
                segment,
                bold: run.Bold,
                underlineStyle: run.UnderlineStyle <= OfficeTextDecorationStyle.Words ? run.UnderlineStyle : OfficeTextDecorationStyle.Single,
                decorationColor: run.Underline && !run.Strikethrough ? RtfPdfMapping.ToPdfColor(document, run.UnderlineColorIndex) : null,
                color: foreground,
                italic: run.Italic,
                strikethroughStyle: run.RevisionKind == RtfRevisionKind.Deleted && !run.Strikethrough ? OfficeTextDecorationStyle.Single : run.StrikethroughStyle,
                fontSize: size,
                standardFont: font,
                fontFamily: state.ResolveFontFamily(run.FontId),
                linkUri: linked ? linkUri : null,
                linkContents: linked ? linkContents : null,
                baseline: RtfPdfMapping.ToPdfBaseline(run.VerticalPosition),
                linkDestinationName: linked ? linkDestinationName : null,
                backgroundColor: background);
            if (run.KerningHalfPoints is > 0) {
                double fontSize = (run.FontSize ?? state.FontOptions.DefaultFontSize).ToPoints();
                pdfRun = pdfRun.WithFeatureSettings(state.FontOptions.DefaultTextFeatureSettings.With("kern",
                    fontSize >= run.KerningHalfPoints.Value / 2D ? 1 : 0));
            }
            if (run.CharacterSpacingTwips is int spacing && spacing != 0) pdfRun = pdfRun.WithCharacterSpacing(OfficeLength.Points(RtfPdfMapping.TwipsToPoints(spacing)));
            if (run.CharacterScalePercent is > 0 and not 100) pdfRun = pdfRun.WithHorizontalTextScaling(run.CharacterScalePercent.Value);
            pdfRun.Effects = effects;
            if (run.CharacterOffsetHalfPoints is int offset && offset != 0) pdfRun.BaselineShift = offset / 2D;
            runs.Add(pdfRun);
        }
    }

    /// <summary>Applies capitals. Small capitals split the text where lowercase letters take the smaller size.</summary>
    private static IEnumerable<(string Text, OfficeLength? Size)> GetCasedSegments(string text, RtfRun run, OfficeLength defaultSize) {
        if (run.CapsStyle != RtfCapsStyle.SmallCaps) {
            yield return (run.CapsStyle == RtfCapsStyle.Caps ? text.ToUpperInvariant() : text, run.FontSize);
            yield break;
        }
        // Word sets small capitals at four fifths of the size, to the nearest half point.
        OfficeLength small = OfficeLength.Points(Math.Max(0.5D,
            Math.Round((run.FontSize ?? defaultSize).ToPoints() * 1.6D, MidpointRounding.AwayFromZero) / 2D));
        int start = 0;
        for (int index = 1; index <= text.Length; index++) {
            if (index < text.Length && IsSmall(text[index]) == IsSmall(text[start])) continue;
            yield return (text.Substring(start, index - start).ToUpperInvariant(), IsSmall(text[start]) ? small : run.FontSize);
            start = index;
        }

        static bool IsSmall(char character) => char.IsLower(character) || character == ' ';
    }

    private static PdfCore.PdfRunEffects? CreateRunEffects(RtfDocument document, RtfRun run) {
        RtfCharacterBorder border = run.CharacterBorder;
        bool bordered = border.Style != RtfBorderStyle.None;
        if (!bordered && !run.Outline && !run.Shadow) return null;
        return new PdfCore.PdfRunEffects {
            BorderColor = bordered ? RtfPdfMapping.ToPdfColor(document, border.ColorIndex) ?? OfficeColor.Black : null,
            BorderWidth = border.Width is { } width && width > OfficeLength.Zero ? width.ToPoints() : 0.5D,
            BorderDashStyle = RtfPdfMapping.ToPdfDashStyle(border.Style),
            BorderLineStyle = border.Style == RtfBorderStyle.Double ? PdfCore.PdfCellBorderLineStyle.TwoLine : PdfCore.PdfCellBorderLineStyle.Standard,
            Outline = run.Outline,
            Shadow = run.Shadow
        };
    }

    private static void ReportUnsupportedRunFormatting(RtfRun run, RtfPdfExportOptions options) {
        var features = new List<string>();
        if (run.Hidden && options.Includes(RtfPdfContent.HiddenText)) features.Add("hidden-visibility");
        // PDF shares one decoration color between the underline and strike.
        if (run.UnderlineStyle > OfficeTextDecorationStyle.Words
            || (run.Underline && run.Strikethrough && run.UnderlineColorIndex is > 0)) features.Add("underline-style-or-color");
        if (run.Emboss || run.Imprint) {
            features.Add("text-effects");
        }
        if (run.HighlightColorIndex.HasValue && run.CharacterBackgroundColorIndex.HasValue) {
            features.Add("overlapping-background-colors");
        }
        if (run.CharacterShadingForegroundColorIndex.HasValue || run.CharacterShadingPatternPercent.HasValue
            || run.CharacterShadingPattern != RtfShadingPattern.None) features.Add("character-shading");
        if (run.StyleId.HasValue || run.Direction.HasValue || run.LanguageId.HasValue) {
            features.Add("style-direction-or-language");
        }
        if (run.RevisionKind != RtfRevisionKind.None || run.RevisionAuthorIndex.HasValue
            || run.RevisionTimestampValue.HasValue || run.CharacterRevisionSaveId.HasValue
            || run.InsertionRevisionSaveId.HasValue || run.DeletionRevisionSaveId.HasValue) {
            features.Add("revision-metadata");
        }
        if (features.Count == 0) return;
        AddConversionWarning(
            options,
            "RunFormattingFlattened",
            "Run",
            "RTF run formatting outside the PDF text-run subset was flattened.",
            RtfConversionAction.Flattened,
            new Dictionary<string, string> { ["Features"] = string.Join(",", features) });
    }

    private static string? GetFieldLinkDestinationName(RtfField field) {
        if (field.Hyperlink != null || string.IsNullOrWhiteSpace(field.HyperlinkField?.SubAddress)) {
            return null;
        }

        return field.HyperlinkField!.SubAddress;
    }

    private static void AppendPlainText(string text, List<PdfCore.PdfTextRun> runs, PdfRenderState state) {
        if (!string.IsNullOrEmpty(text)) {
            runs.Add(state.CreateDefaultRun(text));
        }
    }

    private static void AppendGeneratedText(RtfDocument document, RtfParagraph paragraph, RtfGeneratedText generatedText,
        List<PdfCore.PdfTextRun> runs, RtfPdfExportOptions options, PdfRenderState state, bool collectNotes = true) {
        string text = generatedText.ToPlainText();
        if (collectNotes && generatedText.Note != null) {
            state.AddNote(generatedText.Note, text);
        }

        AppendRun(document, GetParagraphCharacterDefaults(document, paragraph, text), runs, options, state, collectNotes: false);
    }

    // Generated controls and empty paragraphs cannot carry local run properties.
    // Preserve their explicit style, then fill only missing values from parsed RTF defaults.
    private static RtfRun GetParagraphCharacterDefaults(RtfDocument document, RtfParagraph paragraph, string text) {
        RtfRun run = document.GetRunFormatting(paragraph, new RtfRun(text));
        if (paragraph.UseParsedParagraphDefaults) {
            RtfRun defaults = document.GetRunFormatting(paragraph, new RtfRun(text) { UseDefaultCharacterFormatting = true });
            run.FontId ??= defaults.FontId;
            run.FontSize ??= defaults.FontSize;
            run.ForegroundColorIndex ??= defaults.ForegroundColorIndex;
            run.HighlightColorIndex ??= defaults.HighlightColorIndex;
        }
        return run;
    }

    private static void AppendListMarker(RtfDocument document, RtfParagraph paragraph, List<PdfCore.PdfTextRun> runs, PdfRenderState state, RtfPdfExportOptions options) {
        RtfListMarker? marker = state.NextListMarker(paragraph);
        if (marker == null) return;
        if (!marker.IsNumberFormatSupported) AddConversionWarning(options, "ListNumberFormatFlattened", "Paragraph/List", "The requested numbering format was represented by decimal marker text.", RtfConversionAction.Flattened);
        RtfListLevel level = marker.Formatting.Level;
        PdfCore.PdfTextRun? picture = level.Picture == null ? null : CreateMarkerPicture(marker.Formatting, ResolveListMarkerFormat(document, paragraph, marker), options, state);
        if ((level.PictureIndex.HasValue || level.Picture != null) && picture == null) AddConversionWarning(options, "ListPictureFlattened", "Paragraph/List", "The picture bullet was represented by its text marker.", RtfConversionAction.Flattened);
        if (marker.Text.Length == 0 && picture == null) return;
        RtfRun format = ResolveListMarkerFormat(document, paragraph, marker);
        if (picture != null) runs.Add(picture);
        else if (format.Text.Length > 0) AppendRun(document, format, runs, options, state, collectNotes: false);
        if (marker.Separator.Length == 0) return;
        // The space after the marker belongs to it but carries none of its decoration.
        runs.Add(new PdfCore.PdfTextRun(marker.Separator, fontSize: format.FontSize,
            standardFont: state.ResolveFont(format.FontId, bold: false, italic: false), fontFamily: state.ResolveFontFamily(format.FontId)));
    }

    private static PdfCore.PdfTextRun? CreateMarkerPicture(RtfListFormatting formatting, RtfRun format, RtfPdfExportOptions options, PdfRenderState state) {
        RtfImage picture = formatting.AuthoredPicture!;
        double fontSize = (format.FontSize ?? state.FontOptions.DefaultFontSize).ToPoints();
        var key = (picture, fontSize, formatting.Level.PictureNoSize);
        if (!state.MarkerPictures.TryGetValue(key, out PdfCore.PdfInlineImage? image)) {
            if (state.UnsupportedMarkerSources.Contains(picture)) return null;
            if (!state.MarkerSources.TryGetValue(picture, out var source)) {
                if (RtfListPictures.ResolveLayout(picture) is not { } layout ||
                    !TryGetRenderableImage(picture, options, "Paragraph/List/Picture", out byte[] bytes, layout)) {
                    state.UnsupportedMarkerSources.Add(picture);
                    return null;
                }
                state.MarkerSources.Add(picture, source = (layout, bytes));
            }
            if ((state.RemainingMarkerBytes -= source.Bytes.LongLength) < 0 || state.MarkerPictures.Count >= 4096)
                throw new System.IO.InvalidDataException("RTF picture bullets exceed the PDF image limit.");
            (double width, double height) = RtfListPictures.GetSize(formatting.Level, source.Layout, fontSize);
            image = new PdfCore.PdfInlineImage(source.Bytes, OfficeLength.Points(width), OfficeLength.Points(height), GetImageStyle(picture, source.Layout), baselineOffset: OfficeLength.Zero);
            state.MarkerPictures.Add(key, image);
        }
        return image == null ? null : PdfCore.PdfTextRun.Inline(image);
    }

    /// <summary>The marker takes the face and size of the text it shares the line with, and the emphasis of the paragraph's style.</summary>
    private static RtfRun ResolveListMarkerFormat(RtfDocument document, RtfParagraph paragraph, RtfListMarker marker) {
        RtfRun format = GetParagraphCharacterDefaults(document, paragraph, string.Empty);
        RtfRun? firstRun = paragraph.Inlines.OfType<RtfRun>().FirstOrDefault(run => !string.IsNullOrEmpty(run.Text));
        if (firstRun != null) {
            RtfRun text = document.Styles.Count > 0 || firstRun.UseDefaultCharacterFormatting
                ? document.GetRunFormatting(paragraph, firstRun) : firstRun;
            format.FontId = text.FontId;
            format.FontSize = text.FontSize;
        }
        return RtfListMarkerFormatting.Resolve(document, paragraph, marker, format);
    }
}
