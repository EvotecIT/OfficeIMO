using System.Text;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal static partial class ExcelRangeImageRenderer {
        private const double CellTextFontSize = 11D;
        private const double CellTextHorizontalPadding = 3D;
        private const double CellTextVerticalPadding = 1D;
        private const double CellTextLineHeightFactor = 1.2D;
        private static readonly OfficeColor HyperlinkHintColor = OfficeColor.FromRgb(5, 99, 193);

        /// <returns>When the paint is captured, the text that was drawn without what the cell hides.</returns>
        private static string DrawRasterCellText(
            OfficeRasterCanvas canvas,
            ExcelVisualCell cell,
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            double scale,
            IReadOnlyDictionary<string, ExcelVisualCell> cellsByAddress,
            IReadOnlyDictionary<string, ExcelVisualConditionalDataBar> dataBars,
            IReadOnlyDictionary<string, ExcelVisualConditionalIcon> conditionalIcons,
            List<OfficeDiagnostic>? diagnostics) {
            if (string.IsNullOrEmpty(cell.Text)) {
                return string.Empty;
            }

            if (dataBars.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalDataBar? dataBar) && !dataBar.ShowValue) {
                return string.Empty;
            }

            CellTextViewport viewport = ResolveCellTextViewport(cell, snapshot, scale, cellsByAddress);
            if (conditionalIcons.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalIcon? conditionalIcon)) {
                if (!conditionalIcon.ShowValue) {
                    return string.Empty;
                }

                viewport = ReserveConditionalIconTextSpace(viewport, conditionalIcon, scale);
            }

            double x = viewport.X;
            double y = viewport.Y;
            double w = viewport.Width;
            double h = viewport.Height;
            double paddingX = CellTextHorizontalPadding * scale;
            double paddingY = CellTextVerticalPadding * scale;
            double availableHeight = Math.Max(1D, h - (paddingY * 2D));
            double fontSize = ResolveCellFontSize(cell.Style, scale);
            double minimumFontSize = Math.Max(1D, scale);
            bool stacked = IsStackedTextRotation(cell.Style.TextRotation);
            double rotationDegrees = stacked ? 0D : ResolveExcelTextRotationDegrees(cell.Style.TextRotation, snapshot, cell, diagnostics);
            bool rotated = Math.Abs(rotationDegrees) > 0.0001D;
            CellTextInsets textInsets = ResolveCellTextInsets(cell, fontSize, paddingX, w, rotated || stacked);
            if (IsCellTextAnchorOccludedByDrawingLayer(cell, snapshot, viewport, textInsets, scale)) {
                AddCellTextOccludedByDrawingDiagnostic(snapshot, cell, diagnostics);
                return string.Empty;
            }

            double availableWidth = Math.Max(1D, w - textInsets.Left - textInsets.Right);
            bool richTextSupported = IsRichTextRenderingSupported(cell, rotated);
            string fontFamily = ResolveCellFontFamily(cell.Style);
            OfficeTextBlockRenderPlan plan = CreateCellTextRenderPlan(
                cell,
                x + textInsets.Left,
                y + paddingY,
                availableWidth,
                availableHeight,
                fontSize,
                minimumFontSize,
                rotationDegrees,
                stacked,
                OfficeTextOverflowBehavior.Clip,
                (text, size) => canvas.MeasureText(text, size, fontFamily),
                scale);
            OfficeTextBlockLayout layout = plan.Layout;
            if (layout.Lines.Count == 0) {
                return string.Empty;
            }

            using (canvas.PushClipRectangle(x, y, w, h)) {
                if (cell.RichTextRuns.Count > 0 || HasAdvancedCellTypography(cell)) {
                    if (richTextSupported && TryDrawRasterRichText(canvas, cell, options, scale, x, y, w, h, textInsets.Left, paddingY, availableWidth, availableHeight, rotationDegrees, stacked, out OfficeRichTextBlockLayout richLayout)) {
                        AddRichTextFontFamilyFallbackDiagnostics(snapshot, cell, options.Fonts, diagnostics);
                        AddTextClippingDiagnosticIfNeeded(richLayout, snapshot, cell, diagnostics);
                        if (rotated || stacked) {
                            AddRotatedTextApproximationDiagnostic(snapshot, cell, diagnostics);
                        }

                        return canvas.CapturesTextPaint
                            ? OfficeTextLayoutEngine.GetVisibleText(richLayout, cell.Text, availableWidth, new OfficeRichTextMeasurement(canvas.MeasureText))
                            : string.Empty;
                    }

                    AddRichTextLayoutApproximationDiagnostic(snapshot, cell, diagnostics);
                }

                AddCellFontFamilyFallbackDiagnosticIfNeeded(snapshot, cell, options.Fonts, diagnostics);
                AddTextClippingDiagnosticIfNeeded(layout, snapshot, cell, diagnostics);
                string visibleText = canvas.CapturesTextPaint
                    ? OfficeTextLayoutEngine.GetVisibleText(layout, cell.Text, plan.Width, (text, size) => canvas.MeasureText(text, size, fontFamily))
                    : string.Empty;
                if (stacked) {
                    AddRotatedTextApproximationDiagnostic(snapshot, cell, diagnostics);
                    OfficeTextBlockRenderer.DrawRasterTextBlock(
                        canvas,
                        plan.Layout,
                        plan.Left,
                        plan.Top,
                        plan.Width,
                        plan.Height,
                        ResolveCellTextColor(cell, options),
                        plan.HorizontalAlignment,
                        plan.VerticalAlignment,
                        cell.Style.Bold,
                        cell.Style.Italic,
                        ShouldUnderlineText(cell, options),
                        fontFamily: fontFamily);
                    return visibleText;
                }

                OfficeColor color = ResolveCellTextColor(cell, options);
                bool bold = cell.Style.Bold;
                bool italic = cell.Style.Italic;
                bool underline = ShouldUnderlineText(cell, options);
                if (rotated) {
                    AddRotatedTextApproximationDiagnostic(snapshot, cell, diagnostics);
                    double centerX = x + (w / 2D);
                    double centerY = y + (h / 2D);
                    OfficeTextBlockRenderPlan rotatedPlan = CreateCenteredRotatedCellTextPlan(layout, centerX, centerY, plan.Width);
                    OfficeTextBlockRenderer.DrawRasterTextBox(
                        canvas,
                        rotatedPlan,
                        color,
                        bold,
                        italic,
                        underline,
                        rotationDegrees: rotationDegrees,
                        rotationCenterX: centerX,
                        rotationCenterY: centerY,
                        fontFamily: fontFamily);
                    return visibleText;
                }

                OfficeTextBlockRenderer.DrawRasterTextBlock(
                    canvas,
                    plan.Layout,
                    plan.Left,
                    plan.Top,
                    plan.Width,
                    plan.Height,
                    color,
                    plan.HorizontalAlignment,
                    plan.VerticalAlignment,
                    bold,
                    italic,
                    underline,
                    fontFamily: fontFamily);
                return visibleText;
            }
        }

        private static void AppendSvgCellText(
            StringBuilder builder,
            ExcelVisualCell cell,
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            OfficeRasterCanvas textMeasurer,
            OfficeSvgOutlineShapes? outlineShapes,
            IReadOnlyDictionary<string, ExcelVisualCell> cellsByAddress,
            IReadOnlyDictionary<string, ExcelVisualConditionalDataBar> dataBars,
            IReadOnlyDictionary<string, ExcelVisualConditionalIcon> conditionalIcons,
            List<OfficeDiagnostic>? diagnostics) {
            if (string.IsNullOrEmpty(cell.Text)) {
                return;
            }

            double scale = options.Scale;
            if (outlineShapes != null && TryAppendSvgCellOutlines(builder, cell, snapshot, options, textMeasurer, outlineShapes, cellsByAddress, dataBars, conditionalIcons, diagnostics)) {
                return;
            }

            if (dataBars.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalDataBar? dataBar) && !dataBar.ShowValue) {
                return;
            }

            CellTextViewport viewport = ResolveCellTextViewport(cell, snapshot, scale, cellsByAddress);
            if (conditionalIcons.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalIcon? conditionalIcon)) {
                if (!conditionalIcon.ShowValue) {
                    return;
                }

                viewport = ReserveConditionalIconTextSpace(viewport, conditionalIcon, scale);
            }

            double x = viewport.X;
            double y = viewport.Y;
            double w = viewport.Width;
            double h = viewport.Height;
            double paddingX = CellTextHorizontalPadding * scale;
            double paddingY = CellTextVerticalPadding * scale;
            double availableHeight = Math.Max(1D, h - (paddingY * 2D));
            double fontSize = ResolveCellFontSize(cell.Style, scale);
            double minimumFontSize = Math.Max(1D, scale);
            bool stacked = IsStackedTextRotation(cell.Style.TextRotation);
            double rotationDegrees = stacked ? 0D : ResolveExcelTextRotationDegrees(cell.Style.TextRotation, snapshot, cell, diagnostics);
            bool rotated = Math.Abs(rotationDegrees) > 0.0001D;
            CellTextInsets textInsets = ResolveCellTextInsets(cell, fontSize, paddingX, w, rotated || stacked);
            if (IsCellTextAnchorOccludedByDrawingLayer(cell, snapshot, viewport, textInsets, scale)) {
                AddCellTextOccludedByDrawingDiagnostic(snapshot, cell, diagnostics);
                return;
            }

            double availableWidth = Math.Max(1D, w - textInsets.Left - textInsets.Right);
            bool richTextSupported = IsRichTextRenderingSupported(cell, rotated);
            string fontFamily = ResolveCellFontFamily(cell.Style);
            OfficeTextBlockRenderPlan plan = CreateCellTextRenderPlan(
                cell,
                x + textInsets.Left,
                y + paddingY,
                availableWidth,
                availableHeight,
                fontSize,
                minimumFontSize,
                rotationDegrees,
                stacked,
                OfficeTextOverflowBehavior.Ellipsis,
                (text, size) => MeasureSvgText(textMeasurer, text, size, fontFamily),
                scale);
            OfficeTextBlockLayout layout = plan.Layout;
            if (layout.Lines.Count == 0) {
                return;
            }

            if (cell.RichTextRuns.Count > 0 || HasAdvancedCellTypography(cell)) {
                if (richTextSupported && TryAppendSvgRichText(builder, cell, options, x, y, w, h, textInsets.Left, paddingY, availableWidth, availableHeight, rotationDegrees, stacked, textMeasurer.MeasureText, out OfficeRichTextBlockLayout richLayout)) {
                    AddRichTextFontFamilyFallbackDiagnostics(snapshot, cell, options.Fonts, diagnostics);
                    AddTextClippingDiagnosticIfNeeded(richLayout, snapshot, cell, diagnostics);
                    if (rotated || stacked) {
                        AddRotatedTextApproximationDiagnostic(snapshot, cell, diagnostics);
                    }

                    return;
                }

                AddRichTextLayoutApproximationDiagnostic(snapshot, cell, diagnostics);
            }

            AddCellFontFamilyFallbackDiagnosticIfNeeded(snapshot, cell, options.Fonts, diagnostics);
            AddTextClippingDiagnosticIfNeeded(layout, snapshot, cell, diagnostics);
            OfficeColor color = ResolveCellTextColor(cell, options);
            string clipId = CellTextClipId(cell);

            builder.AppendRectClipPathDefinition(clipId, x, y, w, h);
            builder.Append("<g").AppendClipPathReference(clipId).Append(">");
            if (stacked) {
                AddRotatedTextApproximationDiagnostic(snapshot, cell, diagnostics);
                builder.AppendSvgTextBlock(
                    plan.Layout,
                    plan.Left,
                    plan.Top,
                    plan.Width,
                    plan.Height,
                    color,
                    fontFamily,
                    plan.HorizontalAlignment,
                    plan.VerticalAlignment,
                    cell.Style.Bold,
                    cell.Style.Italic,
                    ShouldUnderlineText(cell, options));

                builder.Append("</g>");
                return;
            }

            if (rotated) {
                AddRotatedTextApproximationDiagnostic(snapshot, cell, diagnostics);
                double centerX = x + (w / 2D);
                double centerY = y + (h / 2D);
                OfficeTextBlockRenderPlan rotatedPlan = CreateCenteredRotatedCellTextPlan(layout, centerX, centerY, plan.Width);
                builder.AppendSvgTextBlock(
                    rotatedPlan.Layout,
                    rotatedPlan.Left,
                    rotatedPlan.Top,
                    rotatedPlan.Width,
                    rotatedPlan.Height,
                    color,
                    fontFamily,
                    rotatedPlan.HorizontalAlignment,
                    rotatedPlan.VerticalAlignment,
                    cell.Style.Bold,
                    cell.Style.Italic,
                    ShouldUnderlineText(cell, options),
                    rotationDegrees,
                    centerX,
                    centerY);
                builder.Append("</g>");
                return;
            }

            builder.AppendSvgTextBlock(
                plan.Layout,
                plan.Left,
                plan.Top,
                plan.Width,
                plan.Height,
                color,
                fontFamily,
                plan.HorizontalAlignment,
                plan.VerticalAlignment,
                cell.Style.Bold,
                cell.Style.Italic,
                ShouldUnderlineText(cell, options));

            builder.Append("</g>");
        }

        // The raster painter lays out the cell, so the outlines wrap, spill and end where the PNG text does.
        private static bool TryAppendSvgCellOutlines(
            StringBuilder builder,
            ExcelVisualCell cell,
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            OfficeRasterCanvas textMeasurer,
            OfficeSvgOutlineShapes outlineShapes,
            IReadOnlyDictionary<string, ExcelVisualCell> cellsByAddress,
            IReadOnlyDictionary<string, ExcelVisualConditionalDataBar> dataBars,
            IReadOnlyDictionary<string, ExcelVisualConditionalIcon> conditionalIcons,
            List<OfficeDiagnostic>? diagnostics) {
            var reported = diagnostics == null ? null : new List<OfficeDiagnostic>();
            CellTextViewport viewport = ResolveCellTextViewport(cell, snapshot, options.Scale, cellsByAddress);
            if (conditionalIcons.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalIcon? icon)) {
                viewport = ReserveConditionalIconTextSpace(viewport, icon, options.Scale);
            }

            bool written = OfficeDrawingSvgExporter.TryAppendTextOutlines(
                builder,
                textMeasurer,
                canvas => {
                    reported?.Clear();
                    return DrawRasterCellText(canvas, cell, snapshot, options, options.Scale, cellsByAddress, dataBars, conditionalIcons, reported);
                },
                (viewport.X, viewport.Y, viewport.Width, viewport.Height),
                CellTextClipId(cell),
                outlineShapes,
                diagnostics,
                snapshot.SheetName + "!" + snapshot.Range);
            if (written && reported != null) diagnostics!.AddRange(reported);
            return written;
        }

        private static string CellTextClipId(ExcelVisualCell cell) =>
            "xl-text-" + cell.Row.ToString(System.Globalization.CultureInfo.InvariantCulture) + "-" + cell.Column.ToString(System.Globalization.CultureInfo.InvariantCulture);

        private static OfficeTextBlockRenderPlan CreateCellTextRenderPlan(
            ExcelVisualCell cell,
            double left,
            double top,
            double availableWidth,
            double availableHeight,
            double fontSize,
            double minimumFontSize,
            double rotationDegrees,
            bool stacked,
            OfficeTextOverflowBehavior overflowBehavior,
            Func<string?, double, double> measure,
            double scale) {
            if (scale != 1D) {
                return CreateCellTextRenderPlan(cell, left / scale, top / scale, availableWidth / scale, availableHeight / scale,
                    fontSize / scale, minimumFontSize / scale, rotationDegrees, stacked, overflowBehavior,
                    (text, size) => measure(text, size * scale) / scale, scale: 1D).Scale(scale);
            }

            bool rotated = Math.Abs(rotationDegrees) > 0.0001D;
            OfficeTextVerticalAlignment verticalAlignment = rotated
                ? OfficeTextVerticalAlignment.Top
                : ResolveTextVerticalAlignment(cell.Style.VerticalAlignmentToken);
            if (stacked) {
                return OfficeTextBlockRenderPlan.CreateStackedTextBlockFromRectangle(
                    cell.Text,
                    fontSize,
                    left,
                    top,
                    availableWidth,
                    availableHeight,
                    measure,
                    OfficeAlignment.Center,
                    verticalAlignment,
                    CellTextLineHeightFactor,
                    minimumFontSize,
                    shrinkToFit: cell.Style.ShrinkToFit);
            }

            double lineHeight = Math.Ceiling(fontSize * CellTextLineHeightFactor);
            double layoutWidth = rotated
                ? OfficeTextLayoutEngine.ResolveRotatedTextWidthLimit(availableWidth, availableHeight, lineHeight, rotationDegrees)
                : availableWidth;
            double layoutHeight = rotated ? Math.Max(availableWidth, availableHeight) : availableHeight;
            OfficeAlignment alignment = rotated
                ? OfficeAlignment.Center
                : ResolveCellTextAlignment(cell);
            return OfficeTextBlockRenderPlan.CreateTextBlockFromRectangle(
                cell.Text,
                fontSize,
                left,
                top,
                layoutWidth,
                layoutHeight,
                measure,
                alignment,
                verticalAlignment,
                CellTextLineHeightFactor,
                minimumFontSize,
                wrap: cell.Style.WrapText,
                forceSingleLine: rotated,
                shrinkToFit: cell.Style.ShrinkToFit,
                overflowBehavior: overflowBehavior);
        }

        private static CellTextInsets ResolveCellTextInsets(ExcelVisualCell cell, double fontSize, double basePadding, double viewportWidth, bool transformedText) {
            if (transformedText || !cell.Style.Indent.HasValue || cell.Style.Indent.Value == 0U) {
                return new CellTextInsets(basePadding, basePadding);
            }

            double indent = Math.Min(Math.Max(0D, viewportWidth - (basePadding * 2D)), cell.Style.Indent.Value * fontSize);
            OfficeAlignment alignment = ResolveCellTextAlignment(cell);
            if (alignment == OfficeAlignment.Right) {
                return new CellTextInsets(basePadding, basePadding + indent);
            }

            if (alignment == OfficeAlignment.Center) {
                return new CellTextInsets(basePadding, basePadding);
            }

            return new CellTextInsets(basePadding + indent, basePadding);
        }

        private static bool TryDrawRasterRichText(
            OfficeRasterCanvas canvas,
            ExcelVisualCell cell,
            ExcelImageExportOptions options,
            double scale,
            double x,
            double y,
            double w,
            double h,
            double paddingX,
            double paddingY,
            double availableWidth,
            double availableHeight,
            double rotationDegrees,
            bool stacked,
            out OfficeRichTextBlockLayout layout) {
            bool rotated = Math.Abs(rotationDegrees) > 0.0001D;
            if (!TryBuildRichTextLayout(cell, options, scale, availableWidth, availableHeight, rotationDegrees, stacked, OfficeTextOverflowBehavior.Clip, canvas.MeasureText, out layout)) {
                return false;
            }

            double centerX = x + (w / 2D);
            double centerY = y + (h / 2D);
            OfficeAlignment alignment = (rotated || stacked) ? OfficeAlignment.Center : ResolveCellTextAlignment(cell);
            double layoutWidth = rotated ? Math.Max(availableWidth, availableHeight) : availableWidth;
            double left = rotated ? centerX - (layoutWidth / 2D) : x + paddingX;
            double top = rotated ? centerY - (layout.Height / 2D) : y + paddingY;
            double height = rotated ? layout.Height : availableHeight;
            OfficeTextBlockRenderer.DrawRasterRichTextBlock(
                canvas,
                layout,
                left,
                top,
                layoutWidth,
                height,
                alignment,
                rotated ? OfficeTextVerticalAlignment.Top : ResolveTextVerticalAlignment(cell.Style.VerticalAlignmentToken),
                rotationDegrees,
                centerX,
                centerY);

            return true;
        }

        private static bool TryAppendSvgRichText(
            StringBuilder builder,
            ExcelVisualCell cell,
            ExcelImageExportOptions options,
            double x,
            double y,
            double w,
            double h,
            double paddingX,
            double paddingY,
            double availableWidth,
            double availableHeight,
            double rotationDegrees,
            bool stacked,
            Func<string?, double, string?, OfficeFontStyle, double> measure,
            out OfficeRichTextBlockLayout layout) {
            bool rotated = Math.Abs(rotationDegrees) > 0.0001D;
            if (!TryBuildRichTextLayout(cell, options, options.Scale, availableWidth, availableHeight, rotationDegrees, stacked, OfficeTextOverflowBehavior.Ellipsis, measure, out layout)) {
                return false;
            }

            double centerX = x + (w / 2D);
            double centerY = y + (h / 2D);
            OfficeAlignment alignment = (rotated || stacked) ? OfficeAlignment.Center : ResolveCellTextAlignment(cell);
            double layoutWidth = rotated ? Math.Max(availableWidth, availableHeight) : availableWidth;
            double left = rotated ? centerX - (layoutWidth / 2D) : x + paddingX;
            double top = rotated ? centerY - (layout.Height / 2D) : y + paddingY;
            string clipId = CellTextClipId(cell);

            builder.AppendRectClipPathDefinition(clipId, x, y, w, h);
            builder.Append("<g").AppendClipPathReference(clipId);
            if (rotated) {
                builder.AppendRotateTransformAttribute(rotationDegrees, centerX, centerY);
            }

            builder.Append(">");
            builder.AppendSvgRichTextBlock(
                layout,
                left,
                top,
                layoutWidth,
                rotated ? layout.Height : availableHeight,
                alignment,
                rotated ? OfficeTextVerticalAlignment.Top : ResolveTextVerticalAlignment(cell.Style.VerticalAlignmentToken));

            builder.Append("</g>");
            return true;
        }

        private static bool TryBuildRichTextLayout(
            ExcelVisualCell cell,
            ExcelImageExportOptions options,
            double scale,
            double availableWidth,
            double availableHeight,
            double rotationDegrees,
            bool stacked,
            OfficeTextOverflowBehavior overflowBehavior,
            Func<string?, double, string?, OfficeFontStyle, double> measure,
            out OfficeRichTextBlockLayout layout) {
            var runs = new List<OfficeRichTextRun>(Math.Max(1, cell.RichTextRuns.Count));
            OfficeColor fallbackColor = ResolveCellTextColor(cell, options);
            bool fallbackUnderline = ShouldUnderlineText(cell, options);
            if (cell.RichTextRuns.Count == 0 && !string.IsNullOrEmpty(cell.Text)) {
                OfficeTextDecorationStyle underlineStyle = MapExcelUnderlineStyle(cell.Style.UnderlineStyle);
                if (underlineStyle == OfficeTextDecorationStyle.None && fallbackUnderline) {
                    underlineStyle = OfficeTextDecorationStyle.Single;
                }

                runs.Add(new OfficeRichTextRun(
                    cell.Text,
                    OfficeLength.Points(ResolveCellFontSize(cell.Style, scale)),
                    fallbackColor,
                    cell.Style.Bold,
                    cell.Style.Italic,
                    fallbackUnderline,
                    ResolveCellFontFamily(cell.Style),
                    strikethrough: cell.Style.Strikethrough,
                    underlineStyle: underlineStyle,
                    strikethroughStyle: cell.Style.Strikethrough
                        ? OfficeTextDecorationStyle.Single
                        : OfficeTextDecorationStyle.None,
                    baseline: MapExcelBaseline(cell.Style.Baseline)));
            }

            for (int i = 0; i < cell.RichTextRuns.Count; i++) {
                ExcelVisualTextRun run = cell.RichTextRuns[i];
                if (string.IsNullOrEmpty(run.Text)) {
                    continue;
                }

                double fontSize = ResolveRunFontSize(run, cell.Style, scale);
                OfficeColor color = ResolveArgb(run.FontColorArgb) ?? fallbackColor;
                bool bold = run.BoldSpecified ? run.Bold : cell.Style.Bold;
                bool italic = run.ItalicSpecified ? run.Italic : cell.Style.Italic;
                bool underline = run.UnderlineSpecified ? run.Underline : fallbackUnderline;
                OfficeTextDecorationStyle underlineStyle = run.UnderlineSpecified
                    ? MapExcelUnderlineStyle(run.UnderlineStyle)
                    : MapExcelUnderlineStyle(cell.Style.UnderlineStyle);
                if (underlineStyle == OfficeTextDecorationStyle.None && underline) {
                    underlineStyle = OfficeTextDecorationStyle.Single;
                } else if (!underline) {
                    underlineStyle = OfficeTextDecorationStyle.None;
                }
                bool strikethrough = run.StrikethroughSpecified
                    ? run.Strikethrough
                    : cell.Style.Strikethrough;
                OfficeTextBaseline baseline = MapExcelBaseline(run.Baseline ?? cell.Style.Baseline);
                runs.Add(new OfficeRichTextRun(
                    run.Text,
                    OfficeLength.Points(fontSize),
                    color,
                    bold,
                    italic,
                    underline,
                    ResolveRunFontFamily(run, cell.Style),
                    strikethrough: strikethrough,
                    underlineStyle: underlineStyle,
                    strikethroughStyle: strikethrough
                        ? OfficeTextDecorationStyle.Single
                        : OfficeTextDecorationStyle.None,
                    baseline: baseline));
            }

            if (runs.Count == 0) {
                layout = new OfficeRichTextBlockLayout(Array.Empty<OfficeRichTextLine>(), 0D, 0D, 0D);
                return false;
            }

            bool rotated = Math.Abs(rotationDegrees) > 0.0001D;
            if (stacked) {
                layout = OfficeTextLayoutEngine.LayoutStackedRichTextBlock(
                    runs,
                    availableWidth,
                    availableHeight,
                    CellTextLineHeightFactor,
                    (text, size, family) => measure(text, size, family, OfficeFontStyle.Regular),
                    shrinkToFit: cell.Style.ShrinkToFit,
                    minimumFontSize: Math.Max(1D, scale),
                    scale: scale);
                return layout.Lines.Count > 0;
            }

            double estimatedLineHeight = Math.Ceiling(ResolveMaxRichTextRunFontSize(runs) / scale * CellTextLineHeightFactor) * scale;
            double layoutWidth = rotated
                ? OfficeTextLayoutEngine.ResolveRotatedTextWidthLimit(availableWidth, availableHeight, estimatedLineHeight, rotationDegrees)
                : availableWidth;
            double layoutHeight = rotated ? Math.Max(availableWidth, availableHeight) : availableHeight;
            layout = OfficeTextLayoutEngine.LayoutRichTextBlockWithMetrics(
                runs,
                layoutWidth,
                layoutHeight,
                CellTextLineHeightFactor,
                cell.Style.WrapText && !rotated && cell.Text?.IndexOf('-') >= 0 && ExcelCellLineBreaks.HasOwnBreaks(string.Concat(runs.Select(run => run.Text)))
                    ? new OfficeRichTextMeasurement(measure).ForStyledWords(ExcelCellLineBreaks.Find)
                    : new OfficeRichTextMeasurement(measure),
                wrap: cell.Style.WrapText && !rotated,
                shrinkToFit: cell.Style.ShrinkToFit || rotated,
                minimumFontSize: Math.Max(1D, scale),
                overflowBehavior: overflowBehavior,
                layoutScale: scale);
            return layout.Lines.Count > 0;
        }

        private static double MeasureSvgText(OfficeRasterCanvas measurer, string? text, double fontSize, string? fontFamily) =>
            measurer.MeasureText(text, fontSize, fontFamily);

        private static OfficeTextBlockRenderPlan CreateCenteredRotatedCellTextPlan(
            OfficeTextBlockLayout layout,
            double centerX,
            double centerY,
            double width) =>
            OfficeTextBlockRenderPlan.CreateFromCenter(
                layout,
                centerX,
                centerY,
                Math.Max(1D, width),
                Math.Max(1D, layout.Height),
                OfficeAlignment.Center,
                OfficeTextVerticalAlignment.Top);

        private static bool IsRichTextRenderingSupported(ExcelVisualCell cell, bool rotated) {
            return true;
        }

        private static bool HasAdvancedCellTypography(ExcelVisualCell cell) =>
            cell.Style.Strikethrough
            || MapExcelUnderlineStyle(cell.Style.UnderlineStyle) == OfficeTextDecorationStyle.Double
            || MapExcelBaseline(cell.Style.Baseline) != OfficeTextBaseline.Normal
            || cell.Style.WrapText && cell.Text?.IndexOf('-') >= 0 && ExcelCellLineBreaks.HasOwnBreaks(cell.Text);

        private static OfficeTextDecorationStyle MapExcelUnderlineStyle(OfficeTextDecorationStyle? style) => style switch {
            OfficeTextDecorationStyle.Double or OfficeTextDecorationStyle.DoubleAccounting => OfficeTextDecorationStyle.Double,
            OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.SingleAccounting => OfficeTextDecorationStyle.Single,
            _ => OfficeTextDecorationStyle.None
        };

        private static OfficeTextBaseline MapExcelBaseline(OfficeTextBaseline? alignment) => alignment switch {
            OfficeTextBaseline.Superscript => OfficeTextBaseline.Superscript,
            OfficeTextBaseline.Subscript => OfficeTextBaseline.Subscript,
            _ => OfficeTextBaseline.Normal
        };

        private static CellTextViewport ReserveConditionalIconTextSpace(CellTextViewport viewport, ExcelVisualConditionalIcon icon, double scale) {
            if (icon.Kind == OfficeConditionalIconKind.None) return viewport;
            IconBounds bounds = GetConditionalIconBounds(icon, scale);
            double reservedRight = Math.Min(
                viewport.X + viewport.Width,
                bounds.X + bounds.Size + Math.Max(CellTextHorizontalPadding * scale, 4D * scale));
            double reservedWidth = Math.Max(0D, reservedRight - viewport.X);
            if (reservedWidth <= 0D || reservedWidth >= viewport.Width - scale) {
                return viewport;
            }

            return new CellTextViewport(
                viewport.X + reservedWidth,
                viewport.Y,
                Math.Max(1D, viewport.Width - reservedWidth),
                viewport.Height);
        }

        private static CellTextViewport ResolveCellTextViewport(
            ExcelVisualCell cell,
            ExcelRangeVisualInfo snapshot,
            double scale,
            IReadOnlyDictionary<string, ExcelVisualCell> cellsByAddress) {
            double x = cell.X * scale;
            double y = cell.Y * scale;
            double width = cell.Width * scale;
            double height = cell.Height * scale;

            if (CanCellTextSpillLeft(cell, snapshot)) {
                double unscaledLeft = cell.X;
                for (int column = cell.Column - 1; column >= snapshot.FirstColumn; column--) {
                    if (!cellsByAddress.TryGetValue(Key(cell.Row, column), out ExcelVisualCell? neighbor) ||
                        !CanSpillThroughNeighbor(neighbor, snapshot)) {
                        break;
                    }

                    unscaledLeft = neighbor.X;
                }

                return new CellTextViewport(unscaledLeft * scale, y, Math.Max(width, ((cell.X + cell.Width) - unscaledLeft) * scale), height);
            }

            if (CanCellTextSpillRight(cell, snapshot)) {
                double unscaledRight = cell.X + cell.Width;
                for (int column = cell.Column + 1; column <= snapshot.LastColumn; column++) {
                    if (!cellsByAddress.TryGetValue(Key(cell.Row, column), out ExcelVisualCell? neighbor) ||
                        !CanSpillThroughNeighbor(neighbor, snapshot)) {
                        break;
                    }

                    unscaledRight = neighbor.X + neighbor.Width;
                }

                return new CellTextViewport(x, y, Math.Max(width, (unscaledRight - cell.X) * scale), height);
            }

            return new CellTextViewport(x, y, width, height);
        }

        private static bool CanCellTextSpillRight(ExcelVisualCell cell, ExcelRangeVisualInfo snapshot) {
            if (!CanCellTextSpill(cell, snapshot)) {
                return false;
            }

            string? alignment = cell.Style.HorizontalAlignmentToken;
            if (string.Equals(alignment, "left", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            return (string.IsNullOrWhiteSpace(alignment) || string.Equals(alignment, "general", StringComparison.OrdinalIgnoreCase)) &&
                cell.ValueKind == ExcelVisualCellValueKind.Text;
        }

        private static bool CanCellTextSpillLeft(ExcelVisualCell cell, ExcelRangeVisualInfo snapshot) {
            return CanCellTextSpill(cell, snapshot) &&
                cell.ValueKind == ExcelVisualCellValueKind.Text &&
                string.Equals(cell.Style.HorizontalAlignmentToken, "right", StringComparison.OrdinalIgnoreCase);
        }

        private static bool CanCellTextSpill(ExcelVisualCell cell, ExcelRangeVisualInfo snapshot) {
            if (cell.CoveredByMerge ||
                cell.Style.WrapText ||
                cell.Style.ShrinkToFit ||
                IsStackedTextRotation(cell.Style.TextRotation) ||
                cell.Style.TextRotation.GetValueOrDefault() != 0 ||
                IsCellCoveredByDrawingLayer(cell, snapshot) ||
                cell.Text.IndexOf('\n') >= 0 ||
                cell.Text.IndexOf('\r') >= 0) {
                return false;
            }

            return true;
        }

        private static bool CanSpillThroughNeighbor(ExcelVisualCell neighbor, ExcelRangeVisualInfo snapshot) {
            return !neighbor.CoveredByMerge &&
                string.IsNullOrEmpty(neighbor.Text) &&
                neighbor.RichTextRuns.Count == 0 &&
                !IsCellCoveredByDrawingLayer(neighbor, snapshot);
        }

        private static bool IsCellCoveredByDrawingLayer(ExcelVisualCell cell, ExcelRangeVisualInfo snapshot) {
            for (int index = 0; index < snapshot.DrawingLayers.Count; index++) {
                ExcelVisualDrawingLayer layer = snapshot.DrawingLayers[index];
                if (IsProvenOpaqueDrawingLayer(layer) &&
                    TryGetDrawingLayerBounds(layer, out double x, out double y, out double width, out double height) &&
                    RectanglesIntersect(cell.X, cell.Y, cell.Width, cell.Height, x, y, width, height)) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsCellTextAnchorOccludedByDrawingLayer(ExcelVisualCell cell, ExcelRangeVisualInfo snapshot, CellTextViewport viewport, CellTextInsets insets, double scale) {
            if (!TryGetCellTextAnchorProbe(cell, viewport, insets, scale, out double x, out double y, out double width, out double height)) {
                return false;
            }

            for (int index = 0; index < snapshot.DrawingLayers.Count; index++) {
                ExcelVisualDrawingLayer layer = snapshot.DrawingLayers[index];
                if (!IsProvenOpaqueDrawingLayer(layer)) {
                    continue;
                }

                if (TryGetDrawingLayerBounds(layer, out double layerX, out double layerY, out double layerWidth, out double layerHeight) &&
                    RectanglesIntersect(x, y, width, height, layerX, layerY, layerWidth, layerHeight)) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsProvenOpaqueDrawingLayer(ExcelVisualDrawingLayer layer) =>
            layer.Kind == ExcelVisualDrawingLayerKind.Image && layer.Image?.IsFullyOpaque == true;

        private static bool TryGetCellTextAnchorProbe(ExcelVisualCell cell, CellTextViewport viewport, CellTextInsets insets, double scale, out double x, out double y, out double width, out double height) {
            if (cell.Width <= 0D || cell.Height <= 0D) {
                x = 0D;
                y = 0D;
                width = 0D;
                height = 0D;
                return false;
            }

            const double probeSize = 1D;
            double resolvedScale = scale > 0D ? scale : 1D;
            double unscaledViewportX = viewport.X / resolvedScale;
            double unscaledViewportY = viewport.Y / resolvedScale;
            double unscaledViewportWidth = viewport.Width / resolvedScale;
            double unscaledViewportHeight = viewport.Height / resolvedScale;
            double leftInset = insets.Left / resolvedScale;
            double rightInset = insets.Right / resolvedScale;
            OfficeAlignment alignment = ResolveCellTextAlignment(cell);
            double anchorX = alignment == OfficeAlignment.Right
                ? unscaledViewportX + unscaledViewportWidth - rightInset
                : alignment == OfficeAlignment.Center
                    ? unscaledViewportX + (unscaledViewportWidth / 2D)
                    : unscaledViewportX + leftInset;

            x = anchorX - (probeSize / 2D);
            y = unscaledViewportY + (unscaledViewportHeight / 2D) - (probeSize / 2D);
            width = probeSize;
            height = probeSize;
            return true;
        }

        private static bool TryGetDrawingLayerBounds(ExcelVisualDrawingLayer layer, out double x, out double y, out double width, out double height) {
            switch (layer.Kind) {
                case ExcelVisualDrawingLayerKind.DrawingObject when layer.DrawingObject != null:
                    x = layer.DrawingObject.X;
                    y = layer.DrawingObject.Y;
                    width = layer.DrawingObject.Width;
                    height = layer.DrawingObject.Height;
                    return width > 0D && height > 0D;
                case ExcelVisualDrawingLayerKind.Image when layer.Image != null:
                    x = layer.Image.X;
                    y = layer.Image.Y;
                    width = layer.Image.Width;
                    height = layer.Image.Height;
                    return width > 0D && height > 0D;
                case ExcelVisualDrawingLayerKind.Chart when layer.Chart != null:
                    x = layer.Chart.X;
                    y = layer.Chart.Y;
                    width = layer.Chart.Width;
                    height = layer.Chart.Height;
                    return width > 0D && height > 0D;
                case ExcelVisualDrawingLayerKind.CommentBody when layer.CommentBody != null:
                    x = layer.CommentBody.X;
                    y = layer.CommentBody.Y;
                    width = layer.CommentBody.Width;
                    height = layer.CommentBody.Height;
                    return width > 0D && height > 0D;
                default:
                    x = 0D;
                    y = 0D;
                    width = 0D;
                    height = 0D;
                    return false;
            }
        }

        private static bool RectanglesIntersect(double left, double top, double width, double height, double otherLeft, double otherTop, double otherWidth, double otherHeight) {
            if (width <= 0D || height <= 0D || otherWidth <= 0D || otherHeight <= 0D) {
                return false;
            }

            return left < otherLeft + otherWidth &&
                left + width > otherLeft &&
                top < otherTop + otherHeight &&
                top + height > otherTop;
        }

        private static OfficeAlignment ResolveCellTextAlignment(ExcelVisualCell cell) {
            string? alignment = cell.Style.HorizontalAlignmentToken;
            if (string.Equals(alignment, "center", StringComparison.OrdinalIgnoreCase)) {
                return OfficeAlignment.Center;
            }

            if (string.Equals(alignment, "right", StringComparison.OrdinalIgnoreCase)) {
                return OfficeAlignment.Right;
            }

            if (string.Equals(alignment, "left", StringComparison.OrdinalIgnoreCase)) {
                return OfficeAlignment.Left;
            }

            if (!string.IsNullOrWhiteSpace(alignment) && !string.Equals(alignment, "general", StringComparison.OrdinalIgnoreCase)) {
                return ResolveTextAlignment(alignment);
            }

            return cell.ValueKind == ExcelVisualCellValueKind.Number || cell.ValueKind == ExcelVisualCellValueKind.Date
                ? OfficeAlignment.Right
                : cell.ValueKind == ExcelVisualCellValueKind.Boolean || cell.ValueKind == ExcelVisualCellValueKind.Error
                    ? OfficeAlignment.Center
                    : OfficeAlignment.Left;
        }

        private static double ResolveMaxRichTextRunFontSize(IReadOnlyList<OfficeRichTextRun> runs) {
            double max = 1D;
            for (int i = 0; i < runs.Count; i++) {
                max = Math.Max(max, runs[i].FontSize.ToPoints());
            }

            return max;
        }

        private static double ResolveRunFontSize(ExcelVisualTextRun run, ExcelCellStyleInfo style, double scale) {
            double fontSize = run.FontSize?.ToPoints() ?? style.FontSize?.ToPoints() ?? CellTextFontSize;
            if (fontSize <= 0D || double.IsNaN(fontSize) || double.IsInfinity(fontSize)) {
                fontSize = CellTextFontSize;
            }

            return fontSize * scale;
        }

        private static string ResolveRunFontFamily(ExcelVisualTextRun run, ExcelCellStyleInfo style) {
            string? fontName = string.IsNullOrWhiteSpace(run.FontName) ? style.FontFamily : run.FontName;
            return string.IsNullOrWhiteSpace(fontName) ? "Arial, sans-serif" : fontName! + ", Arial, sans-serif";
        }

        private static double ResolveCellFontSize(ExcelCellStyleInfo style, double scale) {
            double fontSize = style.FontSize?.ToPoints() ?? CellTextFontSize;
            if (fontSize <= 0D || double.IsNaN(fontSize) || double.IsInfinity(fontSize)) {
                fontSize = CellTextFontSize;
            }

            return fontSize * scale;
        }

        private static string ResolveCellFontFamily(ExcelCellStyleInfo style) => ResolveFontFamily(style.FontFamily);

        /// <summary>The font of a cell with the fonts that stand in for it.</summary>
        internal static string ResolveFontFamily(string? family) =>
            string.IsNullOrWhiteSpace(family) ? "Arial, sans-serif" : family! + ", Arial, sans-serif";

        /// <summary>The width the indent of a cell takes from text of a size, in the unit of the size.</summary>
        internal static double GetIndentWidth(ExcelCellStyleInfo style, double fontSize) =>
            string.Equals(style.HorizontalAlignmentToken, "center", StringComparison.OrdinalIgnoreCase) ? 0D : style.Indent.GetValueOrDefault() * fontSize;

        private static void AddRichTextFontFamilyFallbackDiagnostics(
            ExcelRangeVisualInfo snapshot,
            ExcelVisualCell cell,
            OfficeFontFaceCollection fonts,
            List<OfficeDiagnostic>? diagnostics) {
            if (diagnostics == null || cell.RichTextRuns.Count == 0) {
                return;
            }

            var reported = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < cell.RichTextRuns.Count; index++) {
                ExcelVisualTextRun run = cell.RichTextRuns[index];
                string? fontName = string.IsNullOrWhiteSpace(run.FontName) ? cell.Style.FontFamily : run.FontName;
                if (string.IsNullOrWhiteSpace(fontName) || !reported.Add(fontName!)) {
                    continue;
                }

                OfficeFontStyle style =
                    ((run.BoldSpecified ? run.Bold : cell.Style.Bold) ? OfficeFontStyle.Bold : OfficeFontStyle.Regular) |
                    ((run.ItalicSpecified ? run.Italic : cell.Style.Italic) ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
                OfficeDiagnostic? diagnostic = fonts.CreateSubstitutionDiagnostic(
                    run.Text,
                    fontName,
                    style,
                    GetCellDiagnosticSource(snapshot, cell));
                if (diagnostic != null) diagnostics.Add(diagnostic);
            }
        }

        private static void AddCellFontFamilyFallbackDiagnosticIfNeeded(
            ExcelRangeVisualInfo snapshot,
            ExcelVisualCell cell,
            OfficeFontFaceCollection fonts,
            List<OfficeDiagnostic>? diagnostics) {
            if (diagnostics == null || string.IsNullOrWhiteSpace(cell.Style.FontFamily)) return;
            OfficeFontStyle style =
                (cell.Style.Bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular) |
                (cell.Style.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
            OfficeDiagnostic? diagnostic = fonts.CreateSubstitutionDiagnostic(
                cell.Text,
                cell.Style.FontFamily,
                style,
                GetCellDiagnosticSource(snapshot, cell));
            if (diagnostic != null) diagnostics.Add(diagnostic);
        }

        private static OfficeColor ResolveCellTextColor(ExcelVisualCell cell, ExcelImageExportOptions options) {
            OfficeColor? explicitColor = ResolveArgb(cell.Style.FontColorArgb);
            if (explicitColor.HasValue) {
                return explicitColor.Value;
            }

            if (ShouldUseHyperlinkHint(cell, options)) {
                return HyperlinkHintColor;
            }

            return OfficeColor.Black;
        }

        private static bool ShouldUnderlineText(ExcelVisualCell cell, ExcelImageExportOptions options) =>
            cell.Style.Underline || ShouldUseHyperlinkHint(cell, options);

        private static bool ShouldUseHyperlinkHint(ExcelVisualCell cell, ExcelImageExportOptions options) =>
            options.Includes(ExcelImageExportContent.HyperlinkHints) && cell.Hyperlink != null && !cell.Style.Underline;

        private static double ResolveExcelTextRotationDegrees(int? textRotation, ExcelRangeVisualInfo snapshot, ExcelVisualCell cell, List<OfficeDiagnostic>? diagnostics) {
            if (!textRotation.HasValue || textRotation.Value == 0) {
                return 0D;
            }

            int value = textRotation.Value;
            if (value == 255) {
                return 0D;
            }

            if (value < 0 || value > 180) {
                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.CellTextRotationUnsupported,
                    "The cell uses an unsupported text rotation value and is rendered without rotation.",
                    GetCellDiagnosticSource(snapshot, cell)));
                return 0D;
            }

            return value <= 90 ? -value : value - 90D;
        }

        private static void AddRotatedTextApproximationDiagnostic(ExcelRangeVisualInfo snapshot, ExcelVisualCell cell, List<OfficeDiagnostic>? diagnostics) {
            diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                OfficeDiagnosticSeverity.Warning,
                ExcelImageExportDiagnosticCodes.CellTextRotationApproximation,
                "Cell text rotation was rendered using the shared drawing engine, but Excel baseline, anchoring, and stacked text behavior are still approximate.",
                GetCellDiagnosticSource(snapshot, cell)));
        }

        private static bool IsStackedTextRotation(int? textRotation) => textRotation == 255;

        private static void AddTextClippingDiagnosticIfNeeded(OfficeTextBlockLayout layout, ExcelRangeVisualInfo snapshot, ExcelVisualCell cell, List<OfficeDiagnostic>? diagnostics) {
            if (!layout.Clipped) {
                return;
            }

            diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                OfficeDiagnosticSeverity.Warning,
                ExcelImageExportDiagnosticCodes.CellTextClipped,
                "Cell text was clipped or ellipsized during image export because it does not fit the rendered cell bounds.",
                GetCellDiagnosticSource(snapshot, cell)));
        }

        private static void AddTextClippingDiagnosticIfNeeded(OfficeRichTextBlockLayout layout, ExcelRangeVisualInfo snapshot, ExcelVisualCell cell, List<OfficeDiagnostic>? diagnostics) {
            if (!layout.Clipped) {
                return;
            }

            diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                OfficeDiagnosticSeverity.Warning,
                ExcelImageExportDiagnosticCodes.CellTextClipped,
                "Cell rich text was clipped or ellipsized during image export because it does not fit the rendered cell bounds.",
                GetCellDiagnosticSource(snapshot, cell)));
        }

        private static void AddCellTextOccludedByDrawingDiagnostic(ExcelRangeVisualInfo snapshot, ExcelVisualCell cell, List<OfficeDiagnostic>? diagnostics) {
            diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                OfficeDiagnosticSeverity.Warning,
                ExcelImageExportDiagnosticCodes.CellTextOccludedByDrawing,
                "Cell text was suppressed because its text anchor is covered by a later drawing layer in the exported range.",
                GetCellDiagnosticSource(snapshot, cell)));
        }

        private static void AddRichTextLayoutApproximationDiagnostic(ExcelRangeVisualInfo snapshot, ExcelVisualCell cell, List<OfficeDiagnostic>? diagnostics) {
            diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                OfficeDiagnosticSeverity.Warning,
                ExcelImageExportDiagnosticCodes.CellRichTextLayoutApproximation,
                "Cell rich text runs were detected, but this layout path cannot render the runs exactly yet; the cell was rendered as plain styled text.",
                GetCellDiagnosticSource(snapshot, cell)));
        }

        private static string GetCellDiagnosticSource(ExcelRangeVisualInfo snapshot, ExcelVisualCell cell) =>
            snapshot.SheetName + "!" + ExcelA1.ColumnIndexToLetters(cell.Column) + cell.Row.ToString(System.Globalization.CultureInfo.InvariantCulture);

        private readonly struct CellTextInsets {
            internal CellTextInsets(double left, double right) {
                Left = left;
                Right = right;
            }

            internal double Left { get; }

            internal double Right { get; }
        }

        private readonly struct CellTextViewport {
            internal CellTextViewport(double x, double y, double width, double height) {
                X = x;
                Y = y;
                Width = width;
                Height = height;
            }

            internal double X { get; }

            internal double Y { get; }

            internal double Width { get; }

            internal double Height { get; }
        }

    }
}
