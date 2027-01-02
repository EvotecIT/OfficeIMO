using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

internal sealed partial class ReportExcelTextLayout {
    private const double CellPadding = 3.75; // Five pixels at 96 DPI.
    private const double FitTolerance = .01;
    private readonly ReportPage _page;
    private readonly string _name;
    private readonly OfficeTextMeasurer _measurer;
    private readonly OfficeLossPolicy _policy;
    private readonly List<OfficeDiagnostic> _diagnostics;
    private readonly Dictionary<OfficeFontStyle, OfficeTrueTypeFont?> _verdanaFaces;
    private readonly CancellationToken _token;
    private bool _reportedNumericDisplayPrecision;

    internal ReportExcelTextLayout(ReportPage page, string name, OfficeTextMeasurer measurer,
        OfficeLossPolicy policy, List<OfficeDiagnostic> diagnostics,
        Dictionary<OfficeFontStyle, OfficeTrueTypeFont?> verdanaFaces, CancellationToken token) {
        _page = page;
        _name = name;
        _measurer = measurer;
        _policy = policy;
        _diagnostics = diagnostics;
        _verdanaFaces = verdanaFaces;
        _token = token;
    }

    internal PlacedReportText PrepareCellText(PlacedReportText text, CultureInfo culture, string location) {
        if (_policy == OfficeLossPolicy.Report && text.NumericDisplayPrecision is int precision
            && text.ScalarValue is decimal exact) {
            decimal displayed = decimal.Round(exact, precision, MidpointRounding.AwayFromZero);
            // Excel chooses its negative format section before rounding. Keep the report's positive zero display.
            bool roundsToVisibleZero = exact < 0 && displayed == 0
                && string.Equals(0m.ToString(text.ScalarFormat, text.NumberCulture ?? culture), text.Value, StringComparison.Ordinal);
            if ((roundsToVisibleZero || !ReportExcelExtensions.CanWriteExcelNumber(exact))
                && ReportExcelExtensions.CanWriteExcelNumber(displayed)) {
                text = text with { ScalarValue = roundsToVisibleZero ? 0m : displayed };
                if (!_reportedNumericDisplayPrecision) {
                    Approximation("REPORT_XLSX_DECIMAL_PRECISION", _name,
                        "A worksheet amount uses the report's displayed precision so it remains editable as a numeric cell.");
                    _reportedNumericDisplayPrecision = true;
                }
            }
        }
        if (text.HasDisplayOverride && !Equals(text.ScalarValue ?? string.Empty, text.Value)) {
            const string message = "The worksheet cell uses the report's display text in place of its original typed value.";
            if (_policy == OfficeLossPolicy.Fail) {
                throw ReportExcelExtensions.LayoutError(location, message);
            }
            _diagnostics.Add(new OfficeDiagnostic("REPORT_XLSX_DISPLAY_STRING", OfficeDiagnosticSeverity.Warning,
                message, location, lossKind: OfficeConversionLossKind.Omission));
            text = text with { ScalarValue = null, ScalarFormat = null };
        }
        if (text.WrappedText is not { } wrapped ||
            wrapped == text.Value.Replace("\r\n", "\n").Replace('\r', '\n')) return text;
        if (_policy == OfficeLossPolicy.Fail) {
            throw ReportExcelExtensions.LayoutError(location, "The worksheet cell needs explicit line breaks to keep its prepared wrapping.");
        }
        Approximation("REPORT_XLSX_TEXT_WRAP", location, "The cell value includes explicit line breaks to preserve the prepared text wrapping.");
        return text with { Value = wrapped };
    }

    internal (double FontSize, bool Wrap, string? Family) FitCell(PlacedReportText text, string location, ref long remainingWork,
        double? ruleClearance = null) {
        string? family = text.Appearance.FontFamily;
        if (text.Value.Length == 0) return (text.FontSize, false, family);
        var bounds = ReportExcelPageGrid.Snap(text.Rectangle);
        if (ruleClearance is double bottom) bounds = bounds with { Height = Math.Min(bounds.Height, bottom - bounds.Top) };
        bool useWorksheetLineHeight = ruleClearance.HasValue;
        var known = _policy == OfficeLossPolicy.Report || text.StyledRuns is not null || text.Alignment == ReportTextAlignment.Justify
            ? ResolveAdjustmentFont(text, ref remainingWork) : null;
        var sameFamily = known is { } original && string.Equals(family, original.Family, StringComparison.OrdinalIgnoreCase) ? known : null;
        var fit = Measure(text, text.FontSize, location, ref remainingWork, sameFamily is { Face: null }, sameFamily?.Face, useWorksheetLineHeight);
        bool substituteStyledFont = _policy == OfficeLossPolicy.Report && text.StyledRuns is not null
            && known.HasValue && !sameFamily.HasValue;
        if (fit.Fits(bounds, exactHeight: useWorksheetLineHeight) && !substituteStyledFont && (!useWorksheetLineHeight || sameFamily.HasValue)) {
            return (text.FontSize, fit.Lines > 1, family);
        }
        if (_policy == OfficeLossPolicy.Report && known is { } selected) {
            var projected = text with { Appearance = text.Appearance with { FontFamily = selected.Family } };
            double size = text.FontSize;
            bool substituted = sameFamily is null;
            bool fitsAtOriginalSize = substituted && Measure(projected, size, location, ref remainingWork,
                useStandardWidths: true, useWorksheetLineHeight: useWorksheetLineHeight).Fits(bounds, exactHeight: useWorksheetLineHeight);
            if (fitsAtOriginalSize || TryFitSmaller(projected, bounds, location, ref remainingWork, out size, selected.Face, useWorksheetLineHeight)) {
                if (substituted) RecordFontSubstitution(family, selected.Family, location);
                if (size != text.FontSize) RecordSmallerFont(text.FontSize, size, location);
                return (size, fit.Lines > 1, selected.Family);
            }
        }
        if (ruleClearance.HasValue) {
            throw ReportExcelExtensions.LayoutError(location, "The worksheet cannot fit the cell value above the report rule.");
        }
        if (fit.Height > bounds.Height + FitTolerance) {
            throw ReportExcelExtensions.LayoutError(location, "The worksheet textbox is too short to show its content.");
        }
        throw ReportExcelExtensions.LayoutError(location, text.ClipOverflow
            ? "The textbox needs single-line clipping, which has no qualified worksheet representation."
            : "The worksheet textbox is too narrow to show its content at the report font size.");
    }

    private bool TryFitSmaller(PlacedReportText text, ReportRectangle bounds, string location,
        ref long remainingWork, out double size, OfficeTrueTypeFont? installedFace = null, bool useWorksheetLineHeight = false) {
        // Excel accepts half-point increments between 1 and 409 points.
        int first = 2, last = (int)Math.Min(818, Math.Floor(text.FontSize * 2));
        size = 0;
        while (first <= last) {
            int halfPoints = first + (last - first) / 2;
            double candidate = halfPoints / 2d;
            Spend(ref remainingWork, text.Value.Length);
            if (Measure(text, candidate, location, ref remainingWork, useStandardWidths: installedFace is null,
                installedFace, useWorksheetLineHeight).Fits(bounds, exactHeight: useWorksheetLineHeight)) {
                size = candidate;
                first = halfPoints + 1;
            } else {
                last = halfPoints - 1;
            }
        }
        return size > 0;
    }

    private void RecordSmallerFont(double original, double reduced, string location) {
        string before = original.ToString("0.##", CultureInfo.InvariantCulture);
        string after = reduced.ToString("0.##", CultureInfo.InvariantCulture);
        Approximation("REPORT_XLSX_TEXT_SIZE", location, $"The cell font size was reduced from {before} pt to {after} pt to keep the value visible.");
    }

    private void RecordFontSubstitution(string? unmeasured, string? selected, string location) =>
        Approximation("REPORT_XLSX_TEXT_FONT", location,
            $"The cell uses {selected} because {unmeasured} measurements are unavailable.");

    private AdjustmentFont? ResolveAdjustmentFont(PlacedReportText text, ref long remainingWork) {
        string? family = text.Appearance.FontFamily;
        if (string.Equals(family, "Verdana", StringComparison.OrdinalIgnoreCase)) {
            var style = FontStyle(text);
            var installedFace = VerdanaFace(style);
            if (installedFace is not null) {
                string display = ExcelDisplay(text);
                Spend(ref remainingWork, display.Length);
                bool baseFaceFits = display.IndexOf('\t') < 0 && installedFace.HasGlyphs(display);
                if (text.StyledRuns is not { } styled) {
                    return baseFaceFits ? new AdjustmentFont(family, installedFace) : null;
                }
                if (baseFaceFits && styled.All(part => {
                    var face = (part.Bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
                        | (part.Italic || text.Appearance.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
                    return face == style || VerdanaFace(face)?.HasGlyphs(WorksheetText(part.Text, text.UsesInlineTabs)) == true;
                })) {
                    return new AdjustmentFont(family, installedFace);
                }
            }
            family = "Arial";
            text = text with { Appearance = text.Appearance with { FontFamily = family } };
        }
        return HasStandardWidths(text, ref remainingWork) ? new AdjustmentFont(family, null) : null;
    }

    private OfficeTrueTypeFont? VerdanaFace(OfficeFontStyle style) {
        style &= OfficeFontStyle.Bold | OfficeFontStyle.Italic;
        if (_verdanaFaces.TryGetValue(style, out var face)) return face;
        face = OfficeTrueTypeFont.LoadFontFamilyForTextOrNull("Verdana", OfficeFontFaceDescriptor.FromStyle(style),
            null, out OfficeFontStyle resolved, _token);
        if (resolved != style || face?.MatchesFamilyName("Verdana") != true) face = null;
        _verdanaFaces.Add(style, face);
        return face;
    }

    private TextFit Measure(PlacedReportText text, double size, string location, ref long remainingWork, bool useStandardWidths,
        OfficeTrueTypeFont? installedFace = null, bool useWorksheetLineHeight = false) {
        if (text.Value.Length > ExcelCell.MaxTextLength) {
            throw ReportExcelExtensions.LayoutError(location, "The textbox exceeds the text limit of an Excel cell.");
        }
        var fontStyle = FontStyle(text);
        if (useWorksheetLineHeight && text.Decoration.Underline) fontStyle |= OfficeFontStyle.Underline;
        var font = new OfficeFontInfo(text.Appearance.FontFamily ?? _measurer.FallbackFontInfo.FamilyName, size, fontStyle);
        var style = _measurer.CreateStyle(font, 72d);
        double width;
        int lineCount;
        if (text.StyledRuns is { } styled) {
            var runs = styled.Select(part => new OfficeRichTextRun(WorksheetText(part.Text, text.UsesInlineTabs), OfficeLength.Points(size),
                OfficeColor.FromRgb(0, 0, 0), bold: part.Bold, italic: text.Appearance.Italic || part.Italic)).ToArray();
            var layout = OfficeTextLayoutEngine.LayoutStyledRichTextBlock(runs, double.MaxValue, double.MaxValue, 1,
                (part, _, _, partStyle) => MeasureWidth(part, partStyle), wrap: false, cancellationToken: _token);
            width = layout.Width;
            lineCount = layout.Lines.Count;
        } else {
            string value = ExcelDisplay(text);
            IReadOnlyList<OfficeTextLine> lines;
            if (text.Alignment == ReportTextAlignment.Justify) {
                double usableWidth = ReportExcelPageGrid.Snap(text.Rectangle).Width - CellPadding;
                long wrapWork = remainingWork;
                lines = OfficeTextLayoutEngine.WrapLines(value, size, usableWidth, (line, _) => {
                    _token.ThrowIfCancellationRequested();
                    Spend(ref wrapWork, line?.Length ?? 0);
                    return MeasureWidth(line, fontStyle);
                }, null, out bool clipped);
                remainingWork = wrapWork;
                if (clipped) throw ReportExcelExtensions.LayoutError(location, "The worksheet paragraph exceeds the text wrapping limit.");
            } else {
                lines = OfficeTextLayoutEngine.MeasureUnwrappedLines(value, size, (line, _) => MeasureWidth(line, fontStyle));
            }
            width = lines.Max(line => line.Width);
            lineCount = lines.Count;
        }
        if (lineCount > 254) throw ReportExcelExtensions.LayoutError(location, "The textbox exceeds the line limit of an Excel cell.");
        double lineHeight = _page.UseStandardFontMetrics && lineCount == 1 && !useWorksheetLineHeight
            ? size
            : _measurer.MeasureLineHeight(style);
        return new TextFit(width + CellPadding, lineCount * lineHeight, lineCount);

        double MeasureWidth(string? line, OfficeFontStyle partStyle) {
            var partFont = partStyle == fontStyle ? style : _measurer.CreateStyle(new OfficeFontInfo(font.FamilyName, size, partStyle), 72d);
            double estimated = _measurer.MeasureWidth(line, partFont);
            if (line is null || line.Length == 0) return estimated;
            if (installedFace is not null) {
                var partFace = partStyle == fontStyle ? installedFace : VerdanaFace(partStyle);
                if (partFace is not null) return Math.Max(estimated, partFace.Measure(line, size));
            }
            if (!useStandardWidths) return estimated;
            double standard = 0;
            var standardFace = (partStyle & OfficeFontStyle.Bold) != 0 ? OfficeStandardFontFace.HelveticaBold : OfficeStandardFontFace.Helvetica;
            foreach (char character in line) {
                OfficeStandardFontMetrics.TryGetWidth1000(standardFace, character, out int width);
                standard += width;
            }
            return Math.Max(estimated, standard * size / 1000d);
        }
    }

    private bool HasStandardWidths(PlacedReportText text, ref long remainingWork) {
        // Arial and Helvetica share standard advances. Other fonts keep the original strict admission profile.
        if (!string.Equals(text.Appearance.FontFamily, "Arial", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(text.Appearance.FontFamily, "Helvetica", StringComparison.OrdinalIgnoreCase)) return false;
        string display = ExcelDisplay(text);
        Spend(ref remainingWork, display.Length);
        var face = text.Bold ? OfficeStandardFontFace.HelveticaBold : OfficeStandardFontFace.Helvetica;
        return display.All(character => character is '\r' or '\n' || OfficeStandardFontMetrics.TryGetWidth1000(face, character, out _));
    }

    private static string ExcelDisplay(PlacedReportText text) => text is { ScalarValue: bool value, ScalarFormat: null }
        ? value ? "TRUE" : "FALSE" : WorksheetText(text.Value, text.UsesInlineTabs);

    internal static string WorksheetText(string text, bool usesInlineTabs) =>
        usesInlineTabs ? text.Replace('\t', ' ') : text;

    private static OfficeFontStyle FontStyle(PlacedReportText text) => (text.Bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
        | (text.Appearance.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);

    private void Spend(ref long remainingWork, long amount) =>
        ReportExcelExtensions.SpendLayoutWork(ref remainingWork, amount, _name);

    private void Approximation(string code, string location, string message) =>
        _diagnostics.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Information, message, location,
            lossKind: OfficeConversionLossKind.Approximation));

    private readonly record struct TextFit(double Width, double Height, int Lines) {
        internal bool Fits(ReportRectangle rectangle, bool exactHeight = false) =>
            Width <= rectangle.Width + FitTolerance && Height <= rectangle.Height + (exactHeight ? 0 : FitTolerance);
    }

    private readonly record struct AdjustmentFont(string? Family, OfficeTrueTypeFont? Face);
}
