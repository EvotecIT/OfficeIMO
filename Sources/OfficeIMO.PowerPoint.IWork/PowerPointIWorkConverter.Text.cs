using OfficeIMO.Drawing;
using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.PowerPoint.IWork;

public static partial class PowerPointIWorkConverter {
    private static void AddRichTextBox(PowerPointSlide slide, IWorkTextBox source,
        double fallbackLeft, double fallbackTop, double fallbackWidth, double fallbackHeight,
        CancellationToken cancellationToken, Func<string?, string?> resolveHyperlink) {
        IWorkTextBoxAutoHeightAnchor? anchor = source.AutoHeightAnchor;
        double left = anchor?.LeftPoints ?? source.Geometry?.LeftPoints ?? fallbackLeft;
        double top = anchor?.CenterYPoints ?? source.Geometry?.TopPoints ?? fallbackTop;
        double width = anchor?.WidthPoints ?? source.Geometry?.WidthPoints ?? fallbackWidth;
        double height = anchor == null ? source.Geometry?.HeightPoints ?? fallbackHeight : 1D;
        PowerPointTextBox textBox = slide.AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(left),global::OfficeIMO.OfficeLength.Points(top),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(height));
        if (source.Layout is { } layout) {
            if (layout.LeftInsetPoints.HasValue) textBox.TextMarginLeft = global::OfficeIMO.OfficeLength.Points(layout.LeftInsetPoints.Value);
            if (layout.TopInsetPoints.HasValue) textBox.TextMarginTop = global::OfficeIMO.OfficeLength.Points(layout.TopInsetPoints.Value);
            if (layout.RightInsetPoints.HasValue) textBox.TextMarginRight = global::OfficeIMO.OfficeLength.Points(layout.RightInsetPoints.Value);
            if (layout.BottomInsetPoints.HasValue) textBox.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(layout.BottomInsetPoints.Value);
            if (layout.VerticalAlignment.HasValue) textBox.TextVerticalAlignment = layout.VerticalAlignment.Value switch {
                IWorkTextVerticalAlignment.Middle => PowerPointTextVerticalAlignment.Center,
                IWorkTextVerticalAlignment.Bottom => PowerPointTextVerticalAlignment.Bottom,
                _ => PowerPointTextVerticalAlignment.Top
            };
            if (layout.ShrinkToFit.HasValue) textBox.TextAutoFit = layout.ShrinkToFit.Value
                ? PowerPointTextAutoFit.Normal : PowerPointTextAutoFit.None;
        }
        textBox.Rotation = source.Geometry?.RotationDegrees;
        textBox.AltText = source.AccessibilityDescription;
        if (source.Hyperlink != null
            && Uri.TryCreate(resolveHyperlink(source.Hyperlink), UriKind.RelativeOrAbsolute, out Uri? shapeLink)) {
            textBox.SetHyperlink(shapeLink);
        }
        textBox.Clear();
        bool first = true;
        var listState = new IWorkPowerPointListState();
        foreach (IWorkTextParagraph sourceParagraph in source.Content.Paragraphs) {
            cancellationToken.ThrowIfCancellationRequested();
            bool suppressLeadingSpace = first && anchor != null;
            PowerPointParagraph paragraph;
            if (first) {
                paragraph = textBox.Paragraphs[0];
                paragraph.Text = string.Empty;
                first = false;
            } else {
                paragraph = textBox.AddParagraph();
            }
            ApplyParagraphStyle(paragraph, sourceParagraph,
                listState.StartsAtSourceLabel(sourceParagraph));
            // The first paragraph has no preceding paragraph in an auto-height frame.
            if (suppressLeadingSpace) paragraph.SpaceBefore = null;
            WriteParagraphContent(paragraph, sourceParagraph, cancellationToken, resolveHyperlink);
        }
        if (anchor != null) {
            double? measured = PowerPointSlideImageRenderer.MeasureTextBoxContentHeight(textBox, cancellationToken);
            const double maximum = int.MaxValue / 12700D;
            if (!measured.HasValue || !FitsPositiveMeasurement(measured.Value, maximum)
                || !FitsTextCoordinateRange(anchor.CenterYPoints - measured.Value / 2D)) {
                throw new InvalidDataException("The Keynote auto-height text box could not be measured within PPTX limits.");
            }
            textBox.Height = global::OfficeIMO.OfficeLength.Points(measured.Value);
            textBox.CenterY = global::OfficeIMO.OfficeLength.Points(anchor.CenterYPoints);
            textBox.TextAutoFit = PowerPointTextAutoFit.Shape;
        }
    }

    private static void SetRichPresenterNotes(PowerPointNotes notes, IWorkTextContent source,
        CancellationToken cancellationToken, Func<string?, string?> resolveHyperlink) {
        IReadOnlyList<PowerPointParagraph> paragraphs = notes.SetParagraphs(
            source.Paragraphs.Select(_ => string.Empty));
        var listState = new IWorkPowerPointListState();
        for (int paragraphIndex = 0; paragraphIndex < source.Paragraphs.Count; paragraphIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            IWorkTextParagraph sourceParagraph = source.Paragraphs[paragraphIndex];
            PowerPointParagraph paragraph = paragraphs[paragraphIndex];
            ApplyParagraphStyle(paragraph, sourceParagraph,
                listState.StartsAtSourceLabel(sourceParagraph));
            WriteParagraphContent(paragraph, sourceParagraph, cancellationToken, resolveHyperlink);
        }
    }

    private static void ApplyParagraphStyle(PowerPointParagraph paragraph,
        IWorkTextParagraph source, bool startsAtSourceLabel) {
        ApplyParagraphStyle(paragraph, source.Style, source.Text);
        if (source.ListLevel >= 0) {
            paragraph.Level = Math.Min(8, source.ListLevel);
            if (string.IsNullOrEmpty(source.ListLabel)) paragraph.SetBullet('\u2022');
            else if (source.ListMarkerKind == IWorkListMarkerKind.Number
                && TryParseNumbering(source.ListLabel!, out PowerPointNumberingScheme scheme,
                         out int start)) {
                if (startsAtSourceLabel || source.ListStartNumber.HasValue)
                    paragraph.SetNumbered(scheme, source.ListNumber ?? start);
                else paragraph.SetNumbered(scheme);
            } else if (source.ListLabel!.Length == 1) paragraph.SetBullet(source.ListLabel[0]);
            if (source.ListFontName != null) paragraph.BulletFontFamily = source.ListFontName;
            if (source.ListLayout is { } layout && source.Style.TextStyle.FontSizePoints is double fontSize) {
                double textOffset = layout.TextIndentEm * fontSize;
                paragraph.LeftMargin = global::OfficeIMO.OfficeLength.Points(source.Style.LeftIndentPoints.GetValueOrDefault()
                    + layout.MarkerIndentPoints + textOffset);
                paragraph.Indent = global::OfficeIMO.OfficeLength.Points(source.Style.FirstLineIndentPoints.GetValueOrDefault() - textOffset);
                if (IWorkDecimalListLayout.TryResolve(source, out double markerSize, out _)) {
                    paragraph.BulletSize = global::OfficeIMO.OfficeLength.Points(checked((int)markerSize));
                    paragraph.BulletFontFamily = IWorkDecimalListLayout.MarkerFontName(source);
                } else paragraph.BulletSizePercent = checked((int)Math.Round(layout.MarkerScale * 100d));
            }
        }
    }

    private static void ApplyParagraphStyle(PowerPointParagraph paragraph, IWorkParagraphStyle style, string text) {
        bool rightToLeft = OfficeTextElements.ResolveBaseDirection(text)
            == OfficeTextDirection.RightToLeft;
        paragraph.RightToLeft = rightToLeft;
        if (style.Alignment.HasValue) {
            paragraph.Alignment = style.Alignment.Value switch {
                IWorkTextAlignment.Natural => rightToLeft
                    ? PowerPointTextAlignment.Right
                    : PowerPointTextAlignment.Left,
                IWorkTextAlignment.Center => PowerPointTextAlignment.Center,
                IWorkTextAlignment.Right => PowerPointTextAlignment.Right,
                IWorkTextAlignment.Justified => PowerPointTextAlignment.Justified,
                _ => PowerPointTextAlignment.Left
            };
        }
        if (style.FirstLineIndentPoints.HasValue) paragraph.Indent = global::OfficeIMO.OfficeLength.Points(style.FirstLineIndentPoints.Value);
        if (style.LeftIndentPoints.HasValue) paragraph.LeftMargin = global::OfficeIMO.OfficeLength.Points(style.LeftIndentPoints.Value);
        if (style.SpaceBeforePoints.HasValue) paragraph.SpaceBefore = global::OfficeIMO.OfficeLength.Points(style.SpaceBeforePoints.Value);
        if (style.SpaceAfterPoints.HasValue) paragraph.SpaceAfter = global::OfficeIMO.OfficeLength.Points(style.SpaceAfterPoints.Value);
        if (style.LineSpacingMultiplier.HasValue) paragraph.LineSpacingMultiplier = style.LineSpacingMultiplier;
        if (style.TabStops != null) paragraph.SetTabStops(style.TabStops.Select(tab => new PowerPointTabStop(global::OfficeIMO.OfficeLength.Points(tab.PositionPoints),
            tab.Alignment switch {
                IWorkTabAlignment.Center => PowerPointTabAlignment.Center,
                IWorkTabAlignment.Right => PowerPointTabAlignment.Right,
                IWorkTabAlignment.Decimal => PowerPointTabAlignment.Decimal,
                _ => PowerPointTabAlignment.Left
            })));
    }

    private sealed class IWorkPowerPointListState {
        private readonly HashSet<int> _observedLevels = new();
        private bool _inList;
        private ulong? _listIdentifier;
        private int? _previousQualifiedLevel;
        private string? _markerFontName;
        private double? _markerFontSize;

        internal bool StartsAtSourceLabel(IWorkTextParagraph paragraph) {
            if (paragraph.ListLevel < 0) {
                _inList = false;
                _listIdentifier = null;
                _observedLevels.Clear();
                _previousQualifiedLevel = null;
                _markerFontName = null;
                _markerFontSize = null;
                return false;
            }
            if (!_inList || paragraph.ListIdentifier != _listIdentifier) {
                _inList = true;
                _listIdentifier = paragraph.ListIdentifier;
                _observedLevels.Clear();
                _previousQualifiedLevel = null;
                _markerFontName = null;
                _markerFontSize = null;
            }
            bool parentTransition = paragraph.ListNumber.HasValue && _previousQualifiedLevel.HasValue
                && paragraph.ListLevel < _previousQualifiedLevel.Value;
            bool markerProfileChanged = false;
            if (paragraph.ListNumber.HasValue
                && IWorkDecimalListLayout.TryResolve(paragraph, out double markerSize, out _)) {
                string? markerFont = IWorkDecimalListLayout.MarkerFontName(paragraph);
                markerProfileChanged = _previousQualifiedLevel.HasValue
                    && (_markerFontSize != markerSize
                        || !string.Equals(_markerFontName, markerFont, StringComparison.Ordinal));
                _markerFontName = markerFont;
                _markerFontSize = markerSize;
            }
            _previousQualifiedLevel = paragraph.ListNumber.HasValue ? paragraph.ListLevel : null;
            // Receiving applications can start a different native sequence after
            // a parent transition or marker-profile change. Restate the known counter.
            return _observedLevels.Add(paragraph.ListLevel) || parentTransition || markerProfileChanged;
        }
    }

    private static void WriteParagraphContent(PowerPointParagraph paragraph,
        IWorkTextParagraph source, CancellationToken cancellationToken, Func<string?, string?> resolveHyperlink,
        IWorkTextStyle? defaultStyle = null) {
        paragraph.Text = string.Empty;
        foreach (PowerPointTextRun run in paragraph.Runs) {
            if (defaultStyle != null) ApplyTextStyle(run, defaultStyle);
            ApplyTextStyle(run, source.Style.TextStyle);
        }
        bool canReuseInitialRun = true;
        foreach (IWorkTextRun sourceRun in source.Runs) {
            cancellationToken.ThrowIfCancellationRequested();
            string[] lines = sourceRun.Text.Split(new[] { '\n' });
            for (int lineIndex = 0; lineIndex < lines.Length; lineIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (lineIndex > 0) {
                    paragraph.AddLineBreak();
                    canReuseInitialRun = false;
                }
                if (lines[lineIndex].Length > 0) {
                    AppendStyledText(paragraph, lines[lineIndex], sourceRun.Style,
                        resolveHyperlink(sourceRun.Hyperlink), ref canReuseInitialRun, defaultStyle);
                }
            }
        }
    }

    private static bool TryParseNumbering(string label,
        out PowerPointNumberingScheme scheme, out int start) {
        const int MaximumStart = 32_767;
        scheme = PowerPointNumberingScheme.ArabicPeriod;
        start = 1;
        string marker = label.Trim();
        bool parenthesized = marker.Length > 2
            && marker[0] == '(' && marker[marker.Length - 1] == ')';
        bool rightParenthesis = !parenthesized && marker.EndsWith(")", StringComparison.Ordinal);
        bool period = !parenthesized && marker.EndsWith(".", StringComparison.Ordinal);
        string token = parenthesized
            ? marker.Substring(1, marker.Length - 2)
            : rightParenthesis || period ? marker.Substring(0, marker.Length - 1) : marker;
        if (token.Length == 0) return false;

        if (token.All(character => character is >= '0' and <= '9')) {
            if (!int.TryParse(token, System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out start)
                || start is < 1 or > MaximumStart) return false;
            scheme = parenthesized ? PowerPointNumberingScheme.ArabicParenBoth
                : rightParenthesis ? PowerPointNumberingScheme.ArabicParenR
                : period ? PowerPointNumberingScheme.ArabicPeriod
                : PowerPointNumberingScheme.ArabicPlain;
            return true;
        }

        bool roman = token.All(character => "ivxlcdmIVXLCDM".IndexOf(character) >= 0)
            && (token.Length > 1 || "ivxIVX".IndexOf(token[0]) >= 0);
        if (roman) {
            if (!TryParseRoman(token, out start) || start > MaximumStart) return false;
            bool upper = token.All(character => character is >= 'A' and <= 'Z');
            if (!parenthesized && !rightParenthesis && !period) return false;
            scheme = upper
                ? parenthesized ? PowerPointNumberingScheme.RomanUpperCharacterParenBoth
                    : rightParenthesis ? PowerPointNumberingScheme.RomanUpperCharacterParenR
                    : PowerPointNumberingScheme.RomanUpperCharacterPeriod
                : parenthesized ? PowerPointNumberingScheme.RomanLowerCharacterParenBoth
                    : rightParenthesis ? PowerPointNumberingScheme.RomanLowerCharacterParenR
                    : PowerPointNumberingScheme.RomanLowerCharacterPeriod;
            return true;
        }

        bool uppercase = token.All(character => character is >= 'A' and <= 'Z');
        bool lowercase = token.All(character => character is >= 'a' and <= 'z');
        if (!uppercase && !lowercase
            || !TryParseAlphabetic(token, out start) || start > MaximumStart
            || !parenthesized && !rightParenthesis && !period) return false;
        scheme = uppercase
            ? parenthesized ? PowerPointNumberingScheme.AlphaUpperCharacterParenBoth
                : rightParenthesis ? PowerPointNumberingScheme.AlphaUpperCharacterParenR
                : PowerPointNumberingScheme.AlphaUpperCharacterPeriod
            : parenthesized ? PowerPointNumberingScheme.AlphaLowerCharacterParenBoth
                : rightParenthesis ? PowerPointNumberingScheme.AlphaLowerCharacterParenR
                : PowerPointNumberingScheme.AlphaLowerCharacterPeriod;
        return true;
    }

    private static bool TryParseAlphabetic(string token, out int value) {
        value = 0;
        foreach (char character in token) {
            int digit = char.ToUpperInvariant(character) - 'A' + 1;
            if (digit < 1 || digit > 26 || value > (int.MaxValue - digit) / 26) return false;
            value = value * 26 + digit;
        }
        return value > 0;
    }

    private static bool TryParseRoman(string token, out int value) {
        value = 0;
        int previous = 0;
        for (int index = token.Length - 1; index >= 0; index--) {
            int current = char.ToUpperInvariant(token[index]) switch {
                'I' => 1, 'V' => 5, 'X' => 10, 'L' => 50,
                'C' => 100, 'D' => 500, 'M' => 1000, _ => 0
            };
            if (current == 0) return false;
            int delta = current < previous ? -current : current;
            if (delta > 0 && value > int.MaxValue - delta
                || delta < 0 && value < int.MinValue - delta) return false;
            value += delta;
            if (current > previous) previous = current;
        }
        if (value <= 0) return false;
        bool upper = token.All(character => character is >= 'A' and <= 'Z');
        string canonical = FormatRoman(value);
        return string.Equals(token, upper ? canonical : canonical.ToLowerInvariant(),
            StringComparison.Ordinal);
    }

    private static string FormatRoman(int value) {
        var builder = new System.Text.StringBuilder();
        foreach ((int Number, string Token) part in new[] {
                     (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
                     (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                     (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")
                 }) {
            while (value >= part.Number) {
                builder.Append(part.Token);
                value -= part.Number;
            }
        }
        return builder.ToString();
    }

    private static void AppendStyledText(PowerPointParagraph paragraph, string text,
        IWorkTextStyle style, string? hyperlink, ref bool canReuseInitialRun, IWorkTextStyle? defaultStyle = null) {
        PowerPointTextRun run;
        if (canReuseInitialRun) {
            run = paragraph.Runs[0];
            run.Text = text;
            canReuseInitialRun = false;
        } else {
            run = paragraph.AddText(text);
        }
        if (defaultStyle != null) ApplyTextStyle(run, defaultStyle);
        ApplyTextStyle(run, style);
        if (hyperlink != null
            && Uri.TryCreate(hyperlink, UriKind.RelativeOrAbsolute, out Uri? runLink)) {
            run.Hyperlink = runLink;
        }
    }

    private static void ApplyTextStyle(PowerPointTextRun run, IWorkTextStyle style) {
        if (style.Bold.HasValue) run.Bold = style.Bold.Value;
        if (style.Italic.HasValue) run.Italic = style.Italic.Value;
        if (style.Underline.HasValue) run.Underline = style.Underline.Value;
        if (style.Strikethrough.HasValue) run.Strikethrough = style.Strikethrough.Value;
        if (style.FontSizePoints.HasValue) run.FontSize = global::OfficeIMO.OfficeLength.Points(style.FontSizePoints.Value);
        if (style.CharacterSpacingPoints.HasValue) run.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(style.CharacterSpacingPoints.Value);
        if (!string.IsNullOrWhiteSpace(style.FontName)) run.FontFamily = style.FontName;
        if (style.Color != null) run.Color = OfficeColor.FromRgba(style.Color.Red, style.Color.Green, style.Color.Blue, style.Color.Alpha);
        if (style.BackgroundColor != null) run.BackgroundColor = OfficeColor.FromRgba(style.BackgroundColor.Red, style.BackgroundColor.Green, style.BackgroundColor.Blue, style.BackgroundColor.Alpha);
    }

    private static bool CanApplyCharacterTracking(IWorkTextStyle style) => !style.CharacterTrackingEm.HasValue
        || style.CharacterSpacingPoints is double spacing && IsFinite(spacing) && spacing is >= -4000d and <= 4000d;

    private static bool CharacterTrackingNeedsRounding(IWorkTextStyle style) =>
        style.CharacterSpacingPoints is double spacing
        && Math.Abs(spacing - Math.Round(spacing * 100d, MidpointRounding.AwayFromZero) / 100d) > 0.00001d;
}
