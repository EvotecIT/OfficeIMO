namespace OfficeIMO.Pdf;

internal static partial class PdfAcroFormDictionaryBuilder {
    private static readonly double[] DefaultBorderDashPattern = { 3D };

    private static readonly char[] TextFieldLineSeparators = { '\n' };
    private static readonly char[] LineBreaks = { '\r', '\n' };

    internal static string BuildAcroFormDictionary(IReadOnlyList<int> fieldObjectIds, int helveticaFontId, PdfFormFieldTextAlignment? defaultTextAlignment = null) {
        Guard.NotNull(fieldObjectIds, nameof(fieldObjectIds));
        if (fieldObjectIds.Count == 0) {
            throw new ArgumentException("PDF AcroForm dictionary requires at least one field object.", nameof(fieldObjectIds));
        }

        if (defaultTextAlignment.HasValue) {
            Guard.FormFieldTextAlignment(defaultTextAlignment.Value, nameof(defaultTextAlignment));
        }

        var sb = new StringBuilder();
        sb.Append("<< /Fields [");
        for (int i = 0; i < fieldObjectIds.Count; i++) {
            sb.Append(' ')
                .Append(PdfSyntaxEscaper.IndirectReference(fieldObjectIds[i]));
        }

        sb.Append(" ] /NeedAppearances false /DR << /Font << /Helv ")
            .Append(PdfSyntaxEscaper.IndirectReference(helveticaFontId))
            .Append(" >> >> /DA (/Helv 10 Tf 0 g)");
        if (defaultTextAlignment.HasValue) {
            sb.Append(" /Q ")
                .Append(ToQuadding(defaultTextAlignment.Value));
        }

        sb.Append(" >>\n");
        return sb.ToString();
    }

    internal static int ToQuadding(PdfFormFieldTextAlignment alignment) {
        switch (alignment) {
            case PdfFormFieldTextAlignment.Left:
                return 0;
            case PdfFormFieldTextAlignment.Center:
                return 1;
            case PdfFormFieldTextAlignment.Right:
                return 2;
            default:
                throw new ArgumentOutOfRangeException(nameof(alignment), "PDF form field text alignment must be Left, Center, or Right.");
        }
    }

    internal static string BuildTextFieldAppearanceStreamDictionary(double width, double height, int helveticaFontId, int contentLength) {
        IReadOnlyList<(string Name, int Id)> fontResources = helveticaFontId > 0
            ? new[] { ("Helv", helveticaFontId) }
            : Array.Empty<(string Name, int Id)>();

        return BuildTextFieldAppearanceStreamDictionary(width, height, fontResources, contentLength);
    }

    internal static string BuildTextFieldAppearanceStreamDictionary(double width, double height, IReadOnlyList<(string Name, int Id)> fontResources, int contentLength, int rotation = 0) {
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.NotNull(fontResources, nameof(fontResources));
        if (contentLength < 0) {
            throw new ArgumentOutOfRangeException(nameof(contentLength), "PDF appearance stream length cannot be negative.");
        }

        var sb = new StringBuilder();
        sb.Append("<< /Type /XObject /Subtype /Form /BBox [0 0 ")
            .Append(Format(width))
            .Append(' ')
            .Append(Format(height))
            .Append(']')
            .Append(BuildRotationMatrix(width, height, rotation));
        if (fontResources.Count > 0) {
            sb.Append(" /Resources << /Font <<");
            for (int i = 0; i < fontResources.Count; i++) {
                (string name, int id) = fontResources[i];
                Guard.NotNullOrWhiteSpace(name, nameof(fontResources));
                if (id <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(fontResources), id, "PDF appearance font resource object id must be positive.");
                }

                string normalizedName = name[0] == '/' ? name.Substring(1) : name;
                Guard.NotNullOrWhiteSpace(normalizedName, nameof(fontResources));
                sb.Append(" /")
                    .Append(PdfSyntaxEscaper.Name(normalizedName))
                    .Append(' ')
                    .Append(PdfSyntaxEscaper.IndirectReference(id));
            }

            sb.Append(" >> >>");
        }

        sb.Append(" /Length ")
            .Append(contentLength.ToString(System.Globalization.CultureInfo.InvariantCulture))
            .Append(" >>");
        return sb.ToString();
    }

    internal static string BuildCheckBoxAppearanceStreamDictionary(double width, double height, int contentLength, int rotation = 0) {
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        if (contentLength < 0) {
            throw new ArgumentOutOfRangeException(nameof(contentLength), "PDF appearance stream length cannot be negative.");
        }

        return "<< /Type /XObject /Subtype /Form /BBox [0 0 " +
            Format(width) +
            " " +
            Format(height) +
            "]" + BuildRotationMatrix(width, height, rotation) + " /Length " +
            contentLength.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            " >>";
    }

    /// <summary>Turns an appearance counterclockwise by quarter turns and keeps its lower-left corner at the origin.</summary>
    private static string BuildRotationMatrix(double width, double height, int rotation) => rotation switch {
        90 => " /Matrix [0 1 -1 0 " + Format(height) + " 0]",
        180 => " /Matrix [-1 0 0 -1 " + Format(width) + " " + Format(height) + "]",
        270 => " /Matrix [0 -1 1 0 0 " + Format(width) + "]",
        _ => string.Empty
    };

    internal static string BuildTextFieldAppearanceContent(double width, double height, string value, double fontSize, PdfFormFieldStyle? style = null, string? encodedTextHex = null, PdfFormFieldTextAlignment? textAlignment = null, double? textWidth = null, string? fontResourceName = null, Func<string, string?>? encodeTextSegmentHex = null, Func<string, double, double>? measureTextSegmentWidth = null, Func<string, IReadOnlyList<PdfTextAppearanceSegment>>? encodeTextSegments = null, double? singleLineBaseline = null, int maximumMeasurementCharacters = PdfReadLimits.DefaultMaxDecodedTextCharacters, CancellationToken cancellationToken = default) {
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.NotNull(value, nameof(value));
        Guard.NonNegative(fontSize, nameof(fontSize));
        if (textAlignment.HasValue) {
            Guard.FormFieldTextAlignment(textAlignment.Value, nameof(textAlignment));
        }

        if (textWidth.HasValue && (textWidth.Value < 0 || double.IsNaN(textWidth.Value) || double.IsInfinity(textWidth.Value))) {
            throw new ArgumentOutOfRangeException(nameof(textWidth), textWidth.Value, "PDF appearance text width must be a finite non-negative number.");
        }

        PdfFormFieldStyle effectiveStyle = style ?? new PdfFormFieldStyle();
        string displayValue = GetTextFieldAppearanceDisplayValue(value, effectiveStyle);
        PdfFormFieldTextAlignment effectiveAlignment = textAlignment ?? effectiveStyle.TextAlignment ?? PdfFormFieldTextAlignment.Left;
        double availableTextWidth = Math.Max(0D, width - 6D);
        string effectiveFontResourceName = PdfSyntaxEscaper.Name(string.IsNullOrWhiteSpace(fontResourceName) ? "Helv" : fontResourceName!);
        if (fontSize == 0D) {
            fontSize = ResolveAutomaticFontSize(width, height, displayValue, effectiveStyle, availableTextWidth, measureTextSegmentWidth, maximumMeasurementCharacters, cancellationToken);
        }

        string content = "q\n";
        if (effectiveStyle.BackgroundColor.HasValue) {
            content += BuildFormFieldBackgroundAppearanceContent(width, height, effectiveStyle);
        }

        if (effectiveStyle.BorderColor.HasValue && effectiveStyle.BorderWidth.ToPoints() > 0) {
            content += BuildRectangularBorderAppearanceContent(width, height, effectiveStyle);
        }

        if (effectiveStyle.IsMultiline) {
            content += BuildMultilineTextFieldAppearanceContent(height, displayValue, fontSize, effectiveStyle, effectiveAlignment, availableTextWidth, effectiveFontResourceName, encodeTextSegmentHex, measureTextSegmentWidth, encodeTextSegments, maximumMeasurementCharacters, cancellationToken);
        } else if (DrawsCells(effectiveStyle)) {
            content += BuildCombTextFieldAppearanceContent(width, height, displayValue, fontSize, effectiveStyle, effectiveAlignment, effectiveFontResourceName, encodeTextSegmentHex, measureTextSegmentWidth, encodeTextSegments);
        } else {
            double baseline = singleLineBaseline ?? GetSingleLineTextBaseline(height, fontSize);
            double measuredTextWidth = textWidth.HasValue ? textWidth.Value : MeasureTextAppearanceSegment(displayValue, fontSize, measureTextSegmentWidth);
            double textX = CalculateAlignedTextX(availableTextWidth, measuredTextWidth, effectiveAlignment);
            string clippedValue = availableTextWidth <= 0.001D ? string.Empty : displayValue;
            string textShowing = BuildTextAppearanceShowing(clippedValue, fontSize, encodedTextHex, encodeTextSegmentHex, encodeTextSegments);
            content += "BT /" + effectiveFontResourceName + " " + Format(fontSize) + " Tf " + FormatColor(effectiveStyle.TextColor) + " rg " + Format(textX) + " " + Format(baseline) + " Td " + textShowing + " ET\n";
        }

        return content + BuildDropDownArrowAppearanceContent(width, height, effectiveStyle) + "Q\n";
    }

    /// <summary>
    /// Picks the size a default appearance of zero leaves open: one line fills the height and shrinks to the width or the comb
    /// cells, and wrapped text starts at 12 points and shrinks until its lines fit.
    /// </summary>
    private static double ResolveAutomaticFontSize(double width, double height, string displayValue, PdfFormFieldStyle style, double availableTextWidth,
        Func<string, double, double>? measureTextSegmentWidth, int maximumMeasurementCharacters, CancellationToken cancellationToken) {
        const double Minimum = 4D, WrappedMaximum = 12D, LineShare = 0.74D;
        if (style.IsMultiline) {
            var budget = new TextAppearanceMeasurementBudget(maximumMeasurementCharacters, cancellationToken);
            for (double size = WrappedMaximum; size > Minimum; size--) {
                int lines = WrapTextFieldAppearanceLines(displayValue, size, availableTextWidth, measureTextSegmentWidth, budget).Count;
                if (size * (1.15D + (lines - 1) * 1.2D) + 2D <= height) return size;
            }
            return Minimum;
        }

        double lineSize = height * LineShare, textWidth;
        if (style.IsComb && style.MaxLength is int cells) {
            textWidth = 0D;
            for (int index = 0; index < displayValue.Length; index += GetScalarLength(displayValue, index)) {
                textWidth = Math.Max(textWidth, MeasureTextAppearanceSegment(displayValue.Substring(index, GetScalarLength(displayValue, index)), 1D, measureTextSegmentWidth));
            }
            availableTextWidth = width / cells;
        } else {
            textWidth = MeasureTextAppearanceSegment(displayValue, 1D, measureTextSegmentWidth);
        }
        return Math.Max(Minimum, textWidth > 0D ? Math.Min(lineSize, availableTextWidth / textWidth) : lineSize);
    }

    /// <summary>Draws the closed-list marker that tells readers a combo box offers choices.</summary>
    internal static string BuildDropDownArrowAppearanceContent(double width, double height, PdfFormFieldStyle style) {
        if (!style.ShowDropDownArrow || style.IsMultiline) return string.Empty;
        double half = Math.Min(4D, Math.Max(1.5D, height * 0.16D));
        double centerX = width - Math.Max(half + 3D, Math.Min(height / 2D, 12D));
        double centerY = height / 2D;
        if (centerX - half <= 0D) return string.Empty;
        return FormatColor(style.TextColor) + " rg " +
            Format(centerX - half) + " " + Format(centerY + half / 2D) + " m " +
            Format(centerX + half) + " " + Format(centerY + half / 2D) + " l " +
            Format(centerX) + " " + Format(centerY - half / 2D) + " l h f\n";
    }

    /// <summary>Centers nominal text ascent and descent consistently in authored, regenerated and transient widget appearances.</summary>
    internal static double GetSingleLineTextBaseline(double height, double fontSize) => Math.Max(2D, height / 2D - fontSize * 0.4D);

    /// <summary>The text a field shows. A field with one line shows a space where its value has a line break.</summary>
    internal static string GetTextFieldAppearanceDisplayValue(string value, PdfFormFieldStyle? style) {
        Guard.NotNull(value, nameof(value));
        if (style != null && style.IsPassword) return new string('*', value.Length);
        return style != null && style.IsMultiline ? value : ReplaceLineBreaks(value, " ");
    }

    internal static string ReplaceLineBreaks(string value, string replacement) => value.IndexOfAny(LineBreaks) < 0
        ? value
        : value.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", replacement);

    private static double CalculateAlignedTextX(double availableTextWidth, double measuredTextWidth, PdfFormFieldTextAlignment alignment) {
        double padding = 3D;
        if (availableTextWidth <= 0D) {
            return padding;
        }

        switch (alignment) {
            case PdfFormFieldTextAlignment.Left:
                return padding;
            case PdfFormFieldTextAlignment.Center:
                return padding + (availableTextWidth - measuredTextWidth) / 2D;
            case PdfFormFieldTextAlignment.Right:
                return padding + availableTextWidth - measuredTextWidth;
            default:
                throw new ArgumentOutOfRangeException(nameof(alignment), "PDF form field text alignment must be Left, Center, or Right.");
        }
    }

    private static string BuildMultilineTextFieldAppearanceContent(double height, string displayValue, double fontSize, PdfFormFieldStyle effectiveStyle, PdfFormFieldTextAlignment alignment, double availableTextWidth, string fontResourceName, Func<string, string?>? encodeTextSegmentHex, Func<string, double, double>? measureTextSegmentWidth, Func<string, IReadOnlyList<PdfTextAppearanceSegment>>? encodeTextSegments, int maximumMeasurementCharacters, CancellationToken cancellationToken) {
        var measurementBudget = new TextAppearanceMeasurementBudget(maximumMeasurementCharacters, cancellationToken);
        List<string> lines = WrapTextFieldAppearanceLines(displayValue, fontSize, availableTextWidth, measureTextSegmentWidth, measurementBudget);
        double lineHeight = Math.Max(fontSize, fontSize * 1.2D);
        double baseline = Math.Max(2D, height - fontSize * 1.15D);
        var content = new StringBuilder();
        // The last line can lie partly below the field, where its box clips it.
        for (int i = 0; i < lines.Count && baseline > -0.7D * fontSize; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            string line = availableTextWidth <= 0.001D ? string.Empty : lines[i];
            double lineWidth = MeasureTextAppearanceSegment(line, fontSize, measureTextSegmentWidth);
            double textX = CalculateAlignedTextX(availableTextWidth, lineWidth, alignment);
            string textShowing = BuildTextAppearanceShowing(line, fontSize, encodedTextHex: null, encodeTextSegmentHex, encodeTextSegments);
            content.Append("BT /")
                .Append(fontResourceName)
                .Append(' ')
                .Append(Format(fontSize))
                .Append(" Tf ")
                .Append(FormatColor(effectiveStyle.TextColor))
                .Append(" rg ")
                .Append(Format(textX))
                .Append(' ')
                .Append(Format(baseline))
                .Append(" Td ")
                .Append(textShowing)
                .Append(" ET\n");
            baseline -= lineHeight;
        }

        return content.ToString();
    }

    private static List<string> WrapTextFieldAppearanceLines(string displayValue, double fontSize, double availableTextWidth, Func<string, double, double>? measureTextSegmentWidth, TextAppearanceMeasurementBudget measurementBudget) {
        string[] explicitLines = SplitTextFieldAppearanceLines(displayValue);
        var wrappedLines = new List<string>();
        for (int i = 0; i < explicitLines.Length; i++) {
            measurementBudget.CheckCancellation();
            WrapTextFieldAppearanceLine(explicitLines[i], fontSize, availableTextWidth, measureTextSegmentWidth, wrappedLines, measurementBudget);
        }

        return wrappedLines;
    }

    private static void WrapTextFieldAppearanceLine(string line, double fontSize, double availableTextWidth, Func<string, double, double>? measureTextSegmentWidth, List<string> wrappedLines, TextAppearanceMeasurementBudget measurementBudget) {
        if (line.Length == 0 || availableTextWidth <= 0.001D) {
            wrappedLines.Add(line);
            return;
        }

        // Built-in glyph widths are additive, so a line that fits cannot need token-by-token wrapping.
        if (measureTextSegmentWidth == null && FitsTextFieldAppearanceLine(line, fontSize, availableTextWidth, null, measurementBudget)) {
            AddWrappedTextFieldAppearanceLine(wrappedLines, line.TrimStart());
            return;
        }

        string currentLine = string.Empty;
        foreach (string token in EnumerateTextFieldAppearanceTokens(line)) {
            measurementBudget.CheckCancellation();
            if (currentLine.Length == 0 && IsAllWhiteSpace(token)) {
                continue;
            }

            string candidate = currentLine + token;
            if (FitsTextFieldAppearanceLine(candidate, fontSize, availableTextWidth, measureTextSegmentWidth, measurementBudget)) {
                currentLine = candidate;
                continue;
            }

            if (IsAllWhiteSpace(token)) {
                AddWrappedTextFieldAppearanceLine(wrappedLines, currentLine);
                currentLine = string.Empty;
                continue;
            }

            if (currentLine.Length > 0) {
                AddWrappedTextFieldAppearanceLine(wrappedLines, currentLine);
                currentLine = string.Empty;
            }

            currentLine = AddWrappedTextFieldAppearanceWord(token, fontSize, availableTextWidth, measureTextSegmentWidth, wrappedLines, measurementBudget);
        }

        AddWrappedTextFieldAppearanceLine(wrappedLines, currentLine);
    }

    private static IEnumerable<string> EnumerateTextFieldAppearanceTokens(string line) {
        int start = 0;
        bool inWhiteSpace = char.IsWhiteSpace(line[0]);
        for (int i = 1; i < line.Length; i++) {
            bool isWhiteSpace = char.IsWhiteSpace(line[i]);
            if (isWhiteSpace == inWhiteSpace) {
                continue;
            }

            yield return line.Substring(start, i - start);
            start = i;
            inWhiteSpace = isWhiteSpace;
        }

        yield return line.Substring(start);
    }

    private static string AddWrappedTextFieldAppearanceWord(string word, double fontSize, double availableTextWidth, Func<string, double, double>? measureTextSegmentWidth, List<string> wrappedLines, TextAppearanceMeasurementBudget measurementBudget) {
        string currentLine = string.Empty;
        for (int i = 0; i < word.Length;) {
            measurementBudget.CheckCancellation();
            int scalarLength = GetScalarLength(word, i);
            string scalar = word.Substring(i, scalarLength);
            i += scalarLength;

            string candidate = currentLine + scalar;
            if (currentLine.Length == 0 || FitsTextFieldAppearanceLine(candidate, fontSize, availableTextWidth, measureTextSegmentWidth, measurementBudget)) {
                currentLine = candidate;
                continue;
            }

            AddWrappedTextFieldAppearanceLine(wrappedLines, currentLine);
            currentLine = scalar;
        }

        return currentLine;
    }

    private static void AddWrappedTextFieldAppearanceLine(List<string> wrappedLines, string line) {
        if (line.Length == 0) {
            wrappedLines.Add(string.Empty);
            return;
        }

        wrappedLines.Add(line.TrimEnd());
    }

    private static bool FitsTextFieldAppearanceLine(string line, double fontSize, double availableTextWidth, Func<string, double, double>? measureTextSegmentWidth, TextAppearanceMeasurementBudget measurementBudget) {
        measurementBudget.Charge(line.Length);
        return MeasureTextAppearanceSegment(line.TrimEnd(), fontSize, measureTextSegmentWidth) <= availableTextWidth;
    }

    private sealed class TextAppearanceMeasurementBudget {
        private readonly int _maximumCharacters;
        private readonly CancellationToken _cancellationToken;
        private long _measuredCharacters;

        internal TextAppearanceMeasurementBudget(int maximumCharacters, CancellationToken cancellationToken) {
            _maximumCharacters = maximumCharacters;
            _cancellationToken = cancellationToken;
        }

        internal void CheckCancellation() => _cancellationToken.ThrowIfCancellationRequested();

        internal void Charge(int characters) {
            CheckCancellation();
            _measuredCharacters = checked(_measuredCharacters + characters);
            if (_measuredCharacters > _maximumCharacters)
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedTextCharacters), _maximumCharacters, _measuredCharacters);
        }
    }

    private static bool IsAllWhiteSpace(string value) {
        for (int i = 0; i < value.Length; i++) {
            if (!char.IsWhiteSpace(value[i])) {
                return false;
            }
        }

        return true;
    }

    private static string BuildCombTextFieldAppearanceContent(double width, double height, string displayValue, double fontSize, PdfFormFieldStyle effectiveStyle, PdfFormFieldTextAlignment alignment, string fontResourceName, Func<string, string?>? encodeTextSegmentHex, Func<string, double, double>? measureTextSegmentWidth, Func<string, IReadOnlyList<PdfTextAppearanceSegment>>? encodeTextSegments) {
        int cellCount = effectiveStyle.MaxLength!.Value;
        double cellWidth = width / cellCount;
        double baseline = GetSingleLineTextBaseline(height, fontSize);
        var content = new StringBuilder();
        int usedCells = 0;
        for (int index = 0; index < displayValue.Length; index += GetScalarLength(displayValue, index)) usedCells++;
        int emptyCells = Math.Max(0, cellCount - usedCells);
        int glyphIndex = alignment == PdfFormFieldTextAlignment.Right ? emptyCells : alignment == PdfFormFieldTextAlignment.Center ? emptyCells / 2 : 0;
        for (int valueIndex = 0; valueIndex < displayValue.Length && glyphIndex < cellCount; glyphIndex++) {
            int scalarLength = GetScalarLength(displayValue, valueIndex);
            string glyph = displayValue.Substring(valueIndex, scalarLength);
            valueIndex += scalarLength;
            double glyphWidth = MeasureTextAppearanceSegment(glyph, fontSize, measureTextSegmentWidth);
            double textX = glyphIndex * cellWidth + Math.Max(0D, (cellWidth - glyphWidth) / 2D);
            string textShowing = BuildTextAppearanceShowing(glyph, fontSize, encodedTextHex: null, encodeTextSegmentHex, encodeTextSegments);
            content.Append("BT /")
                .Append(fontResourceName)
                .Append(' ')
                .Append(Format(fontSize))
                .Append(" Tf ")
                .Append(FormatColor(effectiveStyle.TextColor))
                .Append(" rg ")
                .Append(Format(textX))
                .Append(' ')
                .Append(Format(baseline))
                .Append(" Td ")
                .Append(textShowing)
                .Append(" ET\n");
        }

        return content.ToString();
    }

    private static string BuildTextAppearanceShowing(string value, double fontSize, string? encodedTextHex, Func<string, string?>? encodeTextSegmentHex, Func<string, IReadOnlyList<PdfTextAppearanceSegment>>? encodeTextSegments) {
        if (value.Length > 0 && encodeTextSegments != null) {
            IReadOnlyList<PdfTextAppearanceSegment> segments = encodeTextSegments(value);
            if (segments.Count > 0) {
                var sb = new StringBuilder();
                for (int i = 0; i < segments.Count; i++) {
                    PdfTextAppearanceSegment segment = segments[i];
                    if (segment.EncodedHex.Length == 0) {
                        continue;
                    }

                    if (sb.Length > 0) {
                        sb.Append(' ');
                    }

                    sb.Append('/')
                        .Append(PdfSyntaxEscaper.Name(segment.FontResourceName))
                        .Append(' ')
                        .Append(Format(fontSize))
                        .Append(" Tf <")
                        .Append(segment.EncodedHex)
                        .Append("> Tj");
                }

                if (sb.Length > 0) {
                    return sb.ToString();
                }
            }
        }

        return EncodeTextAppearanceSegment(value, encodedTextHex, encodeTextSegmentHex) + " Tj";
    }

    private static string EncodeTextAppearanceSegment(string value, string? encodedTextHex, Func<string, string?>? encodeTextSegmentHex) {
        if (value.Length == 0) {
            return PdfSyntaxEscaper.WinAnsiHexString(value);
        }

        if (!string.IsNullOrEmpty(encodedTextHex)) {
            return "<" + encodedTextHex + ">";
        }

        if (encodeTextSegmentHex != null) {
            string? segmentHex = encodeTextSegmentHex(value);
            if (string.IsNullOrEmpty(segmentHex)) {
                throw new ArgumentException("Text field appearance segment cannot be encoded by the selected embedded appearance font.", nameof(value));
            }

            return "<" + segmentHex + ">";
        }

        return PdfSyntaxEscaper.WinAnsiHexString(value);
    }

    private static double MeasureTextAppearanceSegment(string value, double fontSize, Func<string, double, double>? measureTextSegmentWidth) =>
        measureTextSegmentWidth == null
            ? PdfWriter.EstimateSimpleTextWidth(value, PdfStandardFont.Helvetica, fontSize)
            : measureTextSegmentWidth(value, fontSize);

    internal static bool DrawsCells(PdfFormFieldStyle style) => style.IsComb && style.MaxLength.HasValue && !style.IsMultiline;

    /// <summary>The text with a line break between its characters, as a comb field draws each in a cell of its own.</summary>
    internal static string SeparateCharacters(string text) {
        var separated = new StringBuilder(text.Length * 2);
        for (int index = 0; index < text.Length; index += GetScalarLength(text, index)) {
            if (index > 0) separated.Append('\n');
            separated.Append(text, index, GetScalarLength(text, index));
        }
        return separated.ToString();
    }

    private static int GetScalarLength(string value, int index) =>
        char.IsHighSurrogate(value[index]) &&
        index + 1 < value.Length &&
        char.IsLowSurrogate(value[index + 1])
            ? 2
            : 1;

    private static string[] SplitTextFieldAppearanceLines(string value) {
        return value
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .Split(TextFieldLineSeparators);
    }

    internal static string BuildCheckBoxAppearanceContent(double width, double height, bool selected, PdfFormFieldStyle? style = null) {
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));

        PdfFormFieldStyle effectiveStyle = style ?? new PdfFormFieldStyle();
        string content = "q\n";
        if (effectiveStyle.BackgroundColor.HasValue) {
            content += BuildFormFieldBackgroundAppearanceContent(width, height, effectiveStyle);
        }

        if (effectiveStyle.BorderColor.HasValue && effectiveStyle.BorderWidth.ToPoints() > 0) {
            content += BuildRectangularBorderAppearanceContent(width, height, effectiveStyle);
        }

        if (selected) {
            double markLeft = Math.Max(2D, width * 0.2D);
            double markMidX = Math.Max(markLeft + 1D, width * 0.42D);
            double markRight = Math.Max(markMidX + 1D, width * 0.8D);
            double markMidY = Math.Max(2D, height * 0.25D);
            double markLeftY = Math.Min(height - 2D, height * 0.52D);
            double markRightY = Math.Min(height - 2D, height * 0.78D);
            content +=
                FormatColor(effectiveStyle.MarkColor) + " RG 1.25 w " +
                Format(markLeft) + " " + Format(markLeftY) + " m " +
                Format(markMidX) + " " + Format(markMidY) + " l " +
                Format(markRight) + " " + Format(markRightY) + " l S\n";
        }

        return content + "Q\n";
    }

    internal static string BuildRadioButtonAppearanceContent(double width, double height, bool selected, PdfFormFieldStyle? style = null) {
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));

        PdfFormFieldStyle effectiveStyle = style ?? new PdfFormFieldStyle();
        double centerX = width * 0.5D;
        double centerY = height * 0.5D;
        double radius = Math.Max(0D, Math.Min(width, height) * 0.5D - 0.75D);
        double control = radius * 0.5522847498D;
        string content = "q\n";
        if (effectiveStyle.BackgroundColor.HasValue) {
            content += BuildFormFieldBackgroundAppearanceContent(width, height, effectiveStyle);
        }

        if (effectiveStyle.BorderColor.HasValue && effectiveStyle.BorderWidth.ToPoints() > 0) {
            if (effectiveStyle.BorderStyle == PdfBorderStyle.Underline) {
                content += BuildUnderlineBorderAppearanceContent(width, effectiveStyle);
            } else {
                content += BuildBorderStrokeOperators(effectiveStyle.BorderColor.Value, effectiveStyle.BorderWidth.ToPoints(), GetEffectiveBorderDashPattern(effectiveStyle)) +
                    Format(centerX + radius) + " " + Format(centerY) + " m " +
                    Format(centerX + radius) + " " + Format(centerY + control) + " " + Format(centerX + control) + " " + Format(centerY + radius) + " " + Format(centerX) + " " + Format(centerY + radius) + " c " +
                    Format(centerX - control) + " " + Format(centerY + radius) + " " + Format(centerX - radius) + " " + Format(centerY + control) + " " + Format(centerX - radius) + " " + Format(centerY) + " c " +
                    Format(centerX - radius) + " " + Format(centerY - control) + " " + Format(centerX - control) + " " + Format(centerY - radius) + " " + Format(centerX) + " " + Format(centerY - radius) + " c " +
                    Format(centerX + control) + " " + Format(centerY - radius) + " " + Format(centerX + radius) + " " + Format(centerY - control) + " " + Format(centerX + radius) + " " + Format(centerY) + " c S\n";
            }
        }

        if (selected) {
            double dotRadius = Math.Max(0D, radius * 0.45D);
            double dotControl = dotRadius * 0.5522847498D;
            content +=
                FormatColor(effectiveStyle.MarkColor) + " rg " +
                Format(centerX + dotRadius) + " " + Format(centerY) + " m " +
                Format(centerX + dotRadius) + " " + Format(centerY + dotControl) + " " + Format(centerX + dotControl) + " " + Format(centerY + dotRadius) + " " + Format(centerX) + " " + Format(centerY + dotRadius) + " c " +
                Format(centerX - dotControl) + " " + Format(centerY + dotRadius) + " " + Format(centerX - dotRadius) + " " + Format(centerY + dotControl) + " " + Format(centerX - dotRadius) + " " + Format(centerY) + " c " +
                Format(centerX - dotRadius) + " " + Format(centerY - dotControl) + " " + Format(centerX - dotControl) + " " + Format(centerY - dotRadius) + " " + Format(centerX) + " " + Format(centerY - dotRadius) + " c " +
                Format(centerX + dotControl) + " " + Format(centerY - dotRadius) + " " + Format(centerX + dotRadius) + " " + Format(centerY - dotControl) + " " + Format(centerX + dotRadius) + " " + Format(centerY) + " c f\n";
        }

        return content + "Q\n";
    }

    internal static string FormatColor(global::OfficeIMO.OfficeColor color) =>
        Format(PdfThemeColors.Rgb(color).R) + " " + Format(PdfThemeColors.Rgb(color).G) + " " + Format(PdfThemeColors.Rgb(color).B);

    internal static string BuildRectangularBorderAppearanceContent(double width, double height, PdfFormFieldStyle style) {
        if (style.BorderColor == null || style.BorderWidth.ToPoints() <= 0D) {
            return string.Empty;
        }

        if (style.CornerRadius.ToPoints() <= 0D || style.BorderStyle == PdfBorderStyle.Underline || style.BorderStyle == PdfBorderStyle.Beveled || style.BorderStyle == PdfBorderStyle.Inset) {
            return BuildRectangularBorderAppearanceContent(width, height, style.BorderColor.Value, style.BorderWidth.ToPoints(), GetEffectiveBorderDashPattern(style), style.BorderStyle);
        }

        double inset = Math.Max(0.5D, style.BorderWidth.ToPoints() * 0.5D);
        return BuildBorderStrokeOperators(style.BorderColor.Value, style.BorderWidth.ToPoints(), GetEffectiveBorderDashPattern(style)) +
            BuildRoundedRectanglePath(width, height, style.CornerRadius.ToPoints(), inset) + "S\n";
    }

    internal static string BuildFormFieldBackgroundAppearanceContent(double width, double height, PdfFormFieldStyle style) {
        if (!style.BackgroundColor.HasValue) return string.Empty;
        string path = style.CornerRadius.ToPoints() <= 0D
            ? "0 0 " + Format(width) + " " + Format(height) + " re "
            : BuildRoundedRectanglePath(width, height, style.CornerRadius.ToPoints(), 0D);
        return FormatColor(style.BackgroundColor.Value) + " rg " + path + "f\n";
    }

    private static string BuildRoundedRectanglePath(double width, double height, double cornerRadius, double inset) {
        const double kappa = 0.5522847498307936D;
        double left = inset;
        double bottom = inset;
        double right = Math.Max(left, width - inset);
        double top = Math.Max(bottom, height - inset);
        double radius = Math.Min(Math.Max(0D, cornerRadius - inset), Math.Min(right - left, top - bottom) * 0.5D);
        if (radius <= 0.0001D) {
            return Format(left) + " " + Format(bottom) + " " + Format(Math.Max(0D, right - left)) + " " + Format(Math.Max(0D, top - bottom)) + " re ";
        }
        double control = radius * kappa;
        return Format(left + radius) + " " + Format(bottom) + " m " +
            Format(right - radius) + " " + Format(bottom) + " l " +
            Format(right - radius + control) + " " + Format(bottom) + " " + Format(right) + " " + Format(bottom + radius - control) + " " + Format(right) + " " + Format(bottom + radius) + " c " +
            Format(right) + " " + Format(top - radius) + " l " +
            Format(right) + " " + Format(top - radius + control) + " " + Format(right - radius + control) + " " + Format(top) + " " + Format(right - radius) + " " + Format(top) + " c " +
            Format(left + radius) + " " + Format(top) + " l " +
            Format(left + radius - control) + " " + Format(top) + " " + Format(left) + " " + Format(top - radius + control) + " " + Format(left) + " " + Format(top - radius) + " c " +
            Format(left) + " " + Format(bottom + radius) + " l " +
            Format(left) + " " + Format(bottom + radius - control) + " " + Format(left + radius - control) + " " + Format(bottom) + " " + Format(left + radius) + " " + Format(bottom) + " c h ";
    }

    internal static string BuildRectangularBorderAppearanceContent(double width, double height, global::OfficeIMO.OfficeColor borderColor, double borderWidth, IReadOnlyList<double>? dashPattern, PdfBorderStyle borderStyle) {
        if (borderWidth <= 0D) {
            return string.Empty;
        }

        if (borderStyle == PdfBorderStyle.Underline) {
            return BuildUnderlineBorderAppearanceContent(width, borderColor, borderWidth);
        }

        if (borderStyle == PdfBorderStyle.Beveled || borderStyle == PdfBorderStyle.Inset) {
            return BuildBeveledOrInsetBorderAppearanceContent(width, height, borderColor, borderWidth, borderStyle);
        }

        double inset = Math.Max(0.5D, borderWidth * 0.5D);
        return BuildBorderStrokeOperators(borderColor, borderWidth, dashPattern) +
            Format(inset) + " " + Format(inset) + " " + Format(Math.Max(0D, width - inset * 2D)) + " " + Format(Math.Max(0D, height - inset * 2D)) + " re S\n";
    }

    private static string BuildUnderlineBorderAppearanceContent(double width, PdfFormFieldStyle style) {
        if (style.BorderColor == null || style.BorderWidth.ToPoints() <= 0D) {
            return string.Empty;
        }

        return BuildUnderlineBorderAppearanceContent(width, style.BorderColor.Value, style.BorderWidth.ToPoints());
    }

    private static string BuildUnderlineBorderAppearanceContent(double width, global::OfficeIMO.OfficeColor borderColor, double borderWidth) {
        double y = Math.Max(0.5D, borderWidth * 0.5D);
        return BuildBorderStrokeOperators(borderColor, borderWidth, null) +
            "0 " + Format(y) + " m " + Format(width) + " " + Format(y) + " l S\n";
    }

    private static string BuildBeveledOrInsetBorderAppearanceContent(double width, double height, global::OfficeIMO.OfficeColor borderColor, double borderWidth, PdfBorderStyle borderStyle) {
        double inset = Math.Max(0.5D, borderWidth * 0.5D);
        double right = Math.Max(inset, width - inset);
        double top = Math.Max(inset, height - inset);
        global::OfficeIMO.OfficeColor light = Lighten(borderColor);
        global::OfficeIMO.OfficeColor dark = Darken(borderColor);
        global::OfficeIMO.OfficeColor topLeft = borderStyle == PdfBorderStyle.Inset ? dark : light;
        global::OfficeIMO.OfficeColor bottomRight = borderStyle == PdfBorderStyle.Inset ? light : dark;

        return BuildBorderStrokeOperators(topLeft, borderWidth, null) +
            Format(inset) + " " + Format(inset) + " m " +
            Format(inset) + " " + Format(top) + " l " +
            Format(right) + " " + Format(top) + " l S\n" +
            BuildBorderStrokeOperators(bottomRight, borderWidth, null) +
            Format(inset) + " " + Format(inset) + " m " +
            Format(right) + " " + Format(inset) + " l " +
            Format(right) + " " + Format(top) + " l S\n";
    }

    private static global::OfficeIMO.OfficeColor Lighten(global::OfficeIMO.OfficeColor color) => global::OfficeIMO.OfficeColor.FromNormalizedRgb(Lighten(PdfThemeColors.Rgb(color).R), Lighten(PdfThemeColors.Rgb(color).G), Lighten(PdfThemeColors.Rgb(color).B));

    private static double Lighten(double component) => component + (1D - component) * 0.55D;

    private static global::OfficeIMO.OfficeColor Darken(global::OfficeIMO.OfficeColor color) => global::OfficeIMO.OfficeColor.FromNormalizedRgb(PdfThemeColors.Rgb(color).R * 0.45D, PdfThemeColors.Rgb(color).G * 0.45D, PdfThemeColors.Rgb(color).B * 0.45D);

    private static double[]? GetEffectiveBorderDashPattern(PdfFormFieldStyle style) {
        if (style.BorderDashPattern != null && style.BorderDashPattern.Count > 0) {
            return style.BorderDashPattern?.Select(static length => length.ToPoints()).ToArray();
        }

        return style.BorderStyle == PdfBorderStyle.Dashed
            ? DefaultBorderDashPattern
            : null;
    }

    internal static string BuildBorderStrokeOperators(global::OfficeIMO.OfficeColor color, double borderWidth, IReadOnlyList<double>? dashPattern) {
        string operators = FormatColor(color) + " RG " + Format(borderWidth) + " w ";
        if (dashPattern == null || dashPattern.Count == 0) {
            return operators;
        }

        var builder = new StringBuilder(operators);
        builder.Append('[');
        for (int i = 0; i < dashPattern.Count; i++) {
            if (i > 0) {
                builder.Append(' ');
            }

            builder.Append(Format(dashPattern[i]));
        }

        builder.Append("] 0 d ");
        return builder.ToString();
    }

    private static string Format(double value) => value.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
}
