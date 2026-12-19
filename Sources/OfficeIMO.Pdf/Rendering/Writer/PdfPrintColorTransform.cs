using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class PdfPrintColorTransform {
    private static readonly Regex RgbOperatorPattern = new Regex(
        @"(?<!\S)(?<red>[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)\s+(?<green>[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)\s+(?<blue>[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)\s+(?<operator>rg|RG)(?!\S)",
        RegexOptions.CultureInvariant);
    private readonly OfficeIccColorProfile _profile;
    private readonly OfficeIccRenderingIntent _renderingIntent;
    private readonly PdfBlackPreservationMode _blackPreservationMode;
    private readonly double[] _neutralBlackCache = new double[256];
    private readonly bool[] _neutralBlackCached = new bool[256];
    private readonly object _neutralBlackCacheLock = new object();

    internal OfficeIccRenderingIntent RenderingIntent => _renderingIntent;

    private PdfPrintColorTransform(
        OfficeIccColorProfile profile,
        OfficeIccRenderingIntent renderingIntent,
        PdfBlackPreservationMode blackPreservationMode) {
        _profile = profile;
        _renderingIntent = renderingIntent;
        _blackPreservationMode = blackPreservationMode;
    }

    internal static PdfPrintColorTransform? Create(PdfCreateOptions options) {
        Guard.NotNull(options, nameof(options));
        if (!options.ConvertVectorColorsToPdfXPrintCondition &&
            !options.ConvertRasterImagesToPdfXPrintCondition) {
            return null;
        }

        PdfOutputIntent? outputIntent = options.OutputIntentSnapshot;
        if (outputIntent == null ||
            outputIntent.Subtype != PdfOutputIntentSubtype.GtsPdfX ||
            outputIntent.Policy != PdfOutputIntentPolicy.PdfXPrintCondition ||
            outputIntent.ColorComponents != 4 ||
            !OfficeIccColorProfile.TryCreate(outputIntent.IccProfileSnapshot, out OfficeIccColorProfile? profile) ||
            profile == null ||
            profile.ComponentCount != 4 ||
            !profile.HasOutputTransform) {
            throw new InvalidOperationException("PDF/X color conversion requires a supported CMYK output-intent profile with a PCS-to-device transform.");
        }
        if (options.BlackPreservationMode == PdfBlackPreservationMode.NeutralAxis &&
            !profile.CanDeriveNeutralBlack(options.PdfXRenderingIntent)) {
            throw new InvalidOperationException("Neutral-axis PDF/X conversion requires a bidirectional CMYK output-intent profile.");
        }

        return new PdfPrintColorTransform(profile, options.PdfXRenderingIntent, options.BlackPreservationMode);
    }

    internal string NormalizeGeneratedContent(
        string content,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrEmpty(content)) {
            return content;
        }

        int scanPosition = 0;
        int literalDepth = 0;
        bool escaped = false;
        bool hexadecimalString = false;
        bool comment = false;
        return RgbOperatorPattern.Replace(content, match => {
            cancellationToken.ThrowIfCancellationRequested();
            AdvanceLexicalState(
                content,
                ref scanPosition,
                match.Index,
                ref literalDepth,
                ref escaped,
                ref hexadecimalString,
                ref comment);
            bool isOperator = literalDepth == 0 && !hexadecimalString && !comment;
            AdvanceLexicalState(
                content,
                ref scanPosition,
                match.Index + match.Length,
                ref literalDepth,
                ref escaped,
                ref hexadecimalString,
                ref comment);
            if (!isOperator) return match.Value;
            double red = OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(match.Groups["red"].Value, NumberStyles.Float, CultureInfo.InvariantCulture);
            double green = OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(match.Groups["green"].Value, NumberStyles.Float, CultureInfo.InvariantCulture);
            double blue = OfficeIMO.Core.Internal.OfficeRoundTripText.ParseDouble(match.Groups["blue"].Value, NumberStyles.Float, CultureInfo.InvariantCulture);
            Convert(global::OfficeIMO.OfficeColor.FromNormalizedRgb(red, green, blue), out double cyan, out double magenta, out double yellow, out double black);
            return Format(cyan) + " " + Format(magenta) + " " + Format(yellow) + " " + Format(black) +
                (match.Groups["operator"].Value == "rg" ? " k" : " K");
        });
    }

    private static void AdvanceLexicalState(
        string content,
        ref int position,
        int end,
        ref int literalDepth,
        ref bool escaped,
        ref bool hexadecimalString,
        ref bool comment) {
        while (position < end) {
            char value = content[position];
            if (comment) {
                if (value == '\r' || value == '\n') comment = false;
                position++;
                continue;
            }
            if (literalDepth > 0) {
                if (escaped) {
                    escaped = false;
                } else if (value == '\\') {
                    escaped = true;
                } else if (value == '(') {
                    literalDepth++;
                } else if (value == ')') {
                    literalDepth--;
                }
                position++;
                continue;
            }
            if (hexadecimalString) {
                if (value == '>') hexadecimalString = false;
                position++;
                continue;
            }
            if (value == '%') {
                comment = true;
            } else if (value == '(') {
                literalDepth = 1;
            } else if (value == '<' &&
                       (position == 0 || content[position - 1] != '<') &&
                       (position + 1 >= content.Length || content[position + 1] != '<')) {
                hexadecimalString = true;
            }
            position++;
        }
    }

    private void Convert(global::OfficeIMO.OfficeColor color, out double cyan, out double magenta, out double yellow, out double black) {
        bool isNeutral = NearlyEqual(PdfThemeColors.Rgb(color).R, PdfThemeColors.Rgb(color).G) && NearlyEqual(PdfThemeColors.Rgb(color).G, PdfThemeColors.Rgb(color).B);
        if (_blackPreservationMode == PdfBlackPreservationMode.NeutralAxis && isNeutral) {
            cyan = 0D;
            magenta = 0D;
            yellow = 0D;
            black = GetProfileDerivedNeutralBlack(color);
            return;
        }
        if (_blackPreservationMode == PdfBlackPreservationMode.PureBlack && isNeutral && NearlyEqual(PdfThemeColors.Rgb(color).R, 0D)) {
            cyan = 0D;
            magenta = 0D;
            yellow = 0D;
            black = 1D;
            return;
        }

        if (!_profile.TryConvertToDevice(color, _renderingIntent, out double[] components) || components.Length != 4) {
            throw new InvalidOperationException("The configured PDF/X CMYK ICC profile could not convert a generated RGB color.");
        }

        cyan = components[0];
        magenta = components[1];
        yellow = components[2];
        black = components[3];
    }

    internal void Convert(OfficeColor color, double[] destination) {
        Guard.NotNull(destination, nameof(destination));
        if (destination.Length < 4) {
            throw new ArgumentException("CMYK conversion destination must contain at least four components.", nameof(destination));
        }

        Convert(color, out destination[0], out destination[1], out destination[2], out destination[3]);
    }

    private double GetProfileDerivedNeutralBlack(global::OfficeIMO.OfficeColor color) {
        OfficeColor officeColor = color;
        int level = officeColor.R;
        if (System.Threading.Volatile.Read(ref _neutralBlackCached[level])) return _neutralBlackCache[level];
        lock (_neutralBlackCacheLock) {
            if (_neutralBlackCached[level]) return _neutralBlackCache[level];
            if (!_profile.TryDeriveNeutralBlack(officeColor, _renderingIntent, out double black)) {
                throw new InvalidOperationException("The configured PDF/X CMYK ICC profile could not derive its neutral black tone.");
            }
            _neutralBlackCache[level] = black;
            System.Threading.Volatile.Write(ref _neutralBlackCached[level], true);
            return black;
        }
    }

    private static string Format(double value) =>
        Math.Max(0D, Math.Min(1D, value)).ToString("0.######", CultureInfo.InvariantCulture);

    private static bool NearlyEqual(double left, double right) => Math.Abs(left - right) <= 0.0000001D;
}
