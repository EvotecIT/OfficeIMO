using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Colour functions of the CSS <c>filter</c> property, computed in sRGB as the Filter Effects specification defines them.</summary>
internal static class HtmlCssFilterColors {
    internal static bool IsColorFunction(HtmlCssFilterKind kind) =>
        kind is not (HtmlCssFilterKind.Blur or HtmlCssFilterKind.DropShadow or HtmlCssFilterKind.Opacity);

    internal static bool IsIdentity(HtmlCssFilter filter) => filter.Kind switch {
        HtmlCssFilterKind.Brightness or HtmlCssFilterKind.Contrast or HtmlCssFilterKind.Saturate => filter.Amount == 1D,
        HtmlCssFilterKind.Grayscale or HtmlCssFilterKind.Sepia or HtmlCssFilterKind.Invert => filter.Amount == 0D,
        HtmlCssFilterKind.HueRotate => filter.Amount % 360D == 0D,
        _ => false
    };

    internal static Func<OfficeColor, OfficeColor> CreateMap(HtmlCssFilter filter) {
        double amount = filter.Amount;
        switch (filter.Kind) {
            case HtmlCssFilterKind.Brightness: return Channels(value => value * amount);
            case HtmlCssFilterKind.Contrast: return Channels(value => (value - 0.5D) * amount + 0.5D);
            case HtmlCssFilterKind.Invert: return Channels(value => amount + value * (1D - 2D * amount));
            case HtmlCssFilterKind.Saturate: return Saturate(amount);
            case HtmlCssFilterKind.Grayscale:
                double keep = 1D - amount;
                return Matrix(
                    0.2126D + 0.7874D * keep, 0.7152D - 0.7152D * keep, 0.0722D - 0.0722D * keep,
                    0.2126D - 0.2126D * keep, 0.7152D + 0.2848D * keep, 0.0722D - 0.0722D * keep,
                    0.2126D - 0.2126D * keep, 0.7152D - 0.7152D * keep, 0.0722D + 0.9278D * keep);
            case HtmlCssFilterKind.Sepia:
                double rest = 1D - amount;
                return Matrix(
                    0.393D + 0.607D * rest, 0.769D - 0.769D * rest, 0.189D - 0.189D * rest,
                    0.349D - 0.349D * rest, 0.686D + 0.314D * rest, 0.168D - 0.168D * rest,
                    0.272D - 0.272D * rest, 0.534D - 0.534D * rest, 0.131D + 0.869D * rest);
            case HtmlCssFilterKind.HueRotate:
                double angle = amount * Math.PI / 180D, cos = Math.Cos(angle), sin = Math.Sin(angle);
                return Matrix(
                    0.213D + cos * 0.787D - sin * 0.213D, 0.715D - cos * 0.715D - sin * 0.715D, 0.072D - cos * 0.072D + sin * 0.928D,
                    0.213D - cos * 0.213D + sin * 0.143D, 0.715D + cos * 0.285D + sin * 0.140D, 0.072D - cos * 0.072D - sin * 0.283D,
                    0.213D - cos * 0.213D - sin * 0.787D, 0.715D - cos * 0.715D + sin * 0.715D, 0.072D + cos * 0.928D + sin * 0.072D);
            default: throw new ArgumentOutOfRangeException(nameof(filter));
        }
    }

    private static Func<OfficeColor, OfficeColor> Saturate(double amount) => Matrix(
        0.213D + 0.787D * amount, 0.715D - 0.715D * amount, 0.072D - 0.072D * amount,
        0.213D - 0.213D * amount, 0.715D + 0.285D * amount, 0.072D - 0.072D * amount,
        0.213D - 0.213D * amount, 0.715D - 0.715D * amount, 0.072D + 0.928D * amount);

    private static Func<OfficeColor, OfficeColor> Channels(Func<double, double> map) => color =>
        OfficeColor.FromRgba(ToByte(map(color.R / 255D)), ToByte(map(color.G / 255D)), ToByte(map(color.B / 255D)), color.A);

    private static Func<OfficeColor, OfficeColor> Matrix(params double[] rows) => color => {
        double red = color.R / 255D, green = color.G / 255D, blue = color.B / 255D;
        return OfficeColor.FromRgba(
            ToByte(rows[0] * red + rows[1] * green + rows[2] * blue),
            ToByte(rows[3] * red + rows[4] * green + rows[5] * blue),
            ToByte(rows[6] * red + rows[7] * green + rows[8] * blue), color.A);
    };

    private static byte ToByte(double value) => (byte)Math.Round(Math.Max(0D, Math.Min(1D, value)) * 255D);
}
