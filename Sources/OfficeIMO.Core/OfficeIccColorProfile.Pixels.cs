namespace OfficeIMO.Drawing;

public sealed partial class OfficeIccColorProfile {
    /// <summary>True when colors follow from one tone curve per channel and a matrix, which bulk conversion can prepare ahead.</summary>
    internal bool HasMatrixInput => _deviceToPcsTransforms == null;

    /// <summary>Linear light of one device channel of a matrix or gray profile.</summary>
    internal double EvaluateToneCurve(int channel, double value) =>
        (channel == 0 ? _redCurve : channel == 1 ? _greenCurve : _blueCurve).Evaluate(Clamp01(value));

    /// <summary>The linear sRGB color of a full device channel, for relative colorimetric conversion.</summary>
    internal void GetLinearSrgbColumn(int channel, out double red, out double green, out double blue) {
        XyzValue column = channel == 0 ? _redColumn : channel == 1 ? _greenColumn : _blueColumn;
        OfficeColorSpaceConverter.ToLinearSrgbFromXyz(column.X, column.Y, column.Z, _whitePoint.X, _whitePoint.Y, _whitePoint.Z,
            out red, out green, out blue);
    }
}
