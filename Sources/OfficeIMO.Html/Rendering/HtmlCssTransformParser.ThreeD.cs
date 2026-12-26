using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Reference values that resolve the lengths of one box's transform.</summary>
internal readonly record struct HtmlCssTransformLengths(double FontSize, double RootFontSize, double ViewportWidth, double ViewportHeight,
    double ContainerWidth, double ContainerHeight, double CharacterAdvance);

internal static partial class HtmlCssTransformParser {
    private const int Maximum3DFunctions = 64;

    /// <summary>Parses a transform list that may contain 3D functions into a matrix in the coordinates of the box.</summary>
    internal static bool TryParse3D(string transformValue, string originValue, double boxX, double boxY, double boxWidth, double boxHeight,
        HtmlCssTransformLengths lengths, out HtmlMatrix3D matrix) {
        matrix = HtmlMatrix3D.Identity;
        string value = transformValue.Trim().ToLowerInvariant();
        int index = 0, count = 0;
        while (index < value.Length) {
            if (char.IsWhiteSpace(value[index])) {
                index++;
                continue;
            }
            int open = value.IndexOf('(', index);
            if (open <= index || ++count > Maximum3DFunctions) return false;
            int end = open + 1, depth = 1;
            for (; end < value.Length && depth > 0; end++) depth += value[end] == '(' ? 1 : value[end] == ')' ? -1 : 0;
            if (depth != 0 || !TryParse3DFunction(value.Substring(index, open - index), value.Substring(open + 1, end - open - 2),
                    boxWidth, boxHeight, lengths, out HtmlMatrix3D function)) return false;
            matrix = matrix.Multiply(function);
            index = end;
        }
        if (count == 0 || !TryResolveOrigin(originValue, boxWidth, boxHeight, lengths.FontSize, lengths.RootFontSize, lengths.ViewportWidth,
                lengths.ViewportHeight, lengths.ContainerWidth, lengths.ContainerHeight, out double originX, out double originY, lengths.CharacterAdvance)) return false;
        IReadOnlyList<string> origin = HtmlRenderCssValues.SplitWhitespace(originValue.Trim());
        double originZ = 0D;
        if (origin.Count == 3 && !Length(origin[2], 0D, lengths, out originZ)) return false;
        matrix = matrix.Around(boxX + originX, boxY + originY, originZ);
        return matrix.IsFinite;
    }

    /// <summary>Gets the projection that a <c>perspective</c> property applies to the children of its box.</summary>
    internal static bool TryCreatePerspective(double distance, string originValue, double boxX, double boxY, double boxWidth, double boxHeight,
        HtmlCssTransformLengths lengths, out HtmlMatrix3D matrix) {
        matrix = HtmlMatrix3D.Identity;
        if (!TryResolveOrigin(originValue, boxWidth, boxHeight, lengths.FontSize, lengths.RootFontSize, lengths.ViewportWidth, lengths.ViewportHeight,
                lengths.ContainerWidth, lengths.ContainerHeight, out double x, out double y, lengths.CharacterAdvance)) return false;
        matrix = HtmlMatrix3D.Perspective(distance).Around(boxX + x, boxY + y, 0D);
        return matrix.IsFinite;
    }

    private static bool TryParse3DFunction(string name, string arguments, double width, double height, HtmlCssTransformLengths lengths, out HtmlMatrix3D matrix) {
        matrix = HtmlMatrix3D.Identity;
        IReadOnlyList<string> values = SplitArguments(arguments);
        double[] numbers;
        double angle, z;
        switch (name) {
            case "translatez":
                if (values.Count != 1 || !Length(values[0], 0D, lengths, out z)) return false;
                matrix = HtmlMatrix3D.Translate(0D, 0D, z);
                return true;
            case "translate3d":
                if (values.Count != 3 || !Length(values[0], width, lengths, out double x) || !Length(values[1], height, lengths, out double y)
                    || !Length(values[2], 0D, lengths, out z)) return false;
                matrix = HtmlMatrix3D.Translate(x, y, z);
                return true;
            case "scalez":
                if (values.Count != 1 || !TryScaleFactor(values[0], out z)) return false;
                matrix = HtmlMatrix3D.Scale(1D, 1D, z);
                return true;
            case "scale3d":
                if (values.Count != 3 || !TryNumbers(values, out numbers)) return false;
                matrix = HtmlMatrix3D.Scale(numbers[0], numbers[1], numbers[2]);
                return true;
            case "rotatex":
            case "rotatey":
            case "rotatez":
                if (values.Count != 1 || !TryAngle(values[0], out angle)) return false;
                matrix = HtmlMatrix3D.Rotate(name == "rotatex" ? 1D : 0D, name == "rotatey" ? 1D : 0D, name == "rotatez" ? 1D : 0D, angle);
                return true;
            case "rotate3d":
                if (values.Count != 4 || !TryNumbers(values.Take(3).ToArray(), out numbers) || !TryAngle(values[3], out angle)) return false;
                matrix = HtmlMatrix3D.Rotate(numbers[0], numbers[1], numbers[2], angle);
                return true;
            case "perspective":
                if (values.Count != 1) return false;
                if (values[0] == "none") return true;
                if (!Length(values[0], 0D, lengths, out double distance) || distance < 0D) return false;
                matrix = HtmlMatrix3D.Perspective(Math.Max(1D, distance));
                return true;
            case "matrix3d":
                // CSS lists the values column by column.
                if (values.Count != 16 || !TryNumbers(values, out numbers)) return false;
                matrix = new HtmlMatrix3D(Enumerable.Range(0, 16).Select(index => numbers[index % 4 * 4 + index / 4]).ToArray());
                return true;
            default:
                if (!TryParseFunction(name, arguments, width, height, lengths.FontSize, lengths.RootFontSize, lengths.ViewportWidth, lengths.ViewportHeight,
                        lengths.ContainerWidth, lengths.ContainerHeight, out OfficeTransform affine, lengths.CharacterAdvance)) return false;
                matrix = HtmlMatrix3D.FromAffine(affine);
                return true;
        }
    }

    private static bool Length(string value, double reference, HtmlCssTransformLengths lengths, out double result) =>
        TryLength(value, reference, lengths.FontSize, lengths.RootFontSize, lengths.ViewportWidth, lengths.ViewportHeight,
            lengths.ContainerWidth, lengths.ContainerHeight, out result, lengths.CharacterAdvance);
}
